import os
import re
import sys
import numpy as np
import pandas as pd
from scipy.signal import butter, filtfilt, find_peaks

# ==============================================================================
# CONFIGURAZIONE UTENTE
# ==============================================================================
# Puoi inserire sia il percorso di una CARTELLA sia quello di un SINGOLO FILE.
# In alternativa puoi anche trascinare file o cartella nel Terminale dopo il comando python.
PERCORSO_INPUT = (
    sys.argv[1]
    if len(sys.argv) > 1
    else input("Inserisci il percorso del file o della cartella da analizzare: ").strip().strip("'\"")
)

ESTENSIONI_VALIDE = (".xls", ".xlsx", ".csv", ".txt", ".rtf")

COL_TEMPO = "Tempo_ms"                  # Nome colonna tempo (o indice 0)
COL_SEGNALE = "Valore_mV"               # Nome colonna tensione in mV (o indice 2)

# Finestra temporale opzionale in ms (None = tutto il tracciato)
T_INIZIO_MS = None
T_FINE_MS = None

# Banda di frequenza dell'oscillazione meccanica del materiale (Hz)
FREQ_MIN_ATTESA = 5.0
FREQ_MAX_ATTESA = 15.0

# Frequenza massima da esportare nella tabella FFT per Excel (Hz)
FREQ_MAX_FFT_EXPORT = 120.0

# Sensibilità rilevamento picchi (0.15 - 0.30; abbassa se qualche picco piccolo viene saltato)
FATTORE_PROMINENZA = 0.20

STAMPA_FFT_IN_CONSOLE = False           # True = stampa la tabella FFT anche nel terminale


# ==============================================================================
# 1. FUNZIONI DI SUPPORTO E LETTURA MULTI-FORMATO / MULTI-FOGLIO
# ==============================================================================
def pulisci_nome_file(testo):
    return re.sub(r'[\\/*?:"<>|\s]+', "_", str(testo).strip()).strip("_")


def excel_format(val, dec=6):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "N/A"
    return str(round(float(val), dec)).replace(".", ",")


def estrai_dataframe_pulito(df_raw, col_tempo="Tempo_ms", col_segnale="Valore_mV"):
    """Individua l'intestazione AOLA (se presente) e restituisce Tempo_ms e Valore_mV puliti."""
    df = df_raw.copy()

    header_idx = None
    for i in range(min(35, len(df))):
        row_vals = [str(v).strip() for v in df.iloc[i].tolist()]
        if col_tempo in row_vals or "Tempo_ms" in row_vals:
            header_idx = i
            break

    if header_idx is not None:
        df.columns = [str(v).strip() for v in df.iloc[header_idx].tolist()]
        df = df.iloc[header_idx + 1 :].reset_index(drop=True)
    else:
        df.columns = [str(c).strip() for c in df.columns]

    if isinstance(col_tempo, str) and col_tempo in df.columns:
        s_t = df[col_tempo]
    elif isinstance(col_tempo, int) and col_tempo < df.shape[1]:
        s_t = df.iloc[:, col_tempo]
    elif df.shape[1] >= 1:
        s_t = df.iloc[:, 0]
    else:
        return None

    if isinstance(col_segnale, str) and col_segnale in df.columns:
        s_y = df[col_segnale]
    elif isinstance(col_segnale, int) and col_segnale < df.shape[1]:
        s_y = df.iloc[:, col_segnale]
    elif df.shape[1] >= 3:
        s_y = df.iloc[:, 2]
    elif df.shape[1] == 2:
        s_y = df.iloc[:, 1]
    else:
        return None

    t = pd.to_numeric(s_t.astype(str).str.replace(",", ".", regex=False), errors="coerce")
    y = pd.to_numeric(s_y.astype(str).str.replace(",", ".", regex=False), errors="coerce")

    valid = t.notna() & y.notna()
    if valid.sum() < 50:
        return None

    df_clean = pd.DataFrame({"Tempo_ms": t[valid].to_numpy(), "Valore_mV": y[valid].to_numpy()})
    df_clean = df_clean.groupby("Tempo_ms", as_index=False)["Valore_mV"].mean()
    return df_clean if len(df_clean) >= 50 else None


def carica_fogli_file(file_path):
    """Restituisce una lista di tuple (nome_foglio, df_pulito) per ogni foglio valido del file."""
    ext = os.path.splitext(file_path)[1].lower()
    risultati_fogli = []

    if ext in [".xls", ".xlsx"]:
        engine = "xlrd" if ext == ".xls" else "openpyxl"
        xls = pd.ExcelFile(file_path, engine=engine)
        for sheet in xls.sheet_names:
            df_raw = pd.read_excel(xls, sheet_name=sheet, header=None)
            df_clean = estrai_dataframe_pulito(df_raw, COL_TEMPO, COL_SEGNALE)
            if df_clean is not None:
                risultati_fogli.append((str(sheet), df_clean))
            else:
                print(f"  [SALTATO] {os.path.basename(file_path)} -> Foglio '{sheet}': nessun dato temporale valido.")

    elif ext == ".rtf":
        with open(file_path, "r", encoding="utf-8", errors="replace") as f:
            raw = f.read()
        rows = re.findall(
            r"\\cf0\s*([^\s\\]+)\\cell\s*\\pard[^\n]*\n\\cf0\s*([^\s\\]+)\\cell\s*\\pard[^\n]*\n\\cf0\s*([^\s\\]+)\\cell",
            raw,
        )
        if rows:
            df_raw = pd.DataFrame(rows)
            df_clean = estrai_dataframe_pulito(df_raw, COL_TEMPO, COL_SEGNALE)
            if df_clean is not None:
                risultati_fogli.append(("Foglio1", df_clean))

    else:
        try:
            with open(file_path, "r", encoding="utf-8", errors="replace") as f:
                prime_righe = [f.readline() for _ in range(35)]
            skip = 0
            for idx, riga in enumerate(prime_righe):
                if "Tempo_ms" in riga or (isinstance(COL_TEMPO, str) and COL_TEMPO in riga):
                    skip = idx
                    break
            df_raw = pd.read_csv(
                file_path, sep=None, engine="python", header=None, skiprows=skip, on_bad_lines="skip"
            )
            df_clean = estrai_dataframe_pulito(df_raw, COL_TEMPO, COL_SEGNALE)
            if df_clean is not None:
                risultati_fogli.append(("Foglio1", df_clean))
            else:
                print(f"  [SALTATO] {os.path.basename(file_path)}: nessun dato temporale valido.")
        except Exception as e:
            print(f"  [SALTATO] {os.path.basename(file_path)}: formato non tabellare ({e}).")

    return risultati_fogli


# ==============================================================================
# 2. ANALISI SPETTRALE (FFT) E RILEVAMENTO PICCHI ADATTIVO
# ==============================================================================
def analizza_oscillazioni(df):
    t_orig = df["Tempo_ms"].to_numpy()
    y_orig = df["Valore_mV"].to_numpy()

    # Griglia uniforme a 1000 Hz (passo 1 ms)
    t_uni = np.arange(t_orig[0], t_orig[-1] + 1.0, 1.0)
    y_uni = np.interp(t_uni, t_orig, y_orig)
    fs = 1000.0

    mask = np.ones_like(t_uni, dtype=bool)
    if T_INIZIO_MS is not None:
        mask &= t_uni >= T_INIZIO_MS
    if T_FINE_MS is not None:
        mask &= t_uni <= T_FINE_MS

    t_win = t_uni[mask]
    y_win = y_uni[mask]
    n_campioni = len(y_win)

    # 1) Trasformata di Fourier (FFT) single-sided normalizzata in mV
    yf_complex = np.fft.rfft(y_win - np.mean(y_win))
    xf = np.fft.rfftfreq(n_campioni, d=1.0 / fs)
    ampiezza_fft = (2.0 / n_campioni) * np.abs(yf_complex)
    ampiezza_fft[0] = 0.0

    # Frequenza dominante nella banda meccanica attesa (es. 5 - 15 Hz)
    band_fft = (xf >= FREQ_MIN_ATTESA) & (xf <= FREQ_MAX_ATTESA)
    freq_fft_hz = float(xf[band_fft][np.argmax(ampiezza_fft[band_fft])])
    amp_fft_dom = float(np.max(ampiezza_fft[band_fft]))
    periodo_fft_ms = 1000.0 / freq_fft_hz

    # 2) Passa-banda 2.5 - 22 Hz per isolare il moto 6-12 Hz senza deriva né 50 Hz
    b_bp, a_bp = butter(4, [2.5 / (fs / 2.0), 22.0 / (fs / 2.0)], btype="band")
    y_bp = filtfilt(b_bp, a_bp, y_win)

    distanza_adattiva_ms = max(35, int(round(0.60 * periodo_fft_ms)))
    prominenza_adattiva = max(3.0, FATTORE_PROMINENZA * float(np.std(y_bp)))

    idx_max_bp, _ = find_peaks(y_bp, distance=distanza_adattiva_ms, prominence=prominenza_adattiva)
    idx_min_bp, _ = find_peaks(-y_bp, distance=distanza_adattiva_ms, prominence=prominenza_adattiva)

    # 3) Ancoraggio sui picchi visibili reali del tracciato grezzo (Valore_mV)
    finestra_snap = max(12, int(round(0.25 * periodo_fft_ms)))

    idx_max = np.unique([
        max(0, i - finestra_snap)
        + int(np.argmax(y_win[max(0, i - finestra_snap) : min(n_campioni, i + finestra_snap + 1)]))
        for i in idx_max_bp
    ])
    idx_min = np.unique([
        max(0, i - finestra_snap)
        + int(np.argmin(y_win[max(0, i - finestra_snap) : min(n_campioni, i + finestra_snap + 1)]))
        for i in idx_min_bp
    ])

    t_max, val_max = t_win[idx_max], y_win[idx_max]
    t_min, val_min = t_win[idx_min], y_win[idx_min]

    val_max_bp = y_bp[idx_max_bp]
    val_min_bp = y_bp[idx_min_bp]

    periodo_picchi_ms = float(np.mean(np.diff(t_max))) if len(t_max) > 1 else np.nan
    freq_picchi_hz = (1000.0 / periodo_picchi_ms) if len(t_max) > 1 else np.nan

    mask_fft_out = xf <= FREQ_MAX_FFT_EXPORT

    return {
        "xf": xf[mask_fft_out],
        "ampiezza_fft": ampiezza_fft[mask_fft_out],
        "freq_fft_hz": freq_fft_hz,
        "amp_fft_dom": amp_fft_dom,
        "periodo_fft_ms": periodo_fft_ms,
        "freq_picchi_hz": freq_picchi_hz,
        "t_max": t_max,
        "val_max": val_max,
        "t_min": t_min,
        "val_min": val_min,
        "media_max": float(np.mean(val_max)) if len(val_max) else np.nan,
        "std_max": float(np.std(val_max, ddof=1)) if len(val_max) > 1 else np.nan,
        "media_min": float(np.mean(val_min)) if len(val_min) else np.nan,
        "std_min": float(np.std(val_min, ddof=1)) if len(val_min) > 1 else np.nan,
        "ampiezza_pp_grezza": float(np.mean(val_max) - np.mean(val_min)) if (len(val_max) and len(val_min)) else np.nan,
        "ampiezza_pp_filtrata": float(np.mean(val_max_bp) - np.mean(val_min_bp)) if (len(val_max_bp) and len(val_min_bp)) else np.nan,
    }


# ==============================================================================
# 3. ELABORAZIONE SINGOLO FILE O INTERA CARTELLA
# ==============================================================================
if os.path.isfile(PERCORSO_INPUT):
    if not PERCORSO_INPUT.lower().endswith(ESTENSIONI_VALIDE):
        raise ValueError(f"Estensione file non supportata: {PERCORSO_INPUT}")
    CARTELLA_OUTPUT = os.path.join(os.path.dirname(PERCORSO_INPUT), "risultati_txt")
    tutti_file = [PERCORSO_INPUT]
    nome_riepilogo = f"00_RIEPILOGO_{pulisci_nome_file(os.path.splitext(os.path.basename(PERCORSO_INPUT))[0])}.txt"

elif os.path.isdir(PERCORSO_INPUT):
    CARTELLA_OUTPUT = os.path.join(PERCORSO_INPUT, "risultati_txt")
    tutti_file = sorted([
        os.path.join(PERCORSO_INPUT, f)
        for f in os.listdir(PERCORSO_INPUT)
        if not f.startswith("~$")
        and not f.startswith(".")
        and os.path.isfile(os.path.join(PERCORSO_INPUT, f))
        and f.lower().endswith(ESTENSIONI_VALIDE)
    ])
    nome_riepilogo = "00_RIEPILOGO_GENERALE.txt"

else:
    raise FileNotFoundError(f"Percorso non trovato: {PERCORSO_INPUT}")

os.makedirs(CARTELLA_OUTPUT, exist_ok=True)

riepilogo_globale = [
    "File\tFoglio\tFreq_Oscillazione_FFT_Hz\tPeriodo_FFT_ms\tFreq_Media_Picchi_Hz\tN_Max\tN_Min\tMedia_Max_mV\tMedia_Min_mV\tAmpiezza_PP_Grezza_mV\tAmpiezza_PP_Filtrata_mV"
]

for file_path in tutti_file:
    nome_file = os.path.basename(file_path)
    base_file = pulisci_nome_file(os.path.splitext(nome_file)[0])
    print(f"\nElaborazione file: {nome_file}")

    fogli = carica_fogli_file(file_path)
    if not fogli:
        continue

    for nome_foglio, df_dati in fogli:
        res = analizza_oscillazioni(df_dati)
        tag_output = f"{base_file}__{pulisci_nome_file(nome_foglio)}"
        percorso_txt = os.path.join(CARTELLA_OUTPUT, f"{tag_output}.txt")

        righe_txt = [
            f"File: {nome_file}",
            f"Foglio: {nome_foglio}",
            f"Frequenza di oscillazione (FFT dominante, Hz): {excel_format(res['freq_fft_hz'], 4)}",
            f"Ampiezza picco FFT (mV): {excel_format(res['amp_fft_dom'], 4)}",
            f"Periodo medio oscillazione FFT (ms): {excel_format(res['periodo_fft_ms'], 2)}",
            f"Frequenza media calcolata dai picchi (Hz): {excel_format(res['freq_picchi_hz'], 4)}",
            f"Numero di picchi MASSIMI trovati: {len(res['val_max'])}",
            f"Numero di picchi MINIMI trovati: {len(res['val_min'])}",
            f"Media picchi MASSIMI (Excel): {excel_format(res['media_max'])}",
            f"Deviazione std MASSIMI (Excel): {excel_format(res['std_max'])}",
            f"Media picchi MINIMI (Excel): {excel_format(res['media_min'])}",
            f"Deviazione std MINIMI (Excel): {excel_format(res['std_min'])}",
            f"Ampiezza Picco-Picco media grezza (Excel): {excel_format(res['ampiezza_pp_grezza'])}",
            f"Ampiezza Picco-Picco media senza deriva/50Hz (Excel): {excel_format(res['ampiezza_pp_filtrata'])}",
            "",
            f"Valori picchi MASSIMI (Excel): {[excel_format(v) for v in res['val_max']]}",
            f"Valori picchi MINIMI (Excel): {[excel_format(v) for v in res['val_min']]}",
            "",
            "--- TABELLA PICCHI PER EXCEL (seleziona e incolla) ---",
            "Tempo_Max_ms\tMassimi_mV\tTempo_Min_ms\tMinimi_mV",
        ]

        n_righe = max(len(res["val_max"]), len(res["val_min"]))
        for i in range(n_righe):
            t_mx = excel_format(res["t_max"][i], 1) if i < len(res["t_max"]) else ""
            v_mx = excel_format(res["val_max"][i], 6) if i < len(res["val_max"]) else ""
            t_mn = excel_format(res["t_min"][i], 1) if i < len(res["t_min"]) else ""
            v_mn = excel_format(res["val_min"][i], 6) if i < len(res["val_min"]) else ""
            righe_txt.append(f"{t_mx}\t{v_mx}\t{t_mn}\t{v_mn}")

        righe_txt.extend([
            "",
            "--- TRASFORMATA DI FOURIER (FFT) PER EXCEL (seleziona e incolla) ---",
            "Frequenza_Hz\tAmpiezza_FFT_mV",
        ])
        for f_hz, amp_mv in zip(res["xf"], res["ampiezza_fft"]):
            righe_txt.append(f"{excel_format(f_hz, 4)}\t{excel_format(amp_mv, 6)}")

        with open(percorso_txt, "w", encoding="utf-8") as f_out:
            f_out.write("\n".join(righe_txt))

        print(
            f"  -> Foglio '{nome_foglio}' | Freq FFT: {excel_format(res['freq_fft_hz'], 2)} Hz | "
            f"Max: {len(res['val_max'])} ({excel_format(res['media_max'], 2)} mV) | "
            f"Min: {len(res['val_min'])} ({excel_format(res['media_min'], 2)} mV) -> Salvato: {percorso_txt}"
        )

        if STAMPA_FFT_IN_CONSOLE:
            print("     [FFT per Excel - Frequenza_Hz\\tAmpiezza_FFT_mV]")
            for f_hz, amp_mv in zip(res["xf"], res["ampiezza_fft"]):
                print(f"     {excel_format(f_hz, 4)}\t{excel_format(amp_mv, 6)}")

        riepilogo_globale.append(
            f"{nome_file}\t{nome_foglio}\t{excel_format(res['freq_fft_hz'], 4)}\t"
            f"{excel_format(res['periodo_fft_ms'], 2)}\t{excel_format(res['freq_picchi_hz'], 4)}\t"
            f"{len(res['val_max'])}\t{len(res['val_min'])}\t"
            f"{excel_format(res['media_max'])}\t{excel_format(res['media_min'])}\t"
            f"{excel_format(res['ampiezza_pp_grezza'])}\t{excel_format(res['ampiezza_pp_filtrata'])}"
        )

percorso_riepilogo = os.path.join(CARTELLA_OUTPUT, nome_riepilogo)
with open(percorso_riepilogo, "w", encoding="utf-8") as f_rep:
    f_rep.write("\n".join(riepilogo_globale))

print(f"\nElaborazione completata! Riepilogo salvato in: {percorso_riepilogo}")
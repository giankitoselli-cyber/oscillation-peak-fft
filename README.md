# Oscillation Peak & FFT Analyzer

Pipeline in Python per l'analisi automatizzata in batch di tracciati temporali di tensione generati da dispositivi piezoelettrici accoppiati ad attuatori polimerici fotoresponsivi in regime di **oscillazione continua**.

Lo script combina analisi spettrale (FFT) e filtraggio digitale passa-banda per estrarre in modo adattivo frequenza di oscillazione, ampiezza picco-picco grezza e ampiezza picco-picco depurata da deriva termica e interferenze di rete.

---

## Principio di funzionamento

Per ciascun file o foglio di lavoro valido, lo script esegue quattro passaggi in sequenza:

1. **Parsing e ricampionamento uniforme:** individua automaticamente l'intestazione generata dal software di acquisizione *AOLA* (`Tempo_ms`, `Valore_mV`), gestisce separatori decimali sia con punto sia con virgola e ricampiona il segnale su una griglia temporale uniforme a **1000 Hz** ($\Delta t = 1\text{ ms}$) tramite interpolazione lineare.
2. **Analisi spettrale (FFT):** calcola la Trasformata di Fourier discreta single-sided sul segnale centrato rispetto alla media, normalizzata in $\text{mV}$, e identifica la frequenza dominante ($f_{\text{FFT}}$) e il periodo medio ($T_{\text{FFT}}$) nella banda meccanica attesa (default: **5–15 Hz**).
3. **Filtraggio passa-banda zero-phase:** applica un filtro Butterworth del 4° ordine (`2.5–22 Hz`, `scipy.signal.filtfilt`) per rimuovere la deriva lenta della linea di base e il rumore elettrico a **50 Hz** senza introdurre sfasamenti temporali.
4. **Rilevamento adattivo dei picchi e ancoraggio sul grezzo:**
   - Individua massimi e minimi locali sul segnale filtrato imponendo una distanza minima pari a $0.60 \cdot T_{\text{FFT}}$ e una prominenza proporzionale alla deviazione standard del segnale (`FATTORE_PROMINENZA * std`).
   - Rifinisce gli indici trovati ricercando l'estremo locale direttamente sul tracciato grezzo entro una finestra di $\pm 0.25 \cdot T_{\text{FFT}}$, calcolando sia l'ampiezza picco-picco reale (`Ampiezza_PP_Grezza_mV`) sia quella filtrata (`Ampiezza_PP_Filtrata_mV`).

---

## Formati supportati

Lo script elabora sia singoli file sia intere cartelle (iterando su tutti i fogli nei file multi-sheet):
- **Excel:** `.xlsx`, `.xls`
- **Testo tabellare:** `.csv`, `.txt` (rilevamento automatico del delimitatore)
- **Rich Text:** `.rtf` (tabelle esportate da acquisizioni legacy)

---

## Installazione

```bash
git clone [https://github.com/giankitoselli-cyber/oscillation-peak-fft.git](https://github.com/giankitoselli-cyber/oscillation-peak-fft.git)
cd oscillation-peak-fft
pip install -r requirements.txt
```

---

## Utilizzo

Passando il percorso di un singolo file o di un'intera cartella come argomento da terminale:

```bash
python batch_peak_fft.py ./sample_data
```

In alternativa, avviando lo script senza argomenti (`python batch_peak_fft.py`), verrà richiesto di inserire o trascinare il percorso direttamente nella console.

### Parametri configurabili (`batch_peak_fft.py`)

| Parametro | Default | Descrizione |
| :--- | :--- | :--- |
| `T_INIZIO_MS` / `T_FINE_MS` | `None` | Finestra temporale opzionale di analisi in $\text{ms}$ (`None` = intero tracciato) |
| `FREQ_MIN_ATTESA` / `FREQ_MAX_ATTESA` | `5.0` / `15.0` | Banda in $\text{Hz}$ entro cui ricercare il picco meccanico fondamentale |
| `FREQ_MAX_FFT_EXPORT` | `120.0` | Frequenza massima ($\text{Hz}$) esportata nella tabella dello spettro FFT |
| `FATTORE_PROMINENZA` | `0.20` | Sensibilità del rilevamento picchi (`0.15–0.30`) |

---

## Output generati

All'interno della directory di input viene creata automaticamente la sottocartella `risultati_txt/` contenente:

- **`<nome_file>__<foglio>.txt`:** report individuale con metriche riassuntive, tabella temporale dei picchi massimi/minimi e spettro FFT (`Frequenza_Hz`, `Ampiezza_FFT_mV`), formattati con separatore decimale a virgola e tabulazioni per l'incollaggio diretto in Excel.
- **`00_RIEPILOGO_GENERALE.txt`:** tabella cumulativa di tutti i tracciati elaborati nella sessione.

---

## Licenza

Distribuito sotto licenza **MIT**.
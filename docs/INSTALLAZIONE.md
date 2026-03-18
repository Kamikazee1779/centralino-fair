# Installazione locale del sistema CentralinoFair

## 1. Requisiti
- Windows
- Python installato solo sul PC di sviluppo/build
- Sul PC operativo bastano i due `.exe`

## 2. Costruzione dei `.exe` dal progetto sorgente
Dalla radice del progetto:

```powershell
pip install -r requirements-build.txt
.\build_exes.ps1
```

Questo genera:
- `dist/Centralino_GeneraRevisione.exe`
- `dist/Centralino_ConfermaEReport.exe`

## 3. Cartella operativa sul PC dell'incaricato
Copia la cartella operativa in un path fisso, consigliato:

```text
C:\CentralinoFair\
```

Dentro devono esistere almeno:
- `exe/`
- `input/`
- `data/`
- `config/`
- `output/csv/`
- `output/review/`
- `output/final/`
- `archive/state_backups/`
- `archive/review_snapshots/`
- `archive/final_reports/`
- `logs/`

## 4. Cosa copiare nel PC operativo
- i due `.exe` dentro `exe/`
- `config/config_fairness.json`
- `config/app_settings.json`
- `data/stato_persone.csv`
- `data/stato_persone_template_reset.csv`
- la struttura di cartelle vuota

## 5. Primo test
1. Sostituisci `input/centralino_settimana.xlsx` con un file reale.
2. Esegui `Centralino_GeneraRevisione.exe`.
3. Controlla che venga creato `output/review/review_settimana.xlsx`.
4. Modifica e salva il review workbook.
5. Esegui `Centralino_ConfermaEReport.exe`.
6. Controlla che venga creato `output/final/report_settimana_finale.xlsx`.

# CentralinoFair

Sistema locale per la distribuzione equa dei turni di centralino.

## Componenti principali
- `Centralino_GeneraRevisione.exe`: genera la proposta di settimana e il workbook di revisione umana.
- `Centralino_ConfermaEReport.exe`: conferma le scelte umane, aggiorna lo stato storico e genera il report finale.

## Struttura operativa consigliata
```text
C:\CentralinoFair\
├── exe\
├── input\
├── data\
├── config\
├── output\csv\
├── output\review\
├── output\final\
├── archive\state_backups\
├── archive\review_snapshots\
├── archive\final_reports\
└── logs\
```

## Documentazione
Vedi `docs/` per:
- installazione
- uso settimanale
- reset annuale
- passaggio di consegne

# CentralinoFair — EXE deployment guide

## Objetivo
Generar dos ejecutables Windows:

1. **Centralino_GeneraRevisione.exe**
2. **Centralino_ConfermaEReport.exe**

Ambos asumen una instalación local con un workspace fijo como este:

```text
C:\CentralinoFair\
├── input\
├── data\
├── config\
├── output\
│   ├── csv\
│   ├── review\
│   └── final\
├── archive\
├── logs\
├── docs\
└── exe\
```

## Qué hace cada EXE

### 1. Centralino_GeneraRevisione.exe
Ejecuta internamente:
- fairness engine
- build review workbook

Produce principalmente:
- `output/csv/raccomandazione_settimana.csv`
- `output/csv/review_options_per_slot.csv`
- `output/review/review_settimana.xlsx`

### 2. Centralino_ConfermaEReport.exe
Ejecuta internamente:
- conferma_settimana
- promoción del nuevo estado histórico
- report_settimana

Produce principalmente:
- `output/csv/applied_assignments.csv`
- `output/csv/people_summary_post_conferma.csv`
- `output/csv/stato_persone_post_conferma.csv`
- `output/final/report_settimana_finale.xlsx`
- reemplaza `data/stato_persone.csv` por la nueva versión confirmada
- guarda backup del estado anterior en `archive/state_backups/`

## Cómo preparar el proyecto antes del build

En el repo fuente debes tener, como mínimo:

```text
src/
├── parser_excel.py
├── fairness_engine.py
├── build_review_workbook.py
├── conferma_settimana.py
├── report_settimana.py
├── generate_review_app.py
└── confirm_and_report_app.py
```

Y en `config/` debe existir:
- `config_fairness.json`
- `app_settings.json`

## Cómo construir los EXE

Desde la raíz del proyecto, con el environment activado:

```powershell
pip install pyinstaller
```

### Build con consola visible (recomendado al principio)

```powershell
.\build_exes.ps1
```

### Build sin consola

```powershell
.\build_exes.ps1 -Windowed
```

Los EXE aparecerán en `dist/`.

## Instalación en el PC del encargado

1. Copia toda la carpeta de trabajo a la ruta final, por ejemplo:
   - `C:\CentralinoFair\`
2. Copia dentro de `C:\CentralinoFair\exe\` estos dos archivos:
   - `Centralino_GeneraRevisione.exe`
   - `Centralino_ConfermaEReport.exe`
3. Verifica que exista `config\app_settings.json`.
4. Verifica que exista `input\centralino_settimana.xlsx`.
5. Verifica que exista `data\stato_persone.csv`.

## Flujo semanal del encargado

### Paso 1
Descargar el Excel semanal y reemplazar:
- `input/centralino_settimana.xlsx`

### Paso 2
Ejecutar:
- `exe/Centralino_GeneraRevisione.exe`

### Paso 3
Abrir:
- `output/review/review_settimana.xlsx`

Hacer los cambios humanos y guardar.

### Paso 4
Ejecutar:
- `exe/Centralino_ConfermaEReport.exe`

### Paso 5
Revisar:
- `output/final/report_settimana_finale.xlsx`

## Reset anual

Mantén una plantilla base de:
- `data/stato_persone_template_reset.csv`

Al inicio del nuevo año académico:
1. archiva la instalación anterior;
2. restaura `stato_persone.csv` desde esa plantilla;
3. limpia `output/`, `archive/` y `logs/` si quieres empezar limpio.

## Sugerencia práctica
Durante las primeras semanas, usa la versión **con consola visible**. Facilita muchísimo depurar si algo falla.

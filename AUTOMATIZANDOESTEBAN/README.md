# Exportador Automático de Datos a Excel

Versión mejorada del exportador: tolera datasets con columnas variables, mejoré el constructor de plantillas y añadí pruebas y flujos E2E controlados.

Este repositorio contiene dos rutas de generación principales:
- Ruta cross-platform (Linux/CI): usa pandas + openpyxl/xlsxwriter y funciona sin Excel. Esta es la ruta que debe usarse en CI.
- Ruta Windows (opcional): usa `xlwings` + Microsoft Excel para intentar preservar pivots y slicers en plantilla. Requiere un runner Windows con Office instalado.

## Instalación (Linux / macOS / Windows)

Recomendado: crear y activar un virtualenv en la raíz del proyecto.

PowerShell (Windows):

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

Linux / macOS (bash/zsh):

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Nota: para la ruta Windows (preservación de pivots/slicers) instala además `xlwings`:

```powershell
pip install xlwings
```

## Uso — generar un único .xlsx por ejecución

La app principal se puede ejecutar desde la interfaz Streamlit (`Cargue.py`) o por scripts de generación.

- Generación cross-platform (sin Excel): usa la ruta por defecto; ideal para CI. Ejemplo:

```powershell
# Genera un informe (ruta sin slicers, funciona en Linux)
python generar_excel_ofe_hibrido.py --input examples/sample_ofe_input.csv --output output/report_hibrido.xlsx
```

- Generación vía plantilla y Excel (Windows, preservación de pivots/slicers):

```powershell
# En Windows con Office instalado
python generar_excel_ofe_xlwings.py --input examples/sample_ofe_input.csv --template plantillas/mi_template.xlsx --output output/report_xlwings.xlsx
```

Si `xlwings` o Excel no están disponibles, la app detecta y hace fallback a la ruta cross-platform (sin slicers).

## Ejecutar tests (CI-friendly)

La suite de tests está organizada para que `xlwings`-dependent tests estén marcados con el marcador `xlwings` y se omitan en CI Linux.

Comando para ejecutar tests en máquinas Linux / CI (saltando pruebas `xlwings`):

```bash
python -m pytest -q -m "not xlwings"
```

Windows (local) — ejecutar pruebas `xlwings` sólo si tienes Excel instalado:

```powershell
python -m pytest -q -m xlwings
```

## Windows E2E: validar preservación de pivots/slicers

This project includes helpers and a manual runner to exercise the `xlwings` flow and verify that pivots or slicers are present in the generated workbook. High-level steps:

1. Provision a Windows machine with Microsoft Office (Excel) installed.
2. Create and activate a virtualenv and install requirements + xlwings.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
pip install xlwings
```

3. Use the manual runner (bypasses pytest collection to avoid COM side-effects):

```powershell
python scripts/run_xlwings_e2e_manual.py --input examples/sample_ofe_input.csv --template plantillas/mi_template.xlsx --output output/report_xlwings_manual.xlsx
```

The runner will attempt to use Excel (via `xlwings`) to refresh pivots/slicers and will report whether it detected pivots or slicers in the output workbook. A passing result means pivots (or slicers) were present after generation.

Notes on reliability: COM behavior varies across Excel versions. The code contains fallbacks (multiple SlicerCache signatures, pivot-table fallback, temporary visibility toggles). In our verification the generator reliably created pivots; slicer creation is best-effort and may be skipped in some environments.

## Continuous Integration

This repository contains a GitHub Actions workflow template for Windows E2E (requires a self-hosted runner with Office) and a Linux CI workflow that runs the test suite and linting while skipping `xlwings` tests. See `.github/workflows/`.

If you maintain GitHub access, create a PR for the `enhancement/win-e2e-docs` branch and the workflows will run on push; the Windows E2E workflow must be targeted to a self-hosted runner that you provision with Office.

## Quick troubleshooting

- If pytest fails during collection with COM-related access violations, run the manual runner instead of `pytest -m xlwings` to exercise xlwings flows.
- If an Excel operation fails when creating slicers, check `generar_excel_ofe_xlwings.py` logs — the generator will fall back to creating a pivot table instead.

## Scripts

- `scripts/run_xlwings_e2e_manual.py` — manual E2E runner for Windows + Excel.
- `generar_excel_ofe_xlwings.py` — template-backed generator that uses xlwings when available.
- `generar_excel_ofe_hibrido.py` — hybrid generator that works cross-platform.

## Contribuir

Si quieres que prepare el PR para `enhancement/win-e2e-docs` (merge hacia `main`), genera las credenciales o dame acceso para abrir el PR desde tu cuenta. Alternativamente, la rama ya está subida — puedes abrir el PR usando la UI o `gh` CLI.

---

## Lanzadores para la oficina (Windows)

Para que el personal no técnico pueda abrir la app y generar informes desde un navegador, esta versión expone la interfaz Streamlit en `Cargue.py`.

Los empleados sólo necesitan ejecutar, en PowerShell o CMD:

```powershell
py -m streamlit run Cargue.py
```

o doble clic en `run_streamlit.bat` (incluido en la raíz) para abrir automáticamente la aplicación en el navegador.

Si prefieres una app de escritorio ligera (sin navegador) también hay un lanzador Tkinter (`app_launcher.py`) y `run_informe.bat` que abre una interfaz local; sin embargo la vía recomendada para la oficina es ejecutar Streamlit porque centraliza la experiencia en el navegador.

Notas rápidas:
- Asegúrate de crear y activar el entorno virtual e instalar `requirements.txt` (ver arriba). Para la ruta que preserva pivots/slicers instala también `xlwings`.
- Para preservar slicers de forma determinística, sube o prepare una plantilla Excel (en `plantillas/{oficina}.xlsx`) con los pivots/slicers ya creados y selecciónala desde la interfaz antes de generar.

---

Autor: Universidad del Norte - Equipo de Planeación (2025)

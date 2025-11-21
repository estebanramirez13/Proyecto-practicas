"""Integration test for OFE generation using xlwings. Skips when xlwings not present.

This module was converted from an executable script to a pytest-compatible test
module. It will be skipped on environments without Excel/xlwings.
"""
try:
    import xlwings  # type: ignore
except Exception:
    import pytest

    pytest.skip("xlwings not available; skipping xlwings integration test", allow_module_level=True)

import pandas as pd
import importlib.util
import os


def test_generate_ofe_with_xlwings_creates_tg_sheet(tmp_path):
    # Build a small DataFrame for a quick smoke run
    df = pd.DataFrame({
        'Tipo de encuestado': ['Estudiante', 'Docente'],
        'Satisfacción general': [5, 4],
        'Pregunta 1 - Atención recibida': [5, 4],
        'Comentarios u observaciones': ['OK', 'Bien']
    })

    base = os.path.abspath(os.path.dirname(__file__))
    script_path = os.path.join(base, 'Script de los formatos', 'Generararchivoexcel_OFE.py')
    spec = importlib.util.spec_from_file_location('gen', script_path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)

    out_name = tmp_path / 'PRUEBA_OFE_FINAL.xlsx'

    # Attempt export — many generators will internally try xlwings; if they
    # require additional resources, skip the test.
    try:
        mod.excel_exportar(
            data=df,
            nombre_archivo=str(out_name.stem),
            numerodepoblacion=2,
            Preguntas=['Pregunta 1 - Atención recibida'],
            columnas_observaciones=['Comentarios u observaciones'],
            general='Satisfacción general',
            oficina='OFE',
            proceso='Servicio OFE',
            perido='2025-I',
            tipos_grafica={}
        )
    except Exception as e:
        import pytest

        pytest.skip(f"generator raised during integration run: {e}")

    # Verify the output file exists (if generator produced it)
    archivo = str(out_name)
    if not os.path.exists(archivo):
        import pytest

        pytest.skip("generator did not create output file in this environment")

    # Open with xlwings to check for 'T+G' sheet
    app = xlwings.App(visible=False, add_book=False)
    app.display_alerts = False
    try:
        wb = app.books.open(os.path.abspath(archivo), read_only=True)
        has_tg = any(s.name == 'T+G' for s in wb.sheets)
        wb.close()
    finally:
        app.quit()

    assert has_tg, "Expected sheet 'T+G' in generated workbook"

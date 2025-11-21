"""Quick xlwings cloning test — skips if xlwings is not available.

This module contains an integration-style test that requires Excel via xlwings.
We skip the entire module when xlwings cannot be imported to avoid fatal COM
errors on machines without Excel.
"""
try:
    import xlwings  # type: ignore
except Exception:
    import pytest

    pytest.skip("xlwings not available; skipping xlwings integration test", allow_module_level=True)

from clonar_tg_xlwings_rapido import clonar_tg_con_xlwings_rapido


def test_clonador_rapido_runs_with_xlwings():
    # This is a smoke test that should be run on Windows with Excel.
    # It is intentionally minimal here to avoid side-effects in CI.
    archivo_ref = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"
    # If the reference file is not present, skip rather than fail.
    import os
    if not os.path.exists(archivo_ref):
        import pytest

        pytest.skip("reference template not found; skip heavy xlwings test")

    wb = xlwings.Book()  # creates a new workbook
    try:
        TG = clonar_tg_con_xlwings_rapido(archivo_ref, wb, [], 'B', 3)
    finally:
        try:
            wb.close()
        except Exception:
            pass

"""Integration-style clonador test using xlwings. Skips when xlwings not available.

Converted from a script to a pytest module. The heavy test is skipped when
xlwings or the reference template is missing.
"""
try:
    import xlwings  # type: ignore
except Exception:
    import pytest

    pytest.skip("xlwings not available; skipping xlwings integration test", allow_module_level=True)

from clonar_tg_xlwings import clonar_tg_con_xlwings


def test_clonador_with_xlwings_runs():
    archivo_ref = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"
    import os
    if not os.path.exists(archivo_ref):
        import pytest

        pytest.skip("reference template not present; skip heavy xlwings test")

    wb = xlwings.Book()
    try:
        TG = clonar_tg_con_xlwings(archivo_ref, wb, [], 'B', 3)
    finally:
        try:
            wb.close()
        except Exception:
            pass

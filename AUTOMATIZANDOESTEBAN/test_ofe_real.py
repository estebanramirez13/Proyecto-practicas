import os
import importlib.util
import pandas as pd
import pytest

# Paths (machine-local dataset used for manual Windows E2E). Tests will skip when missing.
DATASET = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Calidad_OFE_02102025.xlsx"


def _load_dataset_or_skip():
    if not os.path.exists(DATASET):
        pytest.skip(f"Dataset no encontrado: {DATASET}")
    return pd.read_excel(DATASET)


def test_ofe_real_generation(tmp_path):
    """E2E smoke: generate an OFE report from the real dataset.

    This test is intentionally skipped on CI unless the dataset exists on the runner.
    It runs locally on a Windows machine with Excel when the user places the dataset.
    """
    df = _load_dataset_or_skip()

    # Import generator module dynamically (keeps test import-safe)
    script_path = os.path.abspath(os.path.join(os.path.dirname(__file__), 'Script de los formatos', 'Generararchivoexcel_OFE.py'))
    spec = importlib.util.spec_from_file_location("modulo_ofe", script_path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)

    out_path = tmp_path / "PRUEBA_OFE_REAL"

    # Call generator; it will write <out_path>.xlsx
    mod.excel_exportar(
        df,
        str(out_path),
        len(df),
        [],
        [c for c in df.columns if any(p in c.lower() for p in ["coment", "observa", "sugeren"])],
        next((c for c in df.columns if "general" in c.lower()), ""),
        "OFE",
        "Servicio OFE",
        "202530",
        {}
    )

    generated = out_path.with_suffix('.xlsx')
    assert generated.exists(), f"Archivo no generado: {generated}"

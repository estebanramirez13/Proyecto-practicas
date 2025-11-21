"""Test con dataset real OFE (E2E local).

This test is skipped when the real dataset is not available on the runner.
It's intended for manual Windows/E2E verification only.
"""
import os
import importlib.util
import pandas as pd
import pytest


RUTA_DATA = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Calidad_OFE_02102025.xlsx"


def _load_or_skip():
    if not os.path.exists(RUTA_DATA):
        pytest.skip(f"Dataset no encontrado: {RUTA_DATA}")
    return pd.read_excel(RUTA_DATA)


def test_ofe_dataset_real_e2e(tmp_path):
    df = _load_or_skip()

    # Importar módulo OFE de forma dinámica
    spec = importlib.util.spec_from_file_location(
        "ofe_module",
        os.path.abspath(os.path.join(os.path.dirname(__file__), 'Script de los formatos', 'Generararchivoexcel_OFE.py'))
    )
    ofe_module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(ofe_module)

    out = tmp_path / "PRUEBA_OFE_REAL"

    # Ejecutar generación en modo plantilla (si el template existe dentro del repo)
    ofe_module.excel_exportar(
        data=df,
        nombre_archivo=str(out),
        numerodepoblacion=len(df),
        Preguntas=[],
        columnas_observaciones=[],
        general="",
        oficina="OFE",
        proceso="Servicio OFE",
        perido="2025-1",
        tipos_grafica={},
        habilitar_filtros=True,
        usar_plantilla=True
    )

    generated = out.with_suffix('.xlsx')
    assert generated.exists(), f"Archivo no generado: {generated}"

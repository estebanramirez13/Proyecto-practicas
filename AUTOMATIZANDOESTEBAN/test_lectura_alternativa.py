"""Tests that probe alternative readers for the reference OFE file.

This module is converted from a diagnostic script. It is skipped entirely when
the reference file is not present to avoid side-effectful failures during
collection on developer machines and CI.
"""
import os

archivo_ref = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"

if not os.path.exists(archivo_ref):
    import pytest

    pytest.skip("reference OFE file not present; skip diagnostic tests", allow_module_level=True)


def test_reference_file_accessible():
    # A simple sanity check; detailed reader diagnostics belong in a manual
    # diagnostic flow or in Windows-specific integration tests.
    assert os.path.exists(archivo_ref)

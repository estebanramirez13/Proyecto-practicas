"""Test del método VBA"""
import sys
sys.path.insert(0, r'C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN')

from tools.slicer_injector_vba import inject_slicers_with_vba

archivo = r"TEST_OFE.xlsx"

columnas = ["Facultad_Escuela", "Programa", "Dependencia"]

print(f"Probando VBA con: {archivo}")
print(f"Columnas: {columnas}")

success, message = inject_slicers_with_vba(archivo, columnas)

print(f"\n{'='*60}")
print(f"Resultado: {'ÉXITO' if success else 'FALLO'}")
print(f"Mensaje:\n{message}")
print(f"{'='*60}")

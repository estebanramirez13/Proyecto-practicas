"""
Test de sanitización de nombres de columnas
"""
import re

# Nombres problemáticos del usuario
nombres_originales = [
    "Recursos: - Recursos Tecnológicos",
    "Servicios: - Formación",
    "Personal de la Biblioteca: - Personal",
    "Apellido del destinatario",
    "Oficina",
    "Departamento"
]

print("=" * 80)
print("TEST DE SANITIZACIÓN DE COLUMNAS")
print("=" * 80)

for nombre in nombres_originales:
    # Aplicar misma lógica que Cargue.py
    sanitized = re.sub(r'[^a-zA-Z0-9_\sáéíóúÁÉÍÓÚñÑ]', '', nombre)
    sanitized = re.sub(r'\s+', '_', sanitized)
    sanitized = sanitized.strip('_')
    
    print(f"\nOriginal: '{nombre}'")
    print(f"→ Sanitizado: '{sanitized}'")
    print(f"  Cambió: {'❌ SÍ' if nombre != sanitized else '✅ NO'}")

print("\n" + "=" * 80)
print("Los nombres sanitizados NO tienen caracteres especiales como : - / \\")
print("Por lo tanto, los slicers deberían crearse correctamente")
print("=" * 80)

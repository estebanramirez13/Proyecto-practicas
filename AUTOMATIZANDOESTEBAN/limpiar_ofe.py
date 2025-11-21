"""
Script para limpiar el archivo OFE removiendo el código antiguo de T+G (líneas 93-606)
"""

# Leer el archivo actual restaurado
with open('Script de los formatos/Generararchivoexcel_OFE.py', 'r', encoding='utf-8') as f:
    lines = f.readlines()

print(f"Total de líneas antes: {len(lines)}")
print(f"Línea 91: {lines[90][:100]}")
print(f"Línea 92: {lines[91][:100]}")
print(f"Línea 93: {lines[92][:100]}")
print(f"Línea 606: {lines[605][:100]}")
print(f"Línea 607: {lines[606][:100]}")
print(f"Línea 608: {lines[607][:100]}")

# Las líneas 93-606 son las que necesitamos remover (índices 92-605 en Python)
# Mantener líneas 1-92 y líneas 607+
new_lines = lines[:92] + lines[606:]

print(f"\nTotal de líneas después: {len(new_lines)}")
print(f"Última línea antes del corte: {new_lines[91][:100]}")
print(f"Primera línea después del corte: {new_lines[92][:100]}")

# Guardar el archivo limpiado
with open('Script de los formatos/Generararchivoexcel_OFE.py', 'w', encoding='utf-8') as f:
    f.writelines(new_lines)

print("\n✅ Archivo limpiado exitosamente!")
print(f"Se eliminaron {len(lines) - len(new_lines)} líneas")

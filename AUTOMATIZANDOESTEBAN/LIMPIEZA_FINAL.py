"""
🧹 LIMPIEZA FINAL DE ARCHIVO OFE
================================
Elimina TODAS las líneas problemáticas (94-524) que contienen:
- hidden_sheet
- control_renglon
- Formato_satis_import
- rango_columna_excel
- Lista_rango_nsp
- id_row_grafica
- id_row_isc

Deja solo:
✅ Función principal + imports (1-92)
✅ Clonador T+G (93)
✅ Metodología y Comentarios (525+)
"""

import os

# Cambiar al directorio correcto
os.chdir(r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Script de los formatos")

archivo = "Generararchivoexcel_OFE.py"

print("📖 Leyendo archivo OFE...")
with open(archivo, 'r', encoding='utf-8') as f:
    lineas = f.readlines()

print(f"✓ Total de líneas: {len(lineas)}")

# Eliminar líneas 93-524 (índices Python 92-523)
print(f"🗑️  Eliminando líneas 94-524 (código problemático)...")
lineas_limpias = lineas[:93] + lineas[524:]

print(f"✓ Nuevas líneas totales: {len(lineas_limpias)}")
print(f"✓ Se eliminaron {len(lineas) - len(lineas_limpias)} líneas")

print("💾 Guardando archivo limpio...")
with open(archivo, 'w', encoding='utf-8') as f:
    f.writelines(lineas_limpias)

print("\n" + "="*60)
print("✅ LIMPIEZA FINAL COMPLETADA!")
print("="*60)
print(f"\n📊 Resumen:")
print(f"   • Líneas antes: {len(lineas)}")
print(f"   • Líneas después: {len(lineas_limpias)}")
print(f"   • Líneas eliminadas: {len(lineas) - len(lineas_limpias)}")
print(f"\n🎯 Estructura final:")
print(f"   • Líneas 1-92: Función principal + Digitación")
print(f"   • Línea 93: Clonador T+G")
print(f"   • Líneas 94+: Metodología y Comentarios")
print(f"\n✨ El archivo está listo para generar reportes OFE")
input("\n\nPresiona ENTER para cerrar...")

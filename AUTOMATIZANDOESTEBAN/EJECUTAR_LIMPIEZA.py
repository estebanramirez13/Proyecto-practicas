"""
SCRIPT DE LIMPIEZA PROFESIONAL
Este script se auto-ejecuta y limpia el archivo OFE
"""
import sys
import os

# Cambiar al directorio correcto
os.chdir(r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN')

# Leer archivo
print("📖 Leyendo archivo OFE...")
with open('Script de los formatos/Generararchivoexcel_OFE.py', 'r', encoding='utf-8') as f:
    lines = f.readlines()

print(f"✓ Total de líneas: {len(lines)}")

# Verificar que tengamos el código antiguo
if len(lines) < 700:
    print("⚠️  El archivo parece estar ya limpio o tiene un formato diferente")
    print(f"   Solo tiene {len(lines)} líneas")
    sys.exit(0)

# Remover líneas 93-606 (índices 92-605 en Python)
print(f"🗑️  Eliminando líneas 93-606 (código antiguo T+G)...")
new_lines = lines[:92] + lines[606:]

print(f"✓ Nuevas líneas totales: {len(new_lines)}")
print(f"✓ Se eliminaron {len(lines) - len(new_lines)} líneas")

# Guardar
print("💾 Guardando archivo limpio...")
with open('Script de los formatos/Generararchivoexcel_OFE.py', 'w', encoding='utf-8') as f:
    f.writelines(new_lines)

print("\n" + "="*60)
print("✅ LIMPIEZA COMPLETADA EXITOSAMENTE!")
print("="*60)
print(f"\n📊 Resumen:")
print(f"   • Líneas antes: {len(lines)}")
print(f"   • Líneas después: {len(new_lines)}")
print(f"   • Líneas eliminadas: {len(lines) - len(new_lines)}")
print(f"\n🎯 El archivo está listo para usar el clonador T+G")
print(f"   Ahora puedes generar reportes OFE normalmente.")

"""Arreglar generación de slicers - simplificado"""
import os
os.chdir(r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN")

# 1. Verificar archivo actual
import zipfile
print("=== VERIFICANDO ARCHIVO ACTUAL ===")
with zipfile.ZipFile('INFORME_TBA_CON_SLICERS.xlsx') as z:
    slicer_files = [n for n in z.namelist() if 'slicer' in n.lower()]
    print(f"Archivos slicer: {len(slicer_files)}")
    for f in slicer_files:
        print(f"  - {f}")

# 2. El problema: solo hay 1 slicer, debían ser 2
print("\n=== DIAGNÓSTICO ===")
print("Problema: Solo 1 slicer creado (debían ser 2)")
print("Causa probable: xlwings/VBS fallaron en el segundo slicer")

# 3. Solución: Eliminar límite de preguntas en Cargue.py
print("\n=== SOLUCIÓN ===")
print("Cambiando Cargue.py para siempre intentar slicers cuando el usuario lo pide")

# Leer Cargue.py
with open('Cargue.py', 'r', encoding='utf-8') as f:
    content = f.read()

# Buscar la línea que limita por preguntas
old_line = "will_attempt = num_questions <= MAX_QUESTIONS_FOR_SLICERS"
new_line = "will_attempt = True  # Siempre intentar si el usuario lo pidió"

if old_line in content:
    content = content.replace(old_line, new_line)
    
    # También comentar la línea que marca reason_skipped
    content = content.replace(
        "if num_questions > MAX_QUESTIONS_FOR_SLICERS:\n                                        reason_skipped = 'questions_exceed'\n                                        will_attempt = False",
        "# Removido: límite de preguntas - ahora siempre intenta si usuario lo pide"
    )
    
    with open('Cargue.py', 'w', encoding='utf-8') as f:
        f.write(content)
    
    print("✓ Cargue.py actualizado")
    print("  Ahora siempre intentará agregar slicers cuando el usuario lo pida")
else:
    print("⚠ No se encontró la línea a cambiar (quizás ya está modificado)")

print("\n=== SIGUIENTE PASO ===")
print("Abre la app Streamlit y genera un nuevo informe con slicers")
print("Usa Tba.xlsx como dataset")

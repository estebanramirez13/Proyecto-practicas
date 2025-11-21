"""
Script para diagnosticar el archivo exportado y ver qué está pasando
"""
import xlwings as xw
import os

archivo = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\exportado (15).xlsx"

print(f"📂 Diagnosticando: {archivo}")
print(f"   Existe: {os.path.exists(archivo)}")
print(f"   Tamaño: {os.path.getsize(archivo) / 1024:.1f} KB\n")

app = xw.App(visible=False, add_book=False)
app.display_alerts = False

try:
    print("🔍 Intentando abrir con xlwings...")
    wb = app.books.open(archivo, update_links=False, read_only=True, corrupt_load=1)
    
    print(f"✅ Archivo abierto exitosamente")
    print(f"\n📄 Hojas encontradas ({len(wb.sheets)}):")
    for i, sheet in enumerate(wb.sheets, 1):
        print(f"   {i}. '{sheet.name}' - Visible: {sheet.visible}")
    
    # Verificar si hay hoja T+G
    tiene_tg = any(s.name == 'T+G' for s in wb.sheets)
    print(f"\n{'✅' if tiene_tg else '❌'} Hoja 'T+G': {'Presente' if tiene_tg else 'FALTANTE'}")
    
    wb.close()
    print("\n✅ Diagnóstico completado")
    
except Exception as e:
    print(f"\n❌ ERROR al abrir archivo: {e}")
    import traceback
    traceback.print_exc()

finally:
    app.quit()

"""
Test con copia del archivo
"""
import xlwings as xw
import os

file_path = "PRUEBA_REAL_COPIA.xlsx"
file_path_abs = os.path.abspath(file_path)

print(f"Archivo: {file_path}")
print(f"Ruta absoluta: {file_path_abs}")
print(f"¿Existe?: {os.path.exists(file_path_abs)}")

try:
    print("\n1. Creando app xlwings...")
    app = xw.App(visible=False, add_book=False)
    app.api.DisplayAlerts = False
    
    print("2. Abriendo archivo...")
    wb = app.books.open(file_path_abs)
    
    print(f"3. Archivo abierto: {wb.name}")
    print(f"4. Hojas: {[s.name for s in wb.sheets]}")
    
    # Verificar tabla TB
    print("\n5. Buscando tabla TB...")
    found = False
    for sheet in wb.sheets:
        try:
            tbl = sheet.api.ListObjects("TB")
            print(f"   ✓ Tabla TB encontrada en hoja '{sheet.name}'")
            print(f"   Columnas: {[col.Name for col in tbl.ListColumns]}")
            found = True
            break
        except Exception:
            continue
    
    if not found:
        print("   ✗ Tabla TB NO encontrada")
    
    print("\n6. Cerrando...")
    wb.close()
    app.quit()
    
    print("\n✅ SUCCESS - xlwings funciona correctamente con el archivo")
    
except Exception as e:
    print(f"\n❌ ERROR: {e}")
    import traceback
    traceback.print_exc()

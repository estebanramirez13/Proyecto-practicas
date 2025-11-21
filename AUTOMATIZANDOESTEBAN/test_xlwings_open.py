"""
Test simple de abrir archivo con xlwings
"""
import xlwings as xw
import os

file_path = "PRUEBA_REAL.xlsx"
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
    
    print("5. Cerrando...")
    wb.close()
    app.quit()
    
    print("✅ SUCCESS - xlwings puede abrir el archivo correctamente")
    
except Exception as e:
    print(f"❌ ERROR: {e}")
    import traceback
    traceback.print_exc()

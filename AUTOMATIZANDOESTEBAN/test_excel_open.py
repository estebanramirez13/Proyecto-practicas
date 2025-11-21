"""
Test para verificar si podemos abrir el archivo Excel generado
"""
import win32com.client
import pythoncom
import os
import time

# Ruta del último archivo generado
archivo = r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\Informe_OFE.xlsx"

if not os.path.exists(archivo):
    print(f"❌ Archivo NO existe: {archivo}")
    exit(1)

print(f"✓ Archivo existe: {archivo}")
print(f"✓ Tamaño: {os.path.getsize(archivo)} bytes")

# Esperar un momento
print("Esperando 5 segundos...")
time.sleep(5)

# Intentar abrir con win32com
try:
    print("\n=== INICIANDO TEST ===")
    pythoncom.CoInitialize()
    
    print("Creando Excel.Application...")
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = True  # VISIBLE para ver qué pasa
    excel.DisplayAlerts = False
    
    print(f"\nIntentando abrir: {archivo}")
    
    # Intentar con diferentes métodos
    print("\n[Método 1] Abriendo con ruta simple...")
    try:
        wb = excel.Workbooks.Open(archivo)
        print("✓✓✓ ÉXITO - Archivo abierto")
        
        # Ver las hojas
        print(f"\nHojas en el libro:")
        for sheet in wb.Worksheets:
            print(f"  - {sheet.Name}")
        
        # Ver las tablas
        print(f"\nTablas encontradas:")
        for sheet in wb.Worksheets:
            try:
                for tbl in sheet.ListObjects:
                    print(f"  - {tbl.Name} en '{sheet.Name}'")
            except:
                pass
        
        input("\n Presiona ENTER para cerrar Excel...")
        wb.Close(SaveChanges=False)
        excel.Quit()
        
    except Exception as e:
        print(f"❌ ERROR: {e}")
        print(f"Tipo: {type(e)}")
        
        # Intentar con parámetros adicionales
        print("\n[Método 2] Intentando con parámetros adicionales...")
        try:
            wb = excel.Workbooks.Open(
                Filename=archivo,
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True
            )
            print("✓✓✓ ÉXITO con método 2")
            wb.Close(SaveChanges=False)
            excel.Quit()
        except Exception as e2:
            print(f"❌ ERROR método 2: {e2}")
            excel.Quit()
    
    pythoncom.CoUninitialize()
    
except Exception as e:
    print(f"\n❌ ERROR GENERAL: {e}")
    import traceback
    traceback.print_exc()

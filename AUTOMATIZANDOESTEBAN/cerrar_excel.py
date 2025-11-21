"""
Cierra todas las instancias de Excel para liberar archivos
"""
import xlwings as xw
import time

print("Cerrando todas las instancias de Excel...")

try:
    # Método 1: xlwings
    closed = 0
    for app in xw.apps:
        try:
            print(f"  Cerrando app {app}...")
            app.quit()
            closed += 1
        except Exception as e:
            print(f"  Error: {e}")
    
    print(f"\n✅ Cerradas {closed} instancias de Excel via xlwings")
    
except Exception as e:
    print(f"❌ Error: {e}")

# Esperar
time.sleep(2)

# Método 2: Taskkill forzado
import subprocess
try:
    print("\nForzando cierre de procesos Excel...")
    result = subprocess.run(["taskkill", "/F", "/IM", "EXCEL.EXE"], 
                          capture_output=True, text=True)
    print(result.stdout)
    if result.returncode == 0:
        print("✅ Excel cerrado forzosamente")
    else:
        print("ℹ️ No hay procesos Excel ejecutándose")
except Exception as e:
    print(f"Error en taskkill: {e}")

print("\n✅ LISTO - Todas las instancias de Excel cerradas")

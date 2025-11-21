"""
Ver fórmula completa sin truncar
"""
import xlwings as xw

generated_file = r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\PRUEBA_REAL.xlsx"

print(f"\n🔎 VIENDO FÓRMULA COMPLETA DE F28")
print("=" * 80)

app = xw.App(visible=False, add_book=False)
app.display_alerts = False

try:
    wb = app.books.open(generated_file)
    ws_tg = wb.sheets["T+G"]
    
    # Ver fórmula de F28 (uno de los porcentajes)
    cell = ws_tg.range("F28")
    print(f"\n📍 Celda: F28")
    print(f"📋 Valor: {cell.value}")
    print(f"📝 Fórmula completa:")
    print(f"{cell.formula}")
    
    print("\n" + "=" * 80)
    
    # Ver también G28 para comparar
    cell2 = ws_tg.range("G28")
    print(f"\n📍 Celda: G28")
    print(f"📋 Valor: {cell2.value}")
    print(f"📝 Fórmula completa:")
    print(f"{cell2.formula}")
    
    print("\n" + "=" * 80)
    
    # Ver K28 (que tiene valor 0.0)
    cell3 = ws_tg.range("K28")
    print(f"\n📍 Celda: K28")
    print(f"📋 Valor: {cell3.value}")
    print(f"📝 Fórmula completa:")
    print(f"{cell3.formula}")
    
    wb.close()
    
except Exception as e:
    print(f"\n❌ Error: {e}")
    import traceback
    traceback.print_exc()

app.quit()

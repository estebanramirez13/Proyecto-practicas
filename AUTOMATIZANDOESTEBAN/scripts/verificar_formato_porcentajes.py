"""
Verificar formato y valores de las celdas de porcentaje
"""
import xlwings as xw

generated_file = r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\PRUEBA_REAL.xlsx"

print(f"\n🔎 VERIFICANDO FORMATO Y VALORES DE PORCENTAJES")
print("=" * 80)

app = xw.App(visible=False, add_book=False)
app.display_alerts = False

try:
    wb = app.books.open(generated_file)
    ws_tg = wb.sheets["T+G"]
    
    print(f"\n📊 FILA 28 (Pregunta 1) - Valores y formatos:")
    print("-" * 80)
    
    total = 0
    for col in ['F', 'G', 'H', 'I', 'J', 'K']:
        cell = ws_tg.range(f"{col}28")
        valor = cell.value
        formato = cell.number_format
        
        print(f"\n{col}28:")
        print(f"  Valor: {valor}")
        print(f"  Formato: {formato}")
        
        if valor is not None and isinstance(valor, (int, float)):
            total += valor
            print(f"  Como %: {valor * 100:.1f}%")
    
    print(f"\n" + "=" * 80)
    print(f"SUMA TOTAL: {total}")
    print(f"SUMA COMO %: {total * 100:.1f}%")
    
    print(f"\n💡 Si la suma es 1.0 (100%), las fórmulas están bien")
    print(f"   Solo falta aplicar formato de porcentaje a las celdas")
    
    wb.close()
    
except Exception as e:
    print(f"\n❌ Error: {e}")
    import traceback
    traceback.print_exc()

app.quit()

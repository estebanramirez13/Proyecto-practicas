"""
Inspeccionar fórmulas de porcentaje en el archivo manual
"""
import xlwings as xw

manual_file = r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"

print(f"\n🔎 INSPECCIONANDO FÓRMULAS DE PORCENTAJE EN ARCHIVO MANUAL")
print("=" * 80)

app = xw.App(visible=False, add_book=False)
app.display_alerts = False

try:
    wb = app.books.open(manual_file)
    ws_tg = wb.sheets["T+G"]
    
    print(f"\n📊 BUSCANDO FÓRMULAS DE PORCENTAJE EN T+G:")
    print("-" * 80)
    
    # Buscar en columnas específicas donde suelen estar los porcentajes (columnas E, F, G, H)
    # Vamos a revisar solo las primeras 30 filas
    print("\n🔎 Revisando columnas E-H (primeras 30 filas)...")
    
    count = 0
    for col_letter in ['E', 'F', 'G', 'H', 'I', 'J', 'K']:
        for row_num in range(1, 31):
            cell = ws_tg.range(f"{col_letter}{row_num}")
            if cell.formula and isinstance(cell.formula, str):
                if '/' in cell.formula and cell.formula.startswith('='):
                    print(f"\n📍 {cell.address}:")
                    print(f"   Fórmula: {cell.formula[:200]}")
                    print(f"   Valor: {cell.value}")
                    count += 1
                    
                    if count >= 10:
                        break
        if count >= 10:
            break
    
    print(f"\n\n📋 FÓRMULAS CON DIVISIÓN ENCONTRADAS: {count}")
    
    wb.close()
    print(f"\n✅ Inspección completa")
    
except Exception as e:
    print(f"\n❌ Error: {e}")
    import traceback
    traceback.print_exc()

app.quit()

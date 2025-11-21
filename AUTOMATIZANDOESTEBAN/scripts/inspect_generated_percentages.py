"""
Inspeccionar fórmulas de porcentaje en el archivo GENERADO
para entender qué hay que corregir
"""
import xlwings as xw

generated_file = r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\PRUEBA_REAL.xlsx"

print(f"\n🔎 INSPECCIONANDO FÓRMULAS EN ARCHIVO GENERADO (PRUEBA_REAL.xlsx)")
print("=" * 80)

app = xw.App(visible=False, add_book=False)
app.display_alerts = False

try:
    wb = app.books.open(generated_file)
    ws_tg = wb.sheets["T+G"]
    
    print(f"\n📊 FÓRMULAS CON DIVISIÓN EN T+G (primeras 15):")
    print("-" * 80)
    
    count = 0
    # Revisar las columnas donde están los porcentajes
    for col_letter in ['E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O']:
        for row_num in range(3, 35):  # Filas 3-34
            cell = ws_tg.range(f"{col_letter}{row_num}")
            try:
                if cell.formula and isinstance(cell.formula, str):
                    if '/' in cell.formula and cell.formula.startswith('='):
                        print(f"\n📍 {cell.address}:")
                        print(f"   Fórmula: {cell.formula[:250]}")
                        print(f"   Valor: {cell.value}")
                        count += 1
                        
                        if count >= 15:
                            break
            except:
                pass
                
        if count >= 15:
            break
    
    print(f"\n\n💡 ANÁLISIS:")
    print("-" * 80)
    print(f"Total de fórmulas con división encontradas: {count}")
    print(f"\n🎯 Las fórmulas de porcentaje dividen entre un número fijo (probablemente 100)")
    print(f"   Esto hace que cuando filtras con slicers, el denominador no cambia")
    print(f"   y por eso los porcentajes NO suman 100%")
    
    print(f"\n✅ SOLUCIÓN:")
    print(f"   Necesitamos convertir el DENOMINADOR para que también use SUBTOTAL")
    print(f"   Así contará solo las filas visibles después del filtro")
    
    wb.close()
    print(f"\n✅ Inspección completa")
    
except Exception as e:
    print(f"\n❌ Error: {e}")
    import traceback
    traceback.print_exc()

app.quit()

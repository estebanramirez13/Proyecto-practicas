"""
Inspecciona el archivo generado actual para entender qué fórmulas
necesitamos convertir a PivotTables.
"""
import xlwings as xw
import openpyxl
from pathlib import Path

def analyze_current_file():
    file_path = Path(__file__).parent.parent / "PRUEBA_REAL.xlsx"
    
    if not file_path.exists():
        print(f"❌ Archivo no encontrado")
        return
    
    print(f"📊 Analizando archivo actual: {file_path.name}\n")
    print("=" * 80)
    
    # Primero con openpyxl para ver fórmulas
    print("\n📋 ANÁLISIS CON OPENPYXL (Fórmulas en T+G):")
    print("-" * 80)
    
    wb_openpyxl = openpyxl.load_workbook(str(file_path), data_only=False)
    ws_tg = wb_openpyxl["T+G"] if "T+G" in wb_openpyxl.sheetnames else None
    
    if ws_tg:
        formulas_sample = []
        for row in ws_tg.iter_rows(min_row=1, max_row=50, min_col=1, max_col=30):
            for cell in row:
                if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                    formulas_sample.append({
                        'cell': cell.coordinate,
                        'formula': cell.value[:150]
                    })
                    if len(formulas_sample) >= 10:
                        break
            if len(formulas_sample) >= 10:
                break
        
        print(f"\nMuestra de fórmulas en T+G ({len(formulas_sample)} primeras):\n")
        for item in formulas_sample:
            print(f"  {item['cell']}: {item['formula']}")
    
    wb_openpyxl.close()
    
    # Ahora con xlwings para estructura
    print("\n" + "=" * 80)
    print("\n📊 ANÁLISIS CON XLWINGS (Estructura):")
    print("-" * 80)
    
    app = xw.App(visible=False, add_book=False)
    try:
        app.api.DisplayAlerts = False
        app.api.ScreenUpdating = False
    except:
        pass
    
    try:
        wb = app.books.open(str(file_path))
        
        # Digitación
        if "Digitación" in [s.name for s in wb.sheets]:
            ws_dig = wb.sheets["Digitación"]
            try:
                table = ws_dig.api.ListObjects("TB")
                cols = []
                for i in range(1, min(table.ListColumns.Count + 1, 11)):
                    try:
                        col = table.ListColumns(i)
                        cols.append(col.Name)
                    except:
                        pass
                print(f"\n✓ Tabla TB encontrada")
                print(f"  Columnas (primeras 10): {', '.join(cols)}")
            except Exception as e:
                print(f"\n❌ Error obteniendo tabla TB: {e}")
        
        # T+G
        if "T+G" in [s.name for s in wb.sheets]:
            ws_tg = wb.sheets["T+G"]
            
            # Rango usado
            try:
                used_range = ws_tg.used_range
                print(f"\n✓ Hoja T+G:")
                print(f"  Rango usado: {used_range.address}")
            except:
                pass
            
            # Gráficos
            try:
                chart_count = ws_tg.api.ChartObjects().Count
                print(f"  Gráficos: {chart_count}")
                
                if chart_count > 0:
                    # Primer gráfico
                    chart = ws_tg.api.ChartObjects(1).Chart
                    series = chart.SeriesCollection()(1)
                    formula = str(series.Formula)
                    print(f"  Fórmula primer gráfico: {formula[:100]}...")
            except:
                pass
        
        wb.close()
    
    except Exception as e:
        print(f"\n❌ Error: {e}")
        import traceback
        traceback.print_exc()
    
    finally:
        try:
            app.quit()
        except:
            pass
    
    print("\n" + "=" * 80)

if __name__ == "__main__":
    analyze_current_file()

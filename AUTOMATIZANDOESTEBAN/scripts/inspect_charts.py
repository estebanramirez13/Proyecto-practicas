"""
Inspecciona los gráficos en T+G para ver de dónde obtienen sus datos.
"""
import xlwings as xw
from pathlib import Path

def inspect_charts():
    file_path = Path(__file__).parent.parent / "PRUEBA_REAL.xlsx"
    
    if not file_path.exists():
        print(f"❌ Archivo no encontrado: {file_path}")
        return
    
    print(f"📊 Inspeccionando gráficos en: {file_path.name}\n")
    
    app = xw.App(visible=False, add_book=False)
    try:
        app.api.DisplayAlerts = False
        app.api.ScreenUpdating = False
    except:
        pass
    
    try:
        wb = app.books.open(str(file_path))
        
        # Revisar hoja T+G
        if "T+G" not in [s.name for s in wb.sheets]:
            print("❌ Hoja T+G no encontrada")
            return
        
        ws_tg = wb.sheets["T+G"]
        
        # Contar gráficos
        try:
            chart_count = ws_tg.api.ChartObjects().Count
            print(f"📈 Total de gráficos en T+G: {chart_count}\n")
            
            if chart_count > 0:
                print("=" * 60)
                for i in range(1, min(chart_count + 1, 6)):  # Primeros 5
                    try:
                        chart_obj = ws_tg.api.ChartObjects(i)
                        chart = chart_obj.Chart
                        
                        print(f"\n🔍 GRÁFICO {i}:")
                        print(f"   Nombre: {chart_obj.Name}")
                        print(f"   Tipo: {chart.ChartType}")
                        
                        # Intentar obtener fuente de datos
                        try:
                            series_collection = chart.SeriesCollection()
                            series_count = series_collection.Count
                            print(f"   Series: {series_count}")
                            
                            if series_count > 0:
                                # Primera serie
                                series = series_collection(1)
                                try:
                                    formula = series.Formula
                                    print(f"   Fórmula serie 1:")
                                    # Truncar si es muy larga
                                    if len(str(formula)) > 150:
                                        print(f"      {str(formula)[:150]}...")
                                    else:
                                        print(f"      {formula}")
                                except Exception as e:
                                    print(f"   Fórmula serie 1: No disponible ({e})")
                                
                                # Verificar si usa tabla TB
                                try:
                                    if 'TB[' in str(formula) or 'Digitación!' in str(formula):
                                        print(f"   ✓ USA REFERENCIA A TABLA/DIGITACIÓN")
                                    else:
                                        print(f"   ⚠️ No usa tabla TB directamente")
                                except:
                                    pass
                        
                        except Exception as e:
                            print(f"   Series: Error al obtener ({e})")
                    
                    except Exception as e:
                        print(f"\n❌ Error en gráfico {i}: {e}")
                
                print("\n" + "=" * 60)
        
        except Exception as e:
            print(f"❌ Error al contar gráficos: {e}")
        
        # Verificar si hay PivotTables
        try:
            pivot_count = ws_tg.api.PivotTables().Count
            print(f"\n📊 PivotTables en T+G: {pivot_count}")
            if pivot_count > 0:
                for i in range(1, pivot_count + 1):
                    pt = ws_tg.api.PivotTables(i)
                    print(f"   - {pt.Name}")
        except Exception as e:
            print(f"\n📊 PivotTables en T+G: 0 (o error: {e})")
        
        wb.close()
    
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()
    
    finally:
        try:
            app.quit()
        except:
            pass

if __name__ == "__main__":
    inspect_charts()

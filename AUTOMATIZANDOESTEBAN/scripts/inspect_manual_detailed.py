"""
Inspecciona EN DETALLE el archivo manual del usuario para entender
EXACTAMENTE cómo están configurados los slicers que SÍ funcionan.
"""
import xlwings as xw
from pathlib import Path

def inspect_manual_slicers():
    # Archivo de ejemplo manual del usuario
    file_path = r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"
    
    print(f"🔍 INSPECCIONANDO ARCHIVO MANUAL QUE SÍ FUNCIONA")
    print(f"📁 {file_path}\n")
    print("=" * 80)
    
    app = xw.App(visible=False, add_book=False)
    try:
        app.api.DisplayAlerts = False
        app.api.ScreenUpdating = False
    except:
        pass
    
    try:
        wb = app.books.open(file_path)
        
        # 1. INSPECCIONAR SLICERCACHES
        print("\n📊 SLICERCACHES EN EL WORKBOOK:")
        print("-" * 80)
        try:
            cache_count = wb.api.SlicerCaches.Count
            print(f"Total SlicerCaches: {cache_count}\n")
            
            for i in range(1, min(cache_count + 1, 10)):
                try:
                    cache = wb.api.SlicerCaches(i)
                    print(f"\n🔹 SlicerCache {i}:")
                    print(f"   Name: {cache.Name}")
                    
                    # Tipo de fuente
                    try:
                        source_type = cache.SourceType
                        print(f"   SourceType: {source_type}")
                        # 1 = xlDatabase (tabla/rango normal)
                        # 2 = xlExternal
                        # 3 = xlPivotTable
                    except:
                        pass
                    
                    # Fuente de datos
                    try:
                        source = cache.SourceName
                        print(f"   SourceName: {source}")
                    except Exception as e:
                        print(f"   SourceName: N/A ({e})")
                    
                    # WorkbookConnection?
                    try:
                        conn = cache.WorkbookConnection
                        if conn:
                            print(f"   WorkbookConnection: {conn.Name}")
                    except:
                        print(f"   WorkbookConnection: None")
                    
                    # Conexiones a PivotTables
                    try:
                        pt_count = cache.PivotTables.Count
                        print(f"   PivotTables conectadas: {pt_count}")
                        if pt_count > 0:
                            for j in range(1, min(pt_count + 1, 5)):
                                try:
                                    pt = cache.PivotTables(j)
                                    print(f"      - {pt.Name}")
                                except:
                                    pass
                    except Exception as e:
                        print(f"   PivotTables conectadas: 0 o error ({e})")
                    
                    # Slicers visuales
                    try:
                        slicer_count = cache.Slicers.Count
                        print(f"   Slicers visuales: {slicer_count}")
                        for j in range(1, min(slicer_count + 1, 3)):
                            try:
                                slc = cache.Slicers(j)
                                print(f"      - {slc.Name} (en hoja: {slc.Shape.Parent.Name})")
                            except:
                                pass
                    except:
                        pass
                
                except Exception as e:
                    print(f"\n❌ Error en SlicerCache {i}: {e}")
        
        except Exception as e:
            print(f"❌ Error obteniendo SlicerCaches: {e}")
        
        # 2. INSPECCIONAR HOJA T+G
        print("\n" + "=" * 80)
        print("\n📈 HOJA T+G:")
        print("-" * 80)
        
        # Buscar hoja que contenga "T+G" o "T&G"
        tg_sheet = None
        for sheet in wb.sheets:
            if "T+G" in sheet.name or "T&G" in sheet.name or sheet.name == "T+G":
                tg_sheet = sheet
                break
        
        if not tg_sheet:
            print("❌ Hoja T+G no encontrada")
        else:
            print(f"✓ Hoja encontrada: {tg_sheet.name}\n")
            
            # PivotTables en T+G
            try:
                pt_count = tg_sheet.api.PivotTables().Count
                print(f"PivotTables en T+G: {pt_count}")
                if pt_count > 0:
                    for i in range(1, min(pt_count + 1, 5)):
                        try:
                            pt = tg_sheet.api.PivotTables(i)
                            print(f"   {i}. {pt.Name}")
                            # Fuente de datos del PivotTable
                            try:
                                cache_pt = pt.PivotCache()
                                src = cache_pt.SourceData
                                print(f"      Fuente: {src}")
                            except:
                                pass
                        except:
                            pass
            except Exception as e:
                print(f"PivotTables en T+G: 0 o error ({e})")
            
            # Gráficos en T+G
            try:
                chart_count = tg_sheet.api.ChartObjects().Count
                print(f"\nGráficos en T+G: {chart_count}")
                
                if chart_count > 0:
                    # Inspeccionar primer gráfico
                    print("\n   Inspeccionando primer gráfico:")
                    chart_obj = tg_sheet.api.ChartObjects(1)
                    chart = chart_obj.Chart
                    
                    try:
                        series = chart.SeriesCollection()(1)
                        formula = series.Formula
                        print(f"   Fórmula serie 1: {formula[:200] if len(str(formula)) > 200 else formula}")
                        
                        # ¿El gráfico está basado en PivotTable?
                        try:
                            pivot_source = chart.PivotLayout
                            if pivot_source:
                                print(f"   ✓✓✓ GRÁFICO BASADO EN PIVOTTABLE")
                        except:
                            print(f"   ℹ️ Gráfico NO basado en PivotTable (basado en rangos)")
                    except:
                        pass
            except Exception as e:
                print(f"Gráficos: error ({e})")
            
            # Slicers en T+G
            try:
                slicer_count = tg_sheet.api.Slicers.Count
                print(f"\nSlicers en hoja T+G: {slicer_count}")
            except:
                pass
        
        # 3. INSPECCIONAR HOJA DIGITACIÓN
        print("\n" + "=" * 80)
        print("\n📋 HOJA DIGITACIÓN:")
        print("-" * 80)
        
        dig_sheet = None
        for sheet in wb.sheets:
            if "Digitación" in sheet.name or "Digitacion" in sheet.name:
                dig_sheet = sheet
                break
        
        if dig_sheet:
            print(f"✓ Hoja encontrada: {dig_sheet.name}\n")
            
            # Tablas en Digitación
            try:
                table_count = dig_sheet.api.ListObjects.Count
                print(f"Tablas en Digitación: {table_count}")
                if table_count > 0:
                    for i in range(1, min(table_count + 1, 3)):
                        try:
                            tbl = dig_sheet.api.ListObjects(i)
                            print(f"   {i}. {tbl.Name}")
                            print(f"      Rango: {tbl.Range.Address}")
                            # Columnas
                            col_count = tbl.ListColumns.Count
                            print(f"      Columnas: {col_count}")
                        except:
                            pass
            except Exception as e:
                print(f"Tablas: error ({e})")
        else:
            print("❌ Hoja Digitación no encontrada")
        
        wb.close()
        print("\n" + "=" * 80)
        print("✓ Inspección completada")
    
    except Exception as e:
        print(f"\n❌ ERROR GENERAL: {e}")
        import traceback
        traceback.print_exc()
    
    finally:
        try:
            app.quit()
        except:
            pass

if __name__ == "__main__":
    inspect_manual_slicers()

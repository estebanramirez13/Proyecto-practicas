import xlwings as xw

file_path = r'C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx'

print(f'Inspecting manual example: {file_path}')

try:
    app = xw.App(visible=False)
    wb = app.books.open(file_path)
    try:
        print(f'Sheets: {[s.name for s in wb.sheets]}')
        
        # Check SlicerCaches
        try:
            scount = wb.api.SlicerCaches.Count
            print(f'\nSlicerCaches.Count = {scount}')
            
            if scount > 0:
                for i in range(1, scount+1):
                    cache = wb.api.SlicerCaches(i)
                    print(f'\nCache {i}:')
                    try:
                        print(f'  SourceName: {cache.SourceName}')
                    except:
                        pass
                    try:
                        print(f'  SourceType: {cache.SourceType}')
                    except:
                        pass
                    try:
                        sl_count = cache.Slicers.Count
                        print(f'  Slicers: {sl_count}')
                        for j in range(1, sl_count+1):
                            sl = cache.Slicers(j)
                            print(f'    Slicer {j}: Name={sl.Name}, Sheet={sl.Parent.Name}')
                    except Exception as e:
                        print(f'  Error reading slicers: {e}')
                    
                    # Check what the slicer is connected to
                    try:
                        pivot_count = cache.PivotTables.Count
                        print(f'  Connected to {pivot_count} PivotTables')
                        if pivot_count > 0:
                            for k in range(1, pivot_count+1):
                                pt = cache.PivotTables(k)
                                print(f'    PivotTable {k}: {pt.Name}')
                    except Exception as e:
                        print(f'  No PivotTables connected or error: {e}')
                        
        except Exception as e:
            print(f'Error reading SlicerCaches: {e}')
        
        # Check if Digitación has a table
        if 'Digitación' in [s.name for s in wb.sheets]:
            ws_dig = wb.sheets['Digitación']
            try:
                tables = ws_dig.api.ListObjects
                print(f'\nDigitación tables: {tables.Count}')
                for i in range(1, tables.Count+1):
                    tbl = tables(i)
                    print(f'  Table {i}: Name={tbl.Name}, Range={tbl.Range.Address}')
            except Exception as e:
                print(f'Error reading tables: {e}')
        
        # Check T+G for PivotTables
        if 'T+G' in [s.name for s in wb.sheets]:
            ws_tg = wb.sheets['T+G']
            try:
                pivots = ws_tg.api.PivotTables()
                print(f'\nT+G PivotTables: {pivots.Count}')
                for i in range(1, pivots.Count+1):
                    pt = pivots(i)
                    print(f'  PivotTable {i}: Name={pt.Name}')
                    try:
                        print(f'    SourceData: {pt.SourceData}')
                    except:
                        pass
            except Exception as e:
                print(f'Error reading PivotTables: {e}')
                
    finally:
        wb.close()
        app.quit()
        
except Exception as e:
    print(f'Error opening file: {e}')
    import traceback
    traceback.print_exc()

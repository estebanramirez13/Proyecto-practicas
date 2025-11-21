import os
import openpyxl
import xlwings as xw

FILENAME = "TEST_FLUJO_COMPLETO.xlsx"

print(f"Inspecting: {FILENAME}")
if not os.path.exists(FILENAME):
    print("File not found")
    raise SystemExit(1)

# Count formula cells in T+G using openpyxl
wb = openpyxl.load_workbook(FILENAME, data_only=False)
if 'T+G' not in wb.sheetnames:
    print("T+G sheet not found in workbook")
else:
    ws = wb['T+G']
    formula_count = 0
    total_cells = 0
    for row in ws.iter_rows(values_only=False):
        for cell in row:
            if cell.value is not None:
                total_cells += 1
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    formula_count += 1
    print(f"T+G: total non-empty cells={total_cells}, formula cells={formula_count}")

# Use xlwings to enumerate slicer caches and slicers
try:
    app = xw.App(visible=False)
    wb_x = app.books.open(FILENAME)
    try:
        scount = 0
        try:
            scount = wb_x.api.SlicerCaches.Count
        except Exception:
            scount = 0
        print(f"SlicerCaches.Count = {scount}")
        if scount > 0:
            for i in range(1, scount+1):
                cache = wb_x.api.SlicerCaches(i)
                try:
                    print(f"Cache {i}: SourceName={cache.SourceName}")
                except Exception:
                    pass
                try:
                    sl_count = cache.Slicers.Count
                except Exception:
                    sl_count = 0
                print(f"  Slicers in cache: {sl_count}")
                for j in range(1, sl_count+1):
                    sl = cache.Slicers(j)
                    try:
                        print(f"    Slicer {j}: Name={sl.Name}, ParentSheet={sl.Parent.Name}")
                    except Exception:
                        pass
    finally:
        try:
            wb_x.close()
        except Exception:
            pass
        try:
            app.quit()
        except Exception:
            pass
except Exception as e:
    print(f"xlwings inspection failed: {e}")
    raise

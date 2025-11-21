import xlwings as xw
import pandas as pd
import logging
from pathlib import Path

def generar_excel_con_slicers(plantilla, df, hoja_tabla, hoja_destino, campos_slicer, salida, posicion_slicers=(40,40)):
    try:
        plantilla = str(Path(plantilla).resolve())
        salida = str(Path(salida).resolve())
        app = xw.App(visible=False)
        wb = app.books.open(plantilla)
        ws_tb = wb.sheets[hoja_tabla]
        ws_tg = wb.sheets[hoja_destino]

        # 1. Escribir DataFrame y crear tabla estructurada
        ws_tb.range('A1').options(index=False).value = df
        n_rows, n_cols = df.shape
        tabla_range = ws_tb.range(f'A1:{xw.utils.col_name(n_cols)}{n_rows+1}')
        try:
            tabla = ws_tb.api.ListObjects.Add(1, tabla_range.api)
            tabla.Name = "TB"
        except Exception as e:
            logging.warning(f"Tabla TB ya existe o error: {e}")

        # 2. Crear slicers conectados a la tabla TB
        left, top = posicion_slicers
        spacing = 180
        slicers = []
        for idx, campo in enumerate(campos_slicer):
            try:
                slicer_cache = wb.api.SlicerCaches.Add2(tabla, campo, f"{campo}_Slicer")
                slicer = slicer_cache.Slicers.Add(ws_tg.api, Name=f"Slicer_{campo}")
                slicer.Top = top + idx * spacing
                slicer.Left = left
                slicer.Width = 180
                slicer.Height = 120
                slicers.append(slicer)
            except Exception as e:
                logging.error(f"Error creando slicer para {campo}: {e}")

        # 3. Conectar slicers a todas las PivotTables de la hoja T+G
        for pt in ws_tg.api.PivotTables():
            for sc in wb.api.SlicerCaches:
                try:
                    sc.PivotTables.Add(pt)
                except Exception:
                    pass

        wb.save(salida)
        wb.close()
        app.quit()
        print(f"✅ Archivo generado con slicers en {salida}")
    except Exception as e:
        logging.error(f"xlwings falló: {e}")
        # Fallback openpyxl (sin slicers)
        import openpyxl
        wb = openpyxl.load_workbook(plantilla)
        ws = wb.active
        for r in df.itertuples(index=False):
            ws.append(r)
        wb.save(salida)
        print("⚠️ Slicers no disponibles en openpyxl. Cree manualmente en Excel.")

import pandas as pd
import xlwings as xw
from pathlib import Path
import shutil
import logging
import re

def sanitizar_columna_excel(nombre):
    """Sanitiza el nombre de columna para ser compatible con Excel."""
    nombre = re.sub(r'[^A-Za-z0-9_]', '_', nombre)
    return nombre

def generar_reporte_oficina_nueva_con_slicers(
    df: pd.DataFrame,
    plantilla_path: str,
    output_path: str,
    campos_slicer: list,
    preguntas_seleccionadas: list,
    campo_valor: str = None
) -> dict:
    logger = logging.getLogger(__name__)
    logger.setLevel(logging.DEBUG)
    handler = logging.FileHandler("slicer_debug.log")
    handler.setFormatter(logging.Formatter("%(asctime)s - %(levelname)s - %(message)s"))
    if not logger.hasHandlers():
        logger.addHandler(handler)

    try:
        logger.debug("Iniciando generación de informe con plantilla real completa.")
        # Sanitizar nombres de columnas
        df.columns = [sanitizar_columna_excel(col) for col in df.columns]
        campos_slicer_sanitized = [sanitizar_columna_excel(c) for c in campos_slicer]
        preguntas_sanitized = [sanitizar_columna_excel(p) for p in preguntas_seleccionadas]

        # Validar columnas y datos
        for campo in campos_slicer_sanitized:
            if campo not in df.columns:
                logger.error(f"La columna '{campo}' no existe en los datos.")
                return {"success": False, "error": f"La columna '{campo}' no existe en los datos."}
            if df[campo].isnull().all():
                logger.error(f"La columna '{campo}' no tiene datos válidos.")
                return {"success": False, "error": f"La columna '{campo}' no tiene datos válidos."}
        for pregunta in preguntas_sanitized:
            if pregunta not in df.columns:
                logger.error(f"La pregunta '{pregunta}' no existe en los datos.")
                return {"success": False, "error": f"La pregunta '{pregunta}' no existe en los datos."}

        # Validar campo de valores (sanitizar antes de comparar)
        campo_valor_sanitized = sanitizar_columna_excel(campo_valor) if campo_valor else None
        if campo_valor and campo_valor_sanitized not in df.columns:
            logger.error(f"El campo de valores '{campo_valor}' no existe en los datos.")
            return {"success": False, "error": f"El campo de valores '{campo_valor}' no existe en los datos."}
        if campo_valor and not pd.api.types.is_numeric_dtype(df[campo_valor_sanitized]):
            logger.error(f"El campo de valores '{campo_valor}' no es numérico.")
            return {"success": False, "error": f"El campo de valores '{campo_valor}' no es numérico."}
        if not campo_valor:
            for col in df.columns:
                if pd.api.types.is_numeric_dtype(df[col]):
                    campo_valor_sanitized = col
                    break

        # Copiar plantilla real completa
        shutil.copy2(plantilla_path, output_path)
        app = xw.App(visible=False)
        app.display_alerts = False
        try:
            wb = app.books.open(output_path)
            ws_tb = wb.sheets["TB"]
            ws_tg = wb.sheets["T+G"]

            # Actualizar solo la hoja T+G
            # Limpiar y eliminar objetos previos
            ws_tg.clear()
            try:
                for pt in ws_tg.api.PivotTables():
                    pt.TableRange2.Clear()
                    pt.Delete()
            except Exception as e:
                logger.warning(f"No se pudieron eliminar todas las tablas dinámicas previas: {e}")
            try:
                for sc in wb.api.SlicerCaches:
                    for slicer in sc.Slicers:
                        if slicer.Parent.Name == ws_tg.name:
                            slicer.Delete()
            except Exception as e:
                logger.warning(f"No se pudieron eliminar todos los slicers previos: {e}")

            # Actualizar datos en TB
            ws_tb.clear()
            ws_tb.range("A1").options(index=False, header=True).value = df
            last_row = len(df) + 1
            last_col = len(df.columns)
            table_range = f"A1:{_col_letter(last_col)}{last_row}"
            try:
                for tbl in ws_tb.api.ListObjects:
                    tbl.Delete()
            except Exception as e:
                logger.warning(f"No se pudo eliminar alguna tabla existente: {e}")
            ws_tb.api.ListObjects.Add(1, ws_tb.range(table_range).api, 1).Name = "TB"
            tabla_tb = ws_tb.api.ListObjects("TB")

            # Crear tablas dinámicas por pregunta en T+G
            posicion_tabla = 5
            for pregunta in preguntas_sanitized:
                try:
                    pivot_cache = wb.api.PivotCaches().Create(1, tabla_tb.Range)
                    pt = pivot_cache.CreatePivotTable(ws_tg.range(f"B{posicion_tabla}").api, f"Tabla_{pregunta}")
                    pt.PivotFields(pregunta).Orientation = 1
                    if campo_valor:
                        pt.AddDataField(pt.PivotFields(campo_valor), f"Total {campo_valor}", -4157)
                    posicion_tabla += 20
                except Exception as e:
                    logger.error(f"Error al crear tabla dinámica para pregunta '{pregunta}': {e}")

            # Crear slicers y conectarlos
            pos_left = ws_tg.used_range.width + 50
            pos_top = 10
            for i, campo in enumerate(campos_slicer_sanitized):
                try:
                    slicer_cache = wb.api.SlicerCaches.Add2(tabla_tb, campo)
                    slicer = slicer_cache.Slicers.Add(
                        ws_tg.api,
                        Name=f"Slicer_{campo}",
                        Caption=campo,
                        Top=pos_top + (i * 220),
                        Left=pos_left,
                        Width=180,
                        Height=200
                    )
                except Exception as e:
                    logger.error(f"Error al crear el slicer para '{campo}': {e}")
            wb.save()
            wb.close()
            logger.debug("Informe generado y guardado exitosamente.")
            return {
                "success": True,
                "path": output_path,
                "slicers_count": len(campos_slicer_sanitized)
            }
        finally:
            app.quit()
    except Exception as e:
        logger.error(f"Error general: {e}", exc_info=True)
        return {"success": False, "error": str(e)}

def _col_letter(n):
    """Convierte un índice de columna (1-indexado) a letra de Excel."""
    string = ""
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        string = chr(65 + remainder) + string
    return string

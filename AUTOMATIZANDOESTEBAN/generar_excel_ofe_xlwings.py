"""
Módulo para generar archivo Excel OFE completo usando xlwings
Genera TODO con xlwings para evitar problemas de COM y tablas corruptas
"""

import pandas as pd
import numpy as np
from datetime import datetime
import os
import textwrap
import json
import unicodedata
try:
    # Helper alternativo para crear hoja con slicers de forma robusta
    from crear_tg_con_slicers import crear_hoja_tg_con_slicers
except Exception:
    crear_hoja_tg_con_slicers = None


def _get_xlwings():
    """Importar xlwings de forma perezosa y devolver el módulo.
    Lanza RuntimeError si xlwings no está disponible o si la inicialización COM falla.
    """
    global xw  # module-level cache
    try:
        if 'xw' in globals() and globals().get('xw') is not None:
            return globals().get('xw')
        import xlwings as _xw  # type: ignore
        xw = _xw
        return xw
    except Exception as e:
        raise RuntimeError(f"xlwings no está disponible: {e}") from e


# Lazy proxy so existing references to `xw` work without importing xlwings at module import time.
class _LazyXLWings:
    def __init__(self):
        self._mod = None

    def _load(self):
        if self._mod is None:
            try:
                import xlwings as real  # type: ignore
                self._mod = real
            except Exception as e:
                raise RuntimeError(f"xlwings no está disponible: {e}") from e

    def __getattr__(self, item):
        self._load()
        return getattr(self._mod, item)


# module-level proxy
xw = _LazyXLWings()


def sanitizar_nombre_slicer(nombre, max_len=30):
    """Limpia y acorta nombres de columnas para usarlos como nombres de slicers"""
    # Reemplazar caracteres problemáticos
    nombre = str(nombre).replace('/', '_').replace('\\', '_').replace('?', '').replace('¿', '')
    nombre = nombre.replace('"', '').replace("'", '').replace('<', '').replace('>', '')
    nombre = nombre.replace('|', '').replace('*', '').replace(':', '-')
    
    # Truncar si es muy largo
    if len(nombre) > max_len:
        nombre = nombre[:max_len-3] + '...'
    
    return nombre.strip()


def _detectar_pregunta_general(df: pd.DataFrame) -> str:
    for col in df.columns:
        txt = str(col).lower()
        if 'satisfacción general' in txt or 'satisfaccion general' in txt or 'general' in txt:
            return col
    return ''


def _detectar_preguntas_likert(df: pd.DataFrame, general: str) -> list[str]:
    preguntas = []
    for col in df.columns:
        if col == general:
            continue
        s = str(col)
        if ('5 -' in s) or ('Supera' in s) or ('supera' in s):
            preguntas.append(col)
    return preguntas


def _normalizar_txt(s: str) -> str:
    if s is None:
        return ''
    s = str(s).strip().lower()
    s = ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')
    return s


def _cargar_preferencias_slicers(perfil: str | None) -> list[str]:
    """Carga preferencias de slicers desde 'slicers_config.json' si existe; si no, usa defaults por perfil."""
    perfil = (perfil or 'OFE').upper()
    rutas = [
        os.path.join(os.path.dirname(__file__), 'slicers_config.json'),
        os.path.join(os.getcwd(), 'slicers_config.json'),
    ]
    for ruta in rutas:
        try:
            if os.path.exists(ruta):
                with open(ruta, 'r', encoding='utf-8') as f:
                    cfg = json.load(f)
                if perfil in cfg and isinstance(cfg[perfil], list):
                    return cfg[perfil]
        except Exception:
            pass
    # Defaults por perfil (ajustables)
    if perfil == 'OFE':
        return ['Usted es:', 'DESC_PROGRAMA', 'Base']
    return []


def inferir_columnas_slicer(df: pd.DataFrame, perfil: str | None = None, max_slicers: int = 3) -> list[str]:
    """Elige columnas para slicers combinando preferencias por perfil y heurística.
    - Preferidas por perfil (si existen en df)
    - Heurística: columnas categóricas con cardinalidad baja y no-likert, no-observaciones
    """
    # 1) Partir de preferencias por perfil
    preferidas = _cargar_preferencias_slicers(perfil)
    existentes = set(df.columns)
    elegidas: list[str] = [c for c in preferidas if c in existentes]

    if len(elegidas) >= max_slicers:
        return elegidas[:max_slicers]

    # 2) Excluir columnas de texto libre u observaciones
    def es_obs(col: str) -> bool:
        t = _normalizar_txt(col)
        return ('observ' in t) or ('coment' in t) or ('suger' in t) or ('nota' in t)

    # 3) Excluir preguntas likert
    col_general = _detectar_pregunta_general(df)
    likerts = set(_detectar_preguntas_likert(df, col_general))

    # 4) Heurística de cardinalidad
    candidatos: list[str] = []
    for col in df.columns:
        if col in elegidas:
            continue
        if col in likerts or col == col_general:
            continue
        if es_obs(col):
            continue
        serie = df[col]
        # Tipos candidatos: objeto/categórico/enteros cortos/strings
        if not (pd.api.types.is_object_dtype(serie) or pd.api.types.is_categorical_dtype(serie) or pd.api.types.is_integer_dtype(serie)):
            continue
        nunique = serie.nunique(dropna=True)
        if nunique < 2:
            continue
        # límite dinámico por tamaño del dataset
        limite = max(5, min(30, int(len(df) / 5) if len(df) >= 50 else 10))
        if nunique <= limite:
            candidatos.append(col)

    # 5) Completar con candidatos hasta max_slicers
    for c in candidatos:
        if len(elegidas) >= max_slicers:
            break
        elegidas.append(c)

    return elegidas[:max_slicers]


def _extraer_columnas_prefijo(df: pd.DataFrame, prefijo: str) -> list[tuple[str, str]]:
    """Devuelve lista de tuplas (columna_original, etiqueta_valor) para columnas que
    empiezan con el prefijo indicado. La etiqueta es el sufijo después de ' - ' si existe.
    """
    out: list[tuple[str, str]] = []
    norm_pref = _normalizar_txt(prefijo)
    for col in df.columns:
        n = _normalizar_txt(col)
        if n.startswith(norm_pref):
            # etiqueta = sufijo luego de ' - '
            etiqueta = col
            if ' - ' in col:
                etiqueta = col.split(' - ', 1)[1].strip()
            out.append((col, etiqueta))
    return out


def construir_segmentacion_ofe(df: pd.DataFrame) -> pd.DataFrame:
    """Construye tabla de segmentación normalizada para OFE con 3 dimensiones:
    - 'Usted es:' (columna simple)
    - 'Servicio accedido' (a partir de columnas multi-selección por prefijo)
    - 'Forma de financiación' (a partir de columnas multi-selección por prefijo)
    Genera filas replicadas por combinación de selecciones.
    """
    pref_serv = "¿A cuál de los siguientes servicios accediste en este semestre? - "
    pref_fin = "Actualmente usted financia su matrícula de la siguiente manera: Puede escoger más de una opción - "

    cols_serv = _extraer_columnas_prefijo(df, pref_serv)
    cols_fin = _extraer_columnas_prefijo(df, pref_fin)

    col_usted_es = next((c for c in df.columns if _normalizar_txt(c) == _normalizar_txt('Usted es:')), None)

    registros = []
    for i, row in df.iterrows():
        val_usted = row.get(col_usted_es) if col_usted_es else None
        # seleccionar servicios marcados (no vacío / no NaN / distinto de 0)
        serv_sel = []
        for col, etiqueta in cols_serv:
            v = row.get(col)
            if pd.notna(v) and str(v).strip() not in ('', '0', 'No', 'no', 'False', 'false', '0.0'):
                serv_sel.append(etiqueta)
        fin_sel = []
        for col, etiqueta in cols_fin:
            v = row.get(col)
            if pd.notna(v) and str(v).strip() not in ('', '0', 'No', 'no', 'False', 'false', '0.0'):
                fin_sel.append(etiqueta)

        if not serv_sel:
            serv_sel = ['(Sin servicio)']
        if not fin_sel:
            fin_sel = ['(Sin financiación)']

        for s in serv_sel:
            for f in fin_sel:
                registros.append({
                    'ID': int(i) if isinstance(i, (int, np.integer)) else len(registros) + 1,
                    'Usted es:': val_usted,
                    'Servicio accedido': s,
                    'Forma de financiación': f,
                })

    seg_df = pd.DataFrame(registros, columns=['ID', 'Usted es:', 'Servicio accedido', 'Forma de financiación'])
    return seg_df


def generar_ofe_completo_xlwings(ruta_archivo, data, columnas_slicer=None, columnas_observaciones=None, ruta_plantilla=None, perfil: str | None = 'OFE'):
    """
    Genera archivo Excel OFE completo usando solo xlwings desde cero
    
    Args:
        ruta_archivo: Ruta completa del archivo a generar
        data: DataFrame con los datos
        columnas_slicer: Lista de nombres de columnas para crear slicers
        columnas_observaciones: Lista de columnas de comentarios para hojas adicionales
    
    Returns:
        bool: True si se creó exitosamente
    """
    try:
        print("\n🚀 Generando archivo Excel completo con xlwings (sin xlsxwriter)...")
        
        # Limpiar datos
        data = data.replace({np.nan: None, np.inf: None, -np.inf: None})
        
    # Crear aplicación Excel invisible
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        
        try:
            # Crear nuevo libro
            wb = app.books.add()
            
            # ======================
            # HOJA 1: DIGITACIÓN
            # ======================
            print("   📄 Creando hoja 'Digitación'...")
            ws_dig = wb.sheets[0]
            ws_dig.name = "Digitación"
            
            # Escribir DataFrame
            # Escribir sin índice para evitar columna adicional 'Columna1'
            ws_dig.range('A1').options(index=False).value = data
            
            # Formato de encabezado
            header_range = ws_dig.range(f'A1:{xw.utils.col_name(len(data.columns))}1')
            header_range.api.Font.Bold = True
            header_range.api.HorizontalAlignment = -4108  # xlCenter
            header_range.api.VerticalAlignment = -4108
            header_range.color = (217, 217, 217)
            
            # Auto-ajustar columnas (limitado a 50 de ancho)
            for i in range(1, len(data.columns) + 1):
                try:
                    ws_dig.range((1, i), (1, i)).column_width = min(
                        max(len(str(data.columns[i-1])) + 2, 10), 50
                    )
                except:
                    pass
            # Crear Tabla Excel en Digitación para usar referencias estructuradas
            try:
                used = ws_dig.api.UsedRange
                first_cell = used.Cells(1, 1)
                last_cell = used.Cells(used.Rows.Count, used.Columns.Count)
                rango = ws_dig.api.Range(first_cell, last_cell)
                try:
                    # Si ya existe, recrearla para garantizar consistencia
                    tabla_exist = ws_dig.api.ListObjects('TB')
                    addr = tabla_exist.Range.Address
                    tabla_exist.Delete()
                    rango = ws_dig.api.Range(addr)
                except Exception:
                    pass
                tabla_tb = ws_dig.api.ListObjects.Add(1, rango, None, 1)
                tabla_tb.Name = 'TB'
                tabla_tb.TableStyle = 'TableStyleMedium2'
            except Exception as e:
                print(f"   ⚠️ No se pudo crear la tabla 'TB' en Digitación: {e}")

            # Congelar fila de encabezado
            try:
                ws_dig.activate()
                ws_dig.range('A2').select()
                wb.app.api.ActiveWindow.FreezePanes = True
            except Exception:
                pass
            
            # ======================
            # HOJA 2: PivotData (oculta) y T+G visual
            # Autodetectar slicers si no se pasan
            if not columnas_slicer:
                columnas_slicer = inferir_columnas_slicer(data, perfil=perfil, max_slicers=3)


            # Crear hoja PivotData (oculta) solo para la tabla
            ws_pivot = wb.sheets.add(name='PivotData', after=ws_dig)
            ws_pivot.visible = False
            ws_pivot.range('A1').options(index=False).value = data
            n_rows, n_cols = data.shape
            tabla_range = ws_pivot.range(f'A1:{xw.utils.col_name(n_cols)}{n_rows+1}')
            tabla = ws_pivot.api.ListObjects.Add(1, tabla_range.api)
            tabla.Name = "TB_PIVOT"
            tabla.TableStyle = "TableStyleMedium2"

            # Crear hoja T+G visual (informe clásico y slicers)
            ws_tg = wb.sheets.add(name='T+G', after=ws_pivot)
            base_row = 6
            ws_tg.range((base_row, 2)).value = 'CÁLCULO NIVEL DE SATISFACCIÓN GENERAL'
            ws_tg.range((base_row, 2)).api.Font.Bold = True
            ws_tg.range((base_row+1, 2)).value = 'Nivel de Satisfacción General (Escala 0:100)'
            ws_tg.range((base_row+2, 2)).value = 'Nivel de Satisfacción General (Escala 0:5)'
            tabla_row = base_row + 5
            ws_tg.range((tabla_row, 2)).value = ['ATRIBUTO', 'NSP 0:100', 'NSP 0:5', 'CÓDIGO']

            # Crear PivotTable en T+G para interactividad directa
            pivot_dest = ws_tg.range('G2')
            pivot_cache = wb.api.PivotCaches().Create(
                SourceType=1,
                SourceData=tabla.Range
            )
            pivot_table = pivot_cache.CreatePivotTable(
                TableDestination=pivot_dest.api,
                TableName="PivotTable_TG"
            )

            # Detectar pregunta general y preguntas de atributos
            col_general = _detectar_pregunta_general(data)
            preguntas = _detectar_preguntas_likert(data, col_general)
            preguntas = preguntas[:20]
            valores_respuesta = [5, 4, 3, 2, 1, "No aplica"]

            # Agregar preguntas como filas
            for idx, preg in enumerate([col_general] + preguntas):
                try:
                    pf = pivot_table.PivotFields(preg)
                    pf.Orientation = 1  # xlRowField
                    pf.Position = idx + 1
                except Exception as e:
                    print(f"   ⚠️ No se pudo agregar campo fila '{preg}': {e}")

            # Agregar valores de respuesta como columnas
            try:
                pf_valor = pivot_table.PivotFields(col_general)
                pf_valor.Orientation = 2  # xlColumnField
            except Exception as e:
                print(f"   ⚠️ No se pudo agregar campo columna '{col_general}': {e}")

            # Agregar slicers como filtros
            for idx, col in enumerate(columnas_slicer):
                try:
                    pf = pivot_table.PivotFields(col)
                    pf.Orientation = 3  # xlPageField (Filtro)
                    pf.Position = idx + 1
                except Exception as e:
                    print(f"   ⚠️ No se pudo agregar campo filtro '{col}': {e}")

            # Agregar campo de valores (conteo)
            try:
                valor_field = pivot_table.PivotFields(col_general)
                pivot_table.AddDataField(valor_field, "Cantidad", -4112)
            except Exception as e:
                print(f"   ⚠️ No se pudo agregar campo de datos: {e}")

            # Crear slicers conectados a la PivotTable en T+G
            slicers_creados = 0
            left0 = 50
            top0 = 40
            ancho_slicer = 200
            alto_slicer = 150
            espaciado_v = 160
            for idx, col in enumerate(columnas_slicer):
                try:
                    nombre_col_slicer = sanitizar_nombre_slicer(col)
                    slicer_cache = wb.api.SlicerCaches.Add2(
                        pivot_table,
                        col,
                        nombre_col_slicer + "_Slicer"
                    )
                    slicer = slicer_cache.Slicers.Add(
                        ws_tg.api,
                        Name=f"Slicer_{idx+1}_" + nombre_col_slicer
                    )
                    slicer.Top = top0 + (idx * espaciado_v)
                    slicer.Left = left0
                    slicer.Width = ancho_slicer
                    slicer.Height = alto_slicer
                    slicers_creados += 1
                    print(f"   ✅ Slicer {slicers_creados}: {col}")
                except Exception as e:
                    print(f"   ⚠️ Error creando slicer '{col}': {e}")

            # Usar GETPIVOTDATA para cada valor, referenciando la PivotTable en T+G
            def formula_getpivotdata(valor, campo, respuesta):
                return f'=GETPIVOTDATA("Cantidad", T+G!$G$2, "{campo}", "{respuesta}")'

            # ISC General
            if col_general:
                r1 = ws_tg.range((base_row+1, 8))
                r1.value = formula_getpivotdata("Cantidad", col_general, 5)
                r2 = ws_tg.range((base_row+2, 8))
                r2.value = f'={xw.utils.col_name(8)}{base_row+1}/20'

            # Rellenar tabla por atributo y respuesta
            for i, preg in enumerate(preguntas, start=1):
                r = tabla_row + i
                ws_tg.range((r, 2)).value = str(preg)[:120]
                ws_tg.range((r, 3)).value = formula_getpivotdata("Cantidad", preg, 5)
                ws_tg.range((r, 4)).value = f'=C{r}/20'
                ws_tg.range((r, 5)).value = f'V{i}'
            ws_tg.range((tabla_row, 2), (tabla_row, 5)).api.Font.Bold = True
            ws_tg.range((tabla_row, 2), (tabla_row+len(preguntas), 5)).api.Borders.Weight = 2

            # Gráfica de barras NSP (primeras 10 preguntas)
            try:
                n_g = min(10, len(preguntas))
                if n_g > 0:
                    cat_rng = ws_tg.range((tabla_row+1, 2), (tabla_row+n_g, 2))
                    val_rng = ws_tg.range((tabla_row+1, 3), (tabla_row+n_g, 3))
                    co = ws_tg.api.ChartObjects().Add( ws_tg.range('L6').left, ws_tg.range('L6').top, 520, 280 )
                    ch = co.Chart
                    ch.ChartType = 51  # xlColumnClustered
                    ch.SeriesCollection().NewSeries()
                    ch.SeriesCollection(1).XValues = cat_rng.api
                    ch.SeriesCollection(1).Values = val_rng.api
                    ch.SeriesCollection(1).Name = 'NSP 0:100'
                    ch.HasTitle = True
                    ch.ChartTitle.Text = 'Satisfacción por atributo (0:100)'
            except Exception as e:
                print(f"      ⚠️ No se pudo crear la gráfica NSP: {e}")
            # Congelar encabezado de la tabla T+G
            try:
                ws_tg.activate()
                ws_tg.range('A29').select()
                wb.app.api.ActiveWindow.FreezePanes = True
            except Exception:
                pass

            # Crear hoja T+G visual (solo el informe clásico)
            ws_tg = wb.sheets.add(name='T+G', after=ws_pivot)
            # Formato tradicional
            base_row = 6
            ws_tg.range((base_row, 2)).value = 'CÁLCULO NIVEL DE SATISFACCIÓN GENERAL'
            ws_tg.range((base_row, 2)).api.Font.Bold = True
            ws_tg.range((base_row+1, 2)).value = 'Nivel de Satisfacción General (Escala 0:100)'
            ws_tg.range((base_row+2, 2)).value = 'Nivel de Satisfacción General (Escala 0:5)'
            tabla_row = base_row + 5
            ws_tg.range((tabla_row, 2)).value = ['ATRIBUTO', 'NSP 0:100', 'NSP 0:5', 'CÓDIGO']

            # Detectar pregunta general y preguntas de atributos
            col_general = _detectar_pregunta_general(data)
            preguntas = _detectar_preguntas_likert(data, col_general)
            preguntas = preguntas[:20]

            # Usar GETPIVOTDATA para cada valor, referenciando la PivotTable oculta
            def formula_getpivotdata(valor, campo, filtro=None):
                filtro_str = ''
                if filtro:
                    for k, v in filtro.items():
                        filtro_str += f',"{k}","{v}"'
                return f'=GETPIVOTDATA("{valor}", PivotData!$G$2, "{campo}", "{filtro if filtro else ""}"){filtro_str}'

            # ISC General
            if col_general:
                r1 = ws_tg.range((base_row+1, 8))
                r1.value = formula_getpivotdata("Cantidad", col_general, {"Total general": ""})
                r2 = ws_tg.range((base_row+2, 8))
                r2.value = f'={xw.utils.col_name(8)}{base_row+1}/20'

            # Rellenar tabla por atributo
            for i, preg in enumerate(preguntas, start=1):
                r = tabla_row + i
                ws_tg.range((r, 2)).value = str(preg)[:120]
                ws_tg.range((r, 3)).value = formula_getpivotdata("Cantidad", preg, {"Total general": ""})
                ws_tg.range((r, 4)).value = f'=C{r}/20'
                ws_tg.range((r, 5)).value = f'V{i}'
            ws_tg.range((tabla_row, 2), (tabla_row, 5)).api.Font.Bold = True
            ws_tg.range((tabla_row, 2), (tabla_row+len(preguntas), 5)).api.Borders.Weight = 2

            # Gráfica de barras NSP (primeras 10 preguntas)
            try:
                n_g = min(10, len(preguntas))
                if n_g > 0:
                    cat_rng = ws_tg.range((tabla_row+1, 2), (tabla_row+n_g, 2))
                    val_rng = ws_tg.range((tabla_row+1, 3), (tabla_row+n_g, 3))
                    co = ws_tg.api.ChartObjects().Add( ws_tg.range('L6').left, ws_tg.range('L6').top, 520, 280 )
                    ch = co.Chart
                    ch.ChartType = 51  # xlColumnClustered
                    ch.SeriesCollection().NewSeries()
                    ch.SeriesCollection(1).XValues = cat_rng.api
                    ch.SeriesCollection(1).Values = val_rng.api
                    ch.SeriesCollection(1).Name = 'NSP 0:100'
                    ch.HasTitle = True
                    ch.ChartTitle.Text = 'Satisfacción por atributo (0:100)'
            except Exception as e:
                print(f"      ⚠️ No se pudo crear la gráfica NSP: {e}")
            # Congelar encabezado de la tabla T+G
            try:
                ws_tg.activate()
                ws_tg.range('A29').select()
                wb.app.api.ActiveWindow.FreezePanes = True
            except Exception:
                pass
                ws_tg.range('A28').options(index=False).value = data
                tabla_end_row = 28 + len(data)
                tabla_range_tg = ws_tg.range(f'A28:{xw.utils.col_name(len(data.columns))}{tabla_end_row}')
                try:
                    tabla = ws_tg.api.ListObjects.Add(1, tabla_range_tg.api)
                    tabla.Name = "Tabla_TG"
                    tabla.TableStyle = "TableStyleMedium2"
                except Exception:
                    pass
                try:
                    ws_tg.activate()
                    ws_tg.range('A29').select()
                    wb.app.api.ActiveWindow.FreezePanes = True
                except Exception:
                    pass
            
            # ======================
            # HOJA 3: METODOLOGÍA (con imágenes y formato rico)
            # ======================
            print("   📄 Creando hoja 'Metodología'...")
            ws_met = wb.sheets.add(name='Metodología', after=ws_tg if 'ws_tg' in locals() else ws_dig)
            
            # Configurar anchos de columnas (A-L = 11 de ancho)
            for col_idx in range(1, 13):
                ws_met.range((1, col_idx), (1, col_idx)).column_width = 11
            
            # Título principal
            ws_met.range('A1:L2').merge()
            ws_met.range('A1').value = 'DESARROLLO DEL INDICE DE SERVICIO (INDICE DE SATISFACCIÓN)'
            ws_met.range('A1').api.Font.Bold = True
            ws_met.range('A1').api.HorizontalAlignment = -4108
            
            # Párrafos introductorios
            ws_met.range('A3:L3').merge()
            ws_met.range('A3').value = 'Cumplir con las expectativas del cliente (esto es, proporcionar los satisfactores) a menudo se considera como el mínimo requerido para conservar el negocio.'
            
            ws_met.range('A4:L4').merge()
            ws_met.range('A4').value = 'Básicamente esto significa que el proveedor tiene que saber lo que los clientes quieren, debe clasificar estas necesidades bajo la forma de un índice de satisfacción y luego aplicar reingeniería para construir procesos y actividades que generen una lealtad genuina.'
            ws_met.range('A4').api.WrapText = True
            ws_met.range((4, 1), (4, 1)).row_height = 30
            
            # Más texto metodológico (simplificado para evitar errores)
            ws_met.range('A5:L5').merge()
            ws_met.range('A5').value = 'A partir de los resultados cuantitativos se puede ilustrar en una gráfica bidimensional la relación entre el nivel de satisfacción reportado y la importancia de los procesos y atributos definidos dentro de la medición.'
            ws_met.range('A5').api.WrapText = True
            ws_met.range('A5').api.Font.Bold = True
            
            # Insertar imagen de matriz (si existe)
            ruta_matriz = 'Matriz_importancia_satisfacion.png'
            if os.path.exists(ruta_matriz):
                try:
                    ws_met.pictures.add(ruta_matriz, left=ws_met.range('A10').left, top=ws_met.range('A10').top, 
                                       width=350, height=280)
                    print("      ✅ Imagen de matriz insertada")
                except Exception as e:
                    print(f"      ⚠️ No se pudo insertar imagen: {e}")
            
            # Insertar imagen de fórmula (si existe)
            ruta_formula = 'formula.png'
            if os.path.exists(ruta_formula):
                try:
                    ws_met.pictures.add(ruta_formula, left=ws_met.range('I45').left, top=ws_met.range('I45').top,
                                       width=200, height=80)
                    print("      ✅ Imagen de fórmula insertada")
                except Exception as e:
                    print(f"      ⚠️ No se pudo insertar fórmula: {e}")
            
            # ======================
            # HOJAS DE COMENTARIOS
            # ======================
            if columnas_observaciones:
                print(f"   📝 Creando {len(columnas_observaciones)} hojas de comentarios...")
                for i, col_obs in enumerate(columnas_observaciones, start=1):
                    if col_obs not in data.columns:
                        continue
                    
                    nombre_hoja = f'Comentarios u observaciones {i}'
                    ws_com = wb.sheets.add(name=nombre_hoja)
                    
                    # Escribir datos de comentarios
                    datos_comentarios = data[[col_obs]].dropna()
                    if not datos_comentarios.empty:
                        ws_com.range('A1').value = datos_comentarios
                        ws_com.range('A1').column_width = 50
                        ws_com.range('A:A').api.WrapText = True
                        ws_com.range('A1').api.Font.Bold = True
                    # Ocultar hoja de comentarios por defecto para ajustarse a las 4 visibles
                    try:
                        ws_com.visible = False
                    except Exception:
                        pass

            # ======================
            # COPIAR HOJAS DESDE PLANTILLA ('Cuestionario' y 'T+G' de presentación)
            # ======================
            # Si no se pasa ruta explícita, usar la que el usuario indicó en sesiones previas
            if ruta_plantilla is None:
                posible = os.path.join(os.path.dirname(ruta_archivo), 'Informe de Calidad OFE 202530.xlsx')
                if os.path.exists(posible):
                    ruta_plantilla = posible
            if ruta_plantilla and os.path.exists(ruta_plantilla):
                try:
                    wb_tpl = app.books.open(ruta_plantilla, read_only=True)
                    hoja_cuest = None
                    hoja_tg_tpl = None
                    for sh in wb_tpl.sheets:
                        nm = sh.name.strip().lower()
                        if nm == 'cuestionario':
                            hoja_cuest = sh
                        if nm in ['t+g','t&g','tg']:
                            hoja_tg_tpl = sh
                    if hoja_cuest is not None:
                        # Copiar como la primera hoja
                        hoja_cuest.api.Copy(Before=wb.sheets[0].api)
                        # Renombrar si Excel dejó el nombre con (2)
                        try:
                            nuevo = wb.sheets[0]
                            nuevo.name = 'Cuestionario'
                        except Exception:
                            pass
                    # Copiar 'T+G' desde plantilla y renombrar nuestra hoja T+G a 'Segmentación'
                    if hoja_tg_tpl is not None:
                        try:
                            # Renombrar nuestra T+G (con slicers) para no colisionar
                            try:
                                ws_tg.name = 'Segmentación'
                            except Exception:
                                pass
                            # Insertar T+G de la plantilla detrás de Digitación
                            hoja_tg_tpl.api.Copy(After=wb.sheets[0].api)
                            # Buscar la hoja copiada (suele quedar seleccionada al final o llamada 'T+G (2)')
                            hoja_copiada = None
                            for sh2 in wb.sheets:
                                if sh2.name.strip().lower() in ['t+g','t&g','tg']:
                                    hoja_copiada = sh2
                                    break
                            if hoja_copiada:
                                try:
                                    hoja_copiada.name = 'T+G'
                                except Exception:
                                    pass
                        except Exception as e:
                            print(f"   ⚠️ No se pudo copiar 'T+G' desde plantilla: {e}")
                    wb_tpl.close()
                    print("   ✅ Hojas de plantilla copiadas (Cuestionario/T+G)")
                except Exception as e:
                    print(f"   ⚠️ No se pudieron copiar hojas desde plantilla: {e}")

            # Reordenar: Cuestionario, Digitación, T+G, Metodología, (resto oculto al final)
            try:
                # 1) Mover todas las hojas de comentarios al final y ocultarlas
                for sh in list(wb.sheets):
                    if sh.name.lower().startswith('comentarios u observaciones'):
                        try:
                            sh.visible = False
                        except Exception:
                            pass
                        try:
                            sh.api.Move(After=wb.sheets[len(wb.sheets)-1].api)
                        except Exception:
                            pass
                
                # 2) Reordenar en cadena con After para evitar cambios de índice
                nombres = [s.name for s in wb.sheets]
                sh_c = next((s for s in wb.sheets if s.name == 'Cuestionario'), None)
                sh_d = next((s for s in wb.sheets if s.name == 'Digitación'), None)
                sh_t = next((s for s in wb.sheets if s.name == 'T+G'), None)
                sh_m = next((s for s in wb.sheets if s.name == 'Metodología'), None)
                
                if sh_c:
                    sh_c.api.Move(Before=wb.sheets[0].api)
                if sh_d:
                    # Re-evaluar referencia de Cuestionario tras el movimiento
                    sh_c2 = next((s for s in wb.sheets if s.name == 'Cuestionario'), None)
                    if sh_c2:
                        sh_d.api.Move(After=sh_c2.api)
                    else:
                        sh_d.api.Move(Before=wb.sheets[0].api)
                if sh_t:
                    sh_d2 = next((s for s in wb.sheets if s.name == 'Digitación'), None)
                    if sh_d2:
                        sh_t.api.Move(After=sh_d2.api)
                if sh_m:
                    sh_t2 = next((s for s in wb.sheets if s.name == 'T+G'), None)
                    if sh_t2:
                        sh_m.api.Move(After=sh_t2.api)
                
            except Exception as e:
                print(f"   ⚠️ No se pudo reordenar/ocultar hojas: {e}")
            
            # ======================
            # GUARDAR ARCHIVO
            # ======================
            # Eliminar archivo si existe
            if os.path.exists(ruta_archivo):
                try:
                    os.remove(ruta_archivo)
                except:
                    pass
            
            print(f"\n   💾 Guardando archivo: {ruta_archivo}")
            wb.save(ruta_archivo)
            wb.close()
            
            print("✅ Archivo Excel generado exitosamente con xlwings")
            return True
        
        finally:
            app.quit()
    
    except Exception as e:
        print(f"\n❌ Error generando archivo con xlwings: {e}")
        import traceback
        traceback.print_exc()
        return False


def agregar_hoja_tg_a_existente(ruta_archivo, data, columnas_slicer=None):
    """
    Agrega SOLO la hoja T+G con slicers a un archivo Excel existente
    
    Args:
        ruta_archivo: Ruta completa al archivo Excel existente
        data: DataFrame con los datos
        columnas_slicer: Lista de columnas para slicers
    
    Returns:
        bool: True si tuvo éxito
    """
    try:
        print(f"\n🎛️ Agregando hoja T+G con slicers a archivo existente...")
        print(f"   📁 Archivo: {ruta_archivo}")
        
        # Verificar que el archivo existe
        if not os.path.exists(ruta_archivo):
            print(f"   ❌ Archivo no encontrado: {ruta_archivo}")
            return False
        
        # Limpiar datos
        data = data.replace({np.nan: None, np.inf: None, -np.inf: None})
        
        # Crear aplicación Excel invisible
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        
        try:
            # Abrir archivo existente con reintentos y reparación automática
            wb = None
            import time
            ultimo_error = None
            for intento in range(3):
                try:
                    wb = app.books.open(ruta_archivo, update_links=False, read_only=False, corrupt_load=1)
                    break
                except Exception as e:
                    ultimo_error = e
                    print(f"   ⚠️ No se pudo abrir el archivo (intento {intento+1}/3): {e}")
                    time.sleep(1.0)
            if wb is None:
                print(f"   ❌ No fue posible abrir el archivo para inyectar T+G: {ultimo_error}")
                return False
            
            # Eliminar hoja T+G si ya existe
            for sheet in wb.sheets:
                if sheet.name == 'T+G':
                    sheet.delete()
            
            # Crear hoja T+G después de 'Digitación' si existe, de lo contrario tras la primera hoja
            try:
                hoja_dig = next((s for s in wb.sheets if s.name == 'Digitación'), wb.sheets[0])
            except Exception:
                hoja_dig = wb.sheets[0]
            ws_tg = wb.sheets.add(name='T+G', after=hoja_dig)
            
            print(f"   📄 Creando hoja 'T+G'...")
            
            # Escribir datos EMPEZANDO EN FILA 28 (dejar espacio para slicers)
            ws_tg.range('A28').value = data
            
            # Formato de encabezado
            last_col = len(data.columns)
            header_range_tg = ws_tg.range(f'A28:{xw.utils.col_name(last_col)}28')
            header_range_tg.api.Font.Bold = True
            header_range_tg.api.HorizontalAlignment = -4108
            header_range_tg.api.VerticalAlignment = -4108
            header_range_tg.color = (79, 129, 189)
            header_range_tg.api.Font.Color = 0xFFFFFF
            
            # Crear tabla Excel (desde fila 28)
            tabla_end_row = 28 + len(data)
            tabla_range_tg = ws_tg.range(f'A28:{xw.utils.col_name(last_col)}{tabla_end_row}')
            
            try:
                tabla = ws_tg.api.ListObjects.Add(1, tabla_range_tg.api)
                tabla.Name = "Tabla_TG"
                tabla.TableStyle = "TableStyleMedium2"
                
                print(f"      ✅ Tabla 'Tabla_TG' creada")
                
                # Crear slicers si hay columnas especificadas
                if columnas_slicer and len(columnas_slicer) > 0:
                    slicers_creados = 0
                    posicion_top = 40
                    posicion_left = 50
                    ancho_slicer = 230
                    alto_slicer = 180
                    espaciado_horizontal = 250
                    
                    for idx, col_name in enumerate(columnas_slicer[:3]):
                        if col_name not in data.columns:
                            continue
                        
                        try:
                            print(f"      - Creando slicer: {col_name[:40]}...")
                            
                            # Crear slicer cache
                            slicer_cache = wb.api.SlicerCaches.Add2(
                                Source=tabla,
                                SourceField=col_name
                            )
                            
                            # Crear slicer
                            slicer = slicer_cache.Slicers.Add(
                                SlicerDestination=ws_tg.api,
                                Name=f"Slicer_{col_name[:20]}"
                            )
                            
                            # Posicionar slicer
                            slicer.Top = posicion_top
                            slicer.Left = posicion_left + (idx * espaciado_horizontal)
                            slicer.Width = ancho_slicer
                            slicer.Height = alto_slicer
                            
                            slicers_creados += 1
                            print(f"      ✅ Slicer creado: {col_name[:40]}")
                        
                        except Exception as e:
                            print(f"      ⚠️ Error con slicer '{col_name}': {e}")
                    
                    if slicers_creados > 0:
                        print(f"   ✅ {slicers_creados} slicers creados")
                
            except Exception as e:
                print(f"      ⚠️ Error creando tabla/slicers: {e}")
            
            # Guardar y cerrar
            wb.save()
            wb.close()
            
            print("✅ Hoja T+G agregada exitosamente")
            return True
        
        finally:
            app.quit()
    
    except Exception as e:
        print(f"\n❌ Error agregando hoja T+G: {e}")
        import traceback
        traceback.print_exc()
        return False


def agregar_slicers_a_tabla(ruta_archivo, hoja_origen_tabla='Digitación', nombre_tabla='TB', hoja_destino='T+G', columnas_slicer=None):
    """Abre un archivo existente y agrega slicers vinculados a una tabla (ListObject)
    - hoja_origen_tabla/nombre_tabla: dónde está la tabla a filtrar (p.ej. Digitación/TB)
    - hoja_destino: en qué hoja se colocan los slicers (p.ej. T+G)
    - columnas_slicer: lista de nombres de columnas a usar en los slicers (máx 3 recomendado)
    """
    try:
        if not os.path.exists(ruta_archivo):
            print(f"❌ No existe el archivo: {ruta_archivo}")
            return False

        if not columnas_slicer:
            print("⚠️ Sin columnas para slicers; no se agregan controles")
            return True

        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        try:
            # Reintentos al abrir el archivo (Excel a veces falla si se acaba de cerrar)
            import time
            ruta_abs = os.path.abspath(ruta_archivo)
            wb = None
            ultimo_error = None
            for intento in range(3):
                try:
                    wb = app.books.open(ruta_abs, update_links=False, read_only=False, corrupt_load=1)
                    break
                except Exception as e:
                    ultimo_error = e
                    time.sleep(0.7)
            if wb is None:
                print(f"❌ No se pudo abrir el archivo para inyectar slicers: {ultimo_error}")
                return False

            try:
                ws_src = next(s for s in wb.sheets if s.name == hoja_origen_tabla)
                ws_dst = next(s for s in wb.sheets if s.name == hoja_destino)
            except StopIteration:
                print(f"❌ No se encontraron hojas '{hoja_origen_tabla}' o '{hoja_destino}'")
                wb.close()
                return False

            # Obtener la tabla; si falla crearla de nuevo a partir del rango encabezado+datos
            try:
                tabla = ws_src.api.ListObjects(nombre_tabla)
            except Exception:
                tabla = None

            if tabla is None:
                print(f"⚠️ Tabla '{nombre_tabla}' no hallada; se intentará crear desde el rango de datos")
                # Detectar rango de datos a partir de fila 1, col 1 hasta última fila/col con datos
                used = ws_src.api.UsedRange
                first_cell = used.Cells(1, 1)
                last_cell = used.Cells(used.Rows.Count, used.Columns.Count)
                data_range = ws_src.api.Range(first_cell, last_cell)
                tabla = ws_src.api.ListObjects.Add(1, data_range, None, 1)
                tabla.Name = nombre_tabla

            # Re-crear la tabla para asegurar compatibilidad con slicers
            try:
                addr = tabla.Range.Address
                tabla.Delete()
                tabla = ws_src.api.ListObjects.Add(1, ws_src.api.Range(addr), None, 1)
                tabla.Name = nombre_tabla
                tabla.TableStyle = "TableStyleMedium2"
                print("   ↪️ Tabla recreada vía COM para habilitar slicers")
                # Forzar nombres de columnas a partir del encabezado en celdas
                try:
                    for i in range(1, tabla.ListColumns.Count + 1):
                        header_val = tabla.HeaderRowRange.Cells(1, i).Value
                        if header_val is not None and str(header_val).strip():
                            tabla.ListColumns(i).Name = str(header_val)
                except Exception:
                    pass
            except Exception as e:
                print(f"   ⚠️ No fue posible recrear la tabla: {e}")

            print(f"🎛️ Agregando slicers en '{hoja_destino}' para tabla '{nombre_tabla}' de '{hoja_origen_tabla}'...")
            slicers_creados = 0

            # Posiciones a la derecha para no interferir con el layout (col Y en adelante)
            left0 = ws_dst.range('Y2').left
            top0 = ws_dst.range('Y2').top
            ancho = 230
            alto = 180
            dx = 250

            # Depurar nombres de columnas de la tabla
            try:
                nombres_cols_dbg = [tabla.ListColumns(i).Name for i in range(1, tabla.ListColumns.Count + 1)]
                print(f"   ℹ️ Columnas en tabla '{nombre_tabla}': {nombres_cols_dbg[:10]}{' ...' if len(nombres_cols_dbg)>10 else ''}")
            except Exception:
                pass

            for idx, col_name in enumerate(columnas_slicer[:3]):
                try:
                    # Hallar índice de columna por nombre exacto
                    nombres_cols = [tabla.ListColumns(i).Name for i in range(1, tabla.ListColumns.Count + 1)]
                    try:
                        col_idx_1b = nombres_cols.index(col_name) + 1
                    except ValueError:
                        # Intento por coincidencia case-insensitive
                        lower_map = {n.lower(): i for i, n in enumerate(nombres_cols, start=1)}
                        col_idx_1b = lower_map.get(col_name.lower())
                    if not col_idx_1b:
                        print(f"   ⚠️ Columna no encontrada para slicer: {col_name}")
                        continue

                    # Crear el slicer cache usando índice (más confiable con tablas creadas por xlsxwriter)
                    cache = wb.api.SlicerCaches.Add2(Source=tabla, SourceField=col_idx_1b)
                    nombre_slicer = f"Slicer_{idx+1}_{sanitizar_nombre_slicer(col_name, 20)}"
                    slicer = cache.Slicers.Add(SlicerDestination=ws_dst.api, Name=nombre_slicer)
                    slicer.Top = top0
                    slicer.Left = left0 + idx * dx
                    slicer.Width = ancho
                    slicer.Height = alto
                    slicers_creados += 1
                    print(f"   ✅ Slicer creado: {col_name}")
                except Exception as e:
                    print(f"   ⚠️ Error creando slicer '{col_name}': {e}")

            if slicers_creados:
                print(f"✅ {slicers_creados} slicers agregados")
            else:
                print("⚠️ No se agregaron slicers")

            try:
                wb.save()
            except Exception as e:
                print(f"⚠️ Guardado falló tras inyectar slicers: {e}. Se intentará guardar como copia.")
                try:
                    ruta_copia = os.path.splitext(ruta_abs)[0] + "_slicers.xlsx"
                    wb.save(ruta_copia)
                    print(f"✅ Guardado como: {ruta_copia}")
                except Exception:
                    pass
            wb.close()
            return True
        finally:
            app.quit()
    except Exception as e:
        print(f"❌ Error agregando slicers: {e}")
        import traceback
        traceback.print_exc()
        return False


def generar_ofe_desde_plantilla_xlwings(ruta_archivo, data: pd.DataFrame, columnas_slicer=None, ruta_plantilla=None, perfil: str | None = 'OFE'):
    """Genera el informe OFE tomando como base la PLANTILLA completa para replicar T+G tal cual
    - Abre la plantilla, sobrescribe la hoja 'Digitación' con los datos, ajusta/crea la tabla 'TB'
    - Inserta slicers en la hoja 'T+G' conectados a la tabla 'TB' de 'Digitación'
    - Refresca pivots/cálculos y guarda como un nuevo archivo en ruta_archivo

    Notas y supuestos:
    - Se asume que los encabezados del DataFrame coinciden con los esperados por la plantilla (mismo cuestionario)
    - Si la plantilla ya contiene slicers, no se eliminan; se agregarán los nuevos a la derecha
    - Si no se proporciona ruta_plantilla, se intenta localizar 'Informe de Calidad OFE 202530.xlsx' junto a ruta_archivo
    """
    try:
        if ruta_plantilla is None:
            posible = os.path.join(os.path.dirname(os.path.abspath(ruta_archivo)), 'Informe de Calidad OFE 202530.xlsx')
            if os.path.exists(posible):
                ruta_plantilla = posible
        if not ruta_plantilla or not os.path.exists(ruta_plantilla):
            print(f"❌ Plantilla no encontrada: {ruta_plantilla}")
            return False

        # Limpieza de datos para evitar NaN/inf en COM
        data = data.replace({np.nan: None, np.inf: None, -np.inf: None})

        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        try:
            # Abrimos la plantilla en modo editable para luego guardar como NUEVO archivo
            wb = app.books.open(ruta_plantilla, update_links=False, read_only=False, corrupt_load=1)

            # Localizar hoja Digitación (tolerante con acentos/espacios)
            ws_dig = None
            for sh in wb.sheets:
                nm = sh.name.strip().lower()
                if nm in ['digitación', 'digitacion', 'digitación ', 'digitacion ']:
                    ws_dig = sh
                    break
            if ws_dig is None:
                print("❌ La plantilla no contiene hoja 'Digitación'")
                wb.close()
                return False

            # Volcar datos en A2 (dejando fila 1 para encabezados de sección)
            print("   ✍️ Escribiendo datos en 'Digitación' con formato del template...")
            # Limpiar contenido previo (sin borrar formatos globales)
            try:
                ws_dig.api.UsedRange.ClearContents()
            except Exception:
                pass
            
            # FILA 1: Encabezados de sección combinados (simulando estructura del template)
            # Agrupar columnas por familias (ejemplo simplificado - ajustar según tu estructura real)
            n_rows, n_cols = data.shape
            columnas = list(data.columns)
            
            # Detectar grupos de columnas basados en prefijos comunes
            grupos_seccion = []
            grupo_actual = None
            col_inicio = None
            
            for i, col in enumerate(columnas, start=1):
                # Lógica simple: detectar cambios de "familia" por prefijos
                if '¿' in str(col) or 'Actualmente' in str(col):
                    # Obtener prefijo antes del guión
                    partes = str(col).split(' - ')
                    if len(partes) > 1:
                        prefijo = partes[0].strip()
                    else:
                        prefijo = str(col)[:50]  # Primeros 50 chars
                    
                    if prefijo != grupo_actual:
                        # Guardar grupo anterior si existe
                        if grupo_actual and col_inicio:
                            grupos_seccion.append((col_inicio, i-1, grupo_actual))
                        # Iniciar nuevo grupo
                        grupo_actual = prefijo
                        col_inicio = i
                else:
                    # Columnas sin agrupación (Numero, Tipo, General, etc.)
                    if grupo_actual:
                        grupos_seccion.append((col_inicio, i-1, grupo_actual))
                        grupo_actual = None
                        col_inicio = None
            
            # Cerrar último grupo si existe
            if grupo_actual and col_inicio:
                grupos_seccion.append((col_inicio, n_cols, grupo_actual))
            
            # Escribir y combinar celdas para los grupos de sección en fila 1
            for col_start, col_end, titulo in grupos_seccion:
                if col_end > col_start:  # Solo si abarca más de 1 columna
                    col_letra_inicio = xw.utils.col_name(col_start)
                    col_letra_fin = xw.utils.col_name(col_end)
                    rango_merge = f"{col_letra_inicio}1:{col_letra_fin}1"
                    try:
                        ws_dig.range(rango_merge).merge()
                        ws_dig.range(f"{col_letra_inicio}1").value = titulo
                        ws_dig.range(f"{col_letra_inicio}1").api.HorizontalAlignment = -4108  # Center
                        ws_dig.range(f"{col_letra_inicio}1").api.Font.Bold = True
                    except Exception:
                        pass
            
            # Escribir encabezados de columna en FILA 2 (sin índice)
            ws_dig.range('A2').value = [list(data.columns)]
            
            # Formatear encabezados de columna (fila 2) con estilo del template
            for i in range(1, n_cols + 1):
                cell = ws_dig.range((2, i))
                try:
                    cell.api.Font.Bold = True
                    cell.api.Font.Size = 10
                    cell.api.Font.Color = 16777215  # Blanco
                    cell.api.Interior.Color = 3969910  # Verde oscuro (del template)
                    cell.api.HorizontalAlignment = -4108  # Center
                    cell.api.WrapText = False
                except Exception:
                    pass
            
            # Escribir datos desde FILA 3
            ws_dig.range('A3').options(index=False, header=False).value = data.values
            
            # Ajustar anchos de columna
            for i, col in enumerate(columnas, start=1):
                try:
                    ancho = min(max(len(str(col)) + 2, 10), 55)
                    ws_dig.range((1, i), (1, i)).column_width = ancho
                except Exception:
                    pass

            # Crear/Ajustar la tabla 'BDT' desde fila 2 (encabezados) hasta última fila de datos
            last_addr = f"{xw.utils.col_name(n_cols)}{n_rows+2}"  # +2 porque empezamos en fila 2
            full_range = ws_dig.api.Range(ws_dig.range('A2').api, ws_dig.range(last_addr).api)
            # Intentar usar tabla 'BDT' existente o crear nueva
            tabla = None
            tabla_nombre = 'BDT'  # Nombre del template
            try:
                # Buscar tabla BDT existente
                tabla = ws_dig.api.ListObjects(tabla_nombre)
                # Redimensionar a los nuevos datos
                tabla.Resize(full_range)
                print(f"   ✓ Tabla '{tabla_nombre}' redimensionada")
            except Exception:
                try:
                    # Crear nueva tabla BDT
                    tabla = ws_dig.api.ListObjects.Add(1, full_range, None, 1)
                    tabla.Name = tabla_nombre
                    print(f"   ✓ Tabla '{tabla_nombre}' creada")
                except Exception as e:
                    print(f"   ⚠️ No fue posible crear/ajustar la tabla '{tabla_nombre}': {e}")
            
            # Configurar estilo de tabla (mismo del template)
            if tabla:
                try:
                    tabla.TableStyle = 'TableStyleMedium2'
                    tabla.ShowTableStyleFirstColumn = False
                    tabla.ShowTableStyleLastColumn = False
                    tabla.ShowTableStyleRowStripes = True
                    # Forzar nombres de columnas desde la fila de encabezado
                    for i in range(1, tabla.ListColumns.Count + 1):
                        try:
                            header_val = tabla.HeaderRowRange.Cells(1, i).Value
                            if header_val is not None and str(header_val).strip():
                                tabla.ListColumns(i).Name = str(header_val)
                        except Exception:
                            pass
                except Exception as e:
                    print(f"   ⚠️ Error configurando estilo de tabla: {e}")

            # Encontrar hoja T+G (la plantilla la tiene con gráficos y layout deseado)
            ws_tg = None
            for sh in wb.sheets:
                if sh.name.strip().lower() in ['t+g', 't&g', 'tg']:
                    ws_tg = sh
                    break
            if ws_tg is None:
                # Si no existe, crear una hoja T+G vacía para ubicar slicers
                ws_tg = wb.sheets.add(name='T+G')

            # Insertar slicers vinculados a 'TB' y colocarlos a la derecha del layout
            if not columnas_slicer:
                columnas_slicer = inferir_columnas_slicer(data, perfil=perfil, max_slicers=3)
            if columnas_slicer:
                try:
                    # Intentar desproteger hoja/libro por si la plantilla tiene protección
                    try:
                        wb.api.Unprotect(Password="")
                    except Exception:
                        pass
                    try:
                        ws_tg.api.Unprotect(Password="")
                    except Exception:
                        pass
                    try:
                        ws_dig.api.Unprotect(Password="")
                    except Exception:
                        pass
                    print("   🎛️ Insertando slicers (segmentaciones) en 'T+G'...")
                    nombres_cols = []
                    try:
                        nombres_cols = [tabla.ListColumns(i).Name for i in range(1, tabla.ListColumns.Count + 1)] if tabla else list(map(str, data.columns))
                    except Exception:
                        nombres_cols = list(map(str, data.columns))

                    left0 = ws_tg.range('Y2').left
                    top0 = ws_tg.range('Y2').top
                    ancho = 230
                    alto = 180
                    dx = 250

                    # Attempt to create a temporary PivotTable to use as a stable
                    # source for slicers. Some Excel versions accept slicers created
                    # from a PivotTable more reliably than from a ListObject directly.
                    pivot_table_for_slicers = None
                    try:
                        import time
                        # Determine source range from the table object if available
                        try:
                            src_range = tabla.Range
                        except Exception:
                            src_range = None
                        if src_range is not None:
                            try:
                                pivot_caches = wb.api.PivotCaches()
                                # xlDatabase = 1
                                pivot_cache = pivot_caches.Create(1, src_range)
                                dest = ws_tg.api.Range('A3')
                                name_pt = f"PT_for_slicers_{int(time.time())}"
                                pivot_table_for_slicers = pivot_cache.CreatePivotTable(TableDestination=dest, TableName=name_pt)
                            except Exception as e_pt:
                                print(f"   ⚠️ No se pudo crear PivotTable auxiliar para slicers: {e_pt}")
                    except Exception:
                        pivot_table_for_slicers = None

                    for idx, col_name in enumerate(columnas_slicer[:3]):
                        col_idx_1b = None
                        try:
                            col_idx_1b = [c.lower() for c in nombres_cols].index(col_name.lower()) + 1
                        except ValueError:
                            pass
                        if not col_idx_1b:
                            print(f"      ⚠️ Columna para slicer no encontrada en TB: {col_name}")
                            continue
                        try:
                            # Best-effort sequence to create a SlicerCache compatible with different Excel versions
                            cache = None
                            try:
                                wb.activate()
                            except Exception:
                                pass
                            try:
                                ws_tg.activate()
                            except Exception:
                                pass
                            # 1) Try Add2 using integer index (most compatible)
                            try:
                                # Some Excel setups require the UI to be visible for certain COM operations
                                try:
                                    app.visible = True
                                except Exception:
                                    pass
                                import time as _time
                                _time.sleep(0.25)
                                cache = wb.api.SlicerCaches.Add2(Source=tabla, SourceField=col_idx_1b)
                            except Exception:
                                # 2) Try alternate calling convention
                                try:
                                    cache = wb.api.SlicerCaches.Add2(tabla, col_idx_1b)
                                except Exception:
                                    # 3) Try passing the Range object
                                    try:
                                        cache = wb.api.SlicerCaches.Add2(Source=tabla, SourceField=tabla.ListColumns(col_idx_1b).Range)
                                    except Exception:
                                        # 4) Fallback to older Add API
                                        try:
                                            cache = wb.api.SlicerCaches.Add(Source=tabla, SourceField=col_idx_1b)
                                        except Exception as e_add:
                                            print(f"      ⚠️ No se pudo crear SlicerCache para '{col_name}' con ninguna firma: {e_add}")
                                            cache = None

                            if cache is None and pivot_table_for_slicers is not None:
                                # Try creating slicer cache from the PivotTable as a fallback
                                try:
                                    cache = wb.api.SlicerCaches.Add2(pivot_table_for_slicers, col_name)
                                except Exception as e_pivot:
                                    try:
                                        cache = wb.api.SlicerCaches.Add2(pivot_table_for_slicers, col_idx_1b)
                                    except Exception:
                                        print(f"      ⚠️ Intento PivotTable para slicer también falló: {e_pivot}")

                            if cache is None:
                                print(f"      ⚠️ Saltando slicer para {col_name} (SlicerCache no creado)")
                                continue

                            nombre_slicer = f"Slicer_{idx+1}_{sanitizar_nombre_slicer(col_name, 22)}"
                            try:
                                slicer = cache.Slicers.Add(SlicerDestination=ws_tg.api, Name=nombre_slicer)
                                slicer.Top = top0
                                slicer.Left = left0 + idx * dx
                                slicer.Width = ancho
                                slicer.Height = alto
                                print(f"      ✅ Slicer creado: {col_name}")
                            except Exception as e:
                                print(f"      ⚠️ Error creando slicer '{col_name}' tras crear cache: {e}")
                            finally:
                                try:
                                    app.visible = False
                                except Exception:
                                    pass
                        except Exception as e:
                            print(f"      ⚠️ Error creando slicer '{col_name}': {e}")
                except Exception as e:
                    print(f"   ⚠️ No se pudieron insertar slicers: {e}")

            # Panel auxiliar de segmentación (OFE): tabla normalizada con 3 dimensiones y slicers
            try:
                # Eliminar si existía de ejecuciones previas
                for sh in list(wb.sheets):
                    if sh.name.strip().lower() in ['segmentación','segmentacion','segmentacion ofe','segmentación ofe']:
                        try:
                            sh.delete()
                        except Exception:
                            pass
                ws_seg = wb.sheets.add(name='Segmentación', after=ws_tg)

                seg_df = construir_segmentacion_ofe(pd.DataFrame(data)) if isinstance(data, pd.DataFrame) else construir_segmentacion_ofe(pd.DataFrame(data))
                # Escribir sin índice para alinear columnas esperadas
                ws_seg.range('A1').options(index=False).value = seg_df

                # Crear tabla para seg_df
                n_rows_seg, n_cols_seg = seg_df.shape
                end_addr_seg = f"{xw.utils.col_name(n_cols_seg)}{n_rows_seg+1}"
                rng_seg = ws_seg.api.Range(ws_seg.range('A1').api, ws_seg.range(end_addr_seg).api)
                try:
                    tabla_seg = ws_seg.api.ListObjects.Add(1, rng_seg, None, 1)
                    tabla_seg.Name = 'TB_SEG'
                    tabla_seg.TableStyle = 'TableStyleMedium2'
                    # Forzar nombres de columnas
                    try:
                        for i2 in range(1, tabla_seg.ListColumns.Count + 1):
                            header_val = tabla_seg.HeaderRowRange.Cells(1, i2).Value
                            if header_val is not None and str(header_val).strip():
                                tabla_seg.ListColumns(i2).Name = str(header_val)
                    except Exception:
                        pass
                    # Debug rápido: columnas presentes en la tabla de Segmentación
                    try:
                        cols_dbg = [tabla_seg.ListColumns(i).Name for i in range(1, tabla_seg.ListColumns.Count + 1)]
                        print(f"   ℹ️ Tabla 'TB_SEG' creada con columnas: {cols_dbg}")
                        print(f"   ℹ️ Tamaño Segmentación: {n_rows_seg} filas x {n_cols_seg} cols")
                    except Exception:
                        pass
                except Exception as e:
                    print(f"   ⚠️ No se pudo crear la tabla en 'Segmentación': {e}")

                # Slicers para las tres dimensiones de segmentación
                left0 = ws_seg.range('Y2').left
                top0 = ws_seg.range('Y2').top
                ancho = 230
                alto = 180
                dx = 250
                slicer_cols = ['Usted es:', 'Servicio accedido', 'Forma de financiación']
                # Helper: buscar índice de columna por nombre, con tolerancia a acentos y variaciones
                def _indice_col_tabla(tabla_api, nombre_objetivo: str) -> int | None:
                    try:
                        cols_local = [tabla_api.ListColumns(i).Name for i in range(1, tabla_api.ListColumns.Count + 1)]
                    except Exception:
                        return None
                    # 1) Intento directo case-insensitive
                    try:
                        return [c.lower() for c in cols_local].index(nombre_objetivo.lower()) + 1
                    except ValueError:
                        pass
                    # 2) Intento por texto normalizado (sin acentos/espacios extras)
                    objetivo_norm = _normalizar_txt(nombre_objetivo)
                    for i, c in enumerate(cols_local, start=1):
                        if _normalizar_txt(c) == objetivo_norm:
                            return i
                    # 3) Intento por inclusión parcial
                    for i, c in enumerate(cols_local, start=1):
                        cn = _normalizar_txt(c)
                        if objetivo_norm in cn or cn in objetivo_norm:
                            return i
                    return None

                # Asegurar libro y hoja activos (algunas instalaciones de Excel lo requieren para Add/Add2)
                try:
                    wb.activate()
                except Exception:
                    pass
                try:
                    ws_seg.activate()
                except Exception:
                    pass

                for idx, col_name in enumerate(slicer_cols):
                    try:
                        col_idx_1b = _indice_col_tabla(tabla_seg, col_name)
                        if not col_idx_1b:
                            print(f"      ⚠️ Columna slicer no encontrada en Segmentación: {col_name}")
                            continue

                        cache = None
                        try:
                            wb.activate()
                        except Exception:
                            pass
                        try:
                            ws_seg.activate()
                        except Exception:
                            pass

                        # Try several signatures for creating the SlicerCache
                        try:
                            try:
                                app.visible = True
                            except Exception:
                                pass
                            import time as _time
                            _time.sleep(0.25)
                            cache = wb.api.SlicerCaches.Add2(Source=tabla_seg, SourceField=col_idx_1b)
                        except Exception:
                            try:
                                cache = wb.api.SlicerCaches.Add2(tabla_seg, col_idx_1b)
                            except Exception:
                                try:
                                    cache = wb.api.SlicerCaches.Add2(Source=tabla_seg, SourceField=tabla_seg.ListColumns(col_idx_1b).Range)
                                except Exception:
                                    try:
                                        cache = wb.api.SlicerCaches.Add(Source=tabla_seg, SourceField=col_idx_1b)
                                    except Exception as e_add:
                                        print(f"   ⚠️ No se pudo crear SlicerCache (Segmentación) para '{col_name}': {e_add}")
                                        cache = None

                        if cache is None:
                            print(f"      ⚠️ Saltando slicer en Segmentación para {col_name} (SlicerCache no creado)")
                            try:
                                app.visible = False
                            except Exception:
                                pass
                            continue

                        try:
                            sname = f"Slicer_{idx+1}_{sanitizar_nombre_slicer(col_name, 22)}"
                            sl = cache.Slicers.Add(SlicerDestination=ws_seg.api, Name=sname)
                            sl.Top = top0
                            sl.Left = left0 + idx*dx
                            sl.Width = ancho
                            sl.Height = alto
                            print(f"      ✅ Slicer (Segmentación) creado: {col_name}")
                        except Exception as e:
                            print(f"      ⚠️ Error creando slicer en Segmentación '{col_name}' tras crear cache: {e}")
                        finally:
                            try:
                                app.visible = False
                            except Exception:
                                pass
                    except Exception as e:
                        print(f"      ⚠️ Error creando slicer en Segmentación '{col_name}': {e}")
            except Exception as e:
                print(f"   ⚠️ No se pudo crear hoja 'Segmentación': {e}")

            # Intentar refrescar pivots/cálculos del libro
            try:
                wb.api.RefreshAll()
            except Exception:
                pass
            try:
                app.api.CalculateFullRebuild()
            except Exception:
                pass

            # Guardar como NUEVO archivo
            # Borrar si existe para evitar prompt
            if os.path.exists(ruta_archivo):
                try:
                    os.remove(ruta_archivo)
                except Exception:
                    pass

            print(f"   💾 Guardando informe desde plantilla en: {ruta_archivo}")
            # Asegurar formato xlsx (51)
            try:
                wb.api.SaveAs(Filename=os.path.abspath(ruta_archivo), FileFormat=51)
            except Exception:
                wb.save(os.path.abspath(ruta_archivo))
            wb.close()

            # DESACTIVADO: Fallback de slicers causa corrupción - se agregarán manualmente
            # try:
            #     if crear_hoja_tg_con_slicers is not None:
            #         print("   🔁 Re-creando hoja 'Segmentación' con helper robusto de slicers...")
            #         seg_df_final = construir_segmentacion_ofe(pd.DataFrame(data))
            #         exito_seg = crear_hoja_tg_con_slicers(
            #             workbook_path=os.path.abspath(ruta_archivo),
            #             df_datos=seg_df_final,
            #             columnas_slicer=['Usted es:', 'Servicio accedido', 'Forma de financiación'],
            #             nombre_hoja='Segmentación'
            #         )
            #         print(f"   ↪️ Hoja 'Segmentación' re-creada: {exito_seg}")
            # except Exception as e:
            #     print(f"   ⚠️ No se pudo re-crear 'Segmentación' con helper: {e}")

            print("✅ Informe generado desde plantilla (T+G replicado)")
            print()
            print("💡 Para agregar filtros dinámicos manualmente en Excel:")
            print("   1. Abrir Excel y seleccionar hoja 'Segmentación'")
            print("   2. Clic en cualquier celda de la tabla")
            print("   3. Pestaña 'Diseño de tabla' > Insertar Segmentación de Datos")
            print("   4. Seleccionar: 'Usted es:', 'Servicio accedido', 'Forma de financiación'")
            print()
            return True
        finally:
            app.quit()
    except Exception as e:
        print(f"❌ Error generando desde plantilla: {e}")
        import traceback
        traceback.print_exc()
        return False

if __name__ == "__main__":
    # Entrypoint CLI mínimo para ejecutar generadores xlwings desde línea de comandos.
    # Esto permite que wrappers/scripts (por ejemplo scripts/generate_with_template.py) llamen
    # a este módulo pasando --input/--template/--output.
    import argparse
    parser = argparse.ArgumentParser(description='Generador OFE usando xlwings (plantilla o completo)')
    parser.add_argument('--input', '-i', required=False, help='Ruta CSV/Excel de entrada con datos (opcional para demo)')
    parser.add_argument('--template', '-t', required=False, help='Ruta a plantilla Excel (si se proporciona, se usará para generar desde plantilla)')
    parser.add_argument('--output', '-o', required=False, help='Ruta de salida del archivo Excel')
    parser.add_argument('--slicers', '-s', nargs='*', help='Lista opcional de columnas a usar como slicers')
    parser.add_argument('--demo', action='store_true', help='Ejecutar demo con datos de ejemplo en caso de no pasar --input')
    args = parser.parse_args()

    # Si no se proporcionó output, tomar un nombre por defecto
    salida = args.output or os.path.abspath('OFE_SALIDA_XLWINGS.xlsx')

    # Cargar datos: preferir CSV/Excel si se pasó --input, sino demo si se pidió
    df = None
    if args.input:
        try:
            if args.input.lower().endswith(('.xls', '.xlsx')):
                df = pd.read_excel(args.input)
            else:
                df = pd.read_csv(args.input)
        except Exception as e:
            print(f"❌ No se pudo leer el archivo de entrada '{args.input}': {e}")
            import sys
            sys.exit(2)
    elif args.demo:
        df = pd.DataFrame({
            'Servicio': ['A', 'B', 'C', 'A', 'B'] * 10,
            'Financiación': ['Pública', 'Privada', 'Mixta', 'Pública', 'Privada'] * 10,
            'Tipo de encuestado': ['Estudiante', 'Docente', 'Administrativo', 'Estudiante', 'Docente'] * 10,
            'Satisfacción general': [5, 4, 3, 5, 4] * 10,
            'Pregunta1': [5, 4, 5, 3, 4] * 10,
            'Pregunta2': [4, 5, 3, 4, 5] * 10,
        })
    else:
        print("❗ No se proporcionó --input ni --demo. Use --help para más info.")
        import sys
        sys.exit(1)

    # Ejecutar la ruta de plantilla si se indicó --template
    if args.template:
        ok = generar_ofe_desde_plantilla_xlwings(ruta_archivo=salida, data=df, columnas_slicer=args.slicers, ruta_plantilla=args.template)
        if ok:
            print(f"\n✅ Generación desde plantilla completada: {salida}")
            import sys
            sys.exit(0)
        else:
            print("\n❌ La generación desde plantilla falló")
            import sys
            sys.exit(3)
    else:
        # Si no hay plantilla, ejecutar el generador completo con xlwings
        ok = generar_ofe_completo_xlwings(ruta_archivo=salida, data=df, columnas_slicer=args.slicers)
        if ok:
            print(f"\n✅ Generación completa con xlwings completada: {salida}")
            import sys
            sys.exit(0)
        else:
            print("\n❌ La generación completa con xlwings falló")
            import sys
            sys.exit(4)

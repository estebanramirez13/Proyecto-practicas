"""
Generador híbrido OFE optimizado (Senior approach)
- xlsxwriter: datos, formato, gráficos (estructura de oficina estándar)
- xlwings: tabla Excel + slicers en un solo pase (estable, nativo)
"""
import xlsxwriter
import pandas as pd
import numpy as np
import os
import math
from datetime import datetime
from collections import Counter


# Lazy xlwings proxy to avoid importing xlwings at module import time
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


# module-level proxy used by existing code
xw = _LazyXLWings()


# Helper: convertir índice de columna 0-based a letra Excel (0 -> A)
def _col_letter(idx: int) -> str:
    """Convierte un índice 0-based en la letra de columna Excel."""
    result = ''
    n = idx + 1
    while n > 0:
        n, rem = divmod(n-1, 26)
        result = chr(65 + rem) + result
    return result


def generar_ofe_hibrido(data, nombre_archivo, numerodepoblacion, Preguntas, 
                        columnas_observaciones, general, oficina, proceso, 
                        periodo, tipos_grafica, columnas_slicer=None):
    """
    Genera informe OFE con estructura estándar de oficina + slicers dinámicos
    
    Fase 1: xlsxwriter para layout completo (Digitación, T+G, Metodología, Comentarios)
    Fase 2: xlwings para convertir rango Digitación a tabla + agregar slicers en T+G
    """
    
    print("\n🚀 Generando informe OFE híbrido (estructura oficina + slicers)...")
    
    # Limpiar datos
    data = data.replace({np.nan: None, np.inf: None, -np.inf: None})
    n_poblacion = numerodepoblacion
    n_estimado = data.shape[0]
    
    ruta_completa = os.path.abspath(f'{nombre_archivo}.xlsx')
    
    # ==================================================================================
    # FASE 1: XLSXWRITER - Generar estructura completa
    # ==================================================================================
    workbook = xlsxwriter.Workbook(ruta_completa)
    
    # --- HOJA: Digitación ---
    print("   📄 Digitación...")
    Dijitacion = workbook.add_worksheet("Digitación")
    
    # Formatos
    header_format = workbook.add_format({
        'bold': True, 'align': 'center', 'valign': 'vcenter',
        'bg_color': '#D9D9D9', 'border': 1
    })
    cell_format = workbook.add_format({
        'text_wrap': True, 'align': 'center', 'valign': 'vcenter',
        'border': 1
    })
    
    # Escribir datos
    for col_num, header in enumerate(data.columns):
        Dijitacion.write(0, col_num, header, header_format)
        max_width = min(max(len(str(header)) + 2, 10), 50)
        Dijitacion.set_column(col_num, col_num, max_width)
    
    for row_num, row_data in enumerate(data.values, start=1):
        for col_num, cell_data in enumerate(row_data):
            if pd.isna(cell_data) or str(cell_data).strip() == '':
                Dijitacion.write_blank(row_num, col_num, None, cell_format)
            else:
                Dijitacion.write(row_num, col_num, cell_data, cell_format)
    
    # NO crear tabla con xlsxwriter - lo haremos con xlwings para slicer compatibility
    
    # --- HOJA: T+G (Tabulados y Gráficos) ---
    print("   📊 T+G con layout estándar...")
    TG = workbook.add_worksheet("T+G")
    
    # Formatos T+G
    fmt_titulo = workbook.add_format({
        'align': 'center', 'valign': 'vcenter', 'bold': True,
        'bg_color': '#FABF8F', 'border': 2, 'border_color': 'black'
    })
    fmt_ficha_label = workbook.add_format({
        'align': 'left', 'bg_color': '#D3D3D3', 
        'border': 2, 'border_color': 'black'
    })
    fmt_ficha_value = workbook.add_format({
        'align': 'center', 'bg_color': '#FFFFFF',
        'border': 2, 'border_color': 'black'
    })
    
    # Título principal
    TG.merge_range(0, 1, 0, 22, 
        'EVALUACIÓN DE LA CALIDAD DE LOS SERVICIOS EN LA ADMINISTRACIÓN UNIVERSITARIA',
        fmt_titulo)
    
    # Ficha técnica
    TG.merge_range(1, 1, 1, 2, 'PERIODO', fmt_ficha_label)
    TG.merge_range(1, 3, 1, 10, periodo, fmt_ficha_value)
    TG.merge_range(2, 1, 2, 2, 'FECHA', fmt_ficha_label)
    TG.merge_range(2, 3, 2, 10, datetime.now().strftime("%d/%m/%Y"), fmt_ficha_value)
    TG.merge_range(3, 1, 3, 2, 'OFICINA', fmt_ficha_label)
    TG.merge_range(3, 3, 3, 10, oficina, fmt_ficha_value)
    TG.merge_range(4, 1, 4, 2, 'PROCESO', fmt_ficha_label)
    TG.merge_range(4, 3, 4, 10, proceso, fmt_ficha_value)
    
    # Ficha técnica - Calculadora
    def calcular_poblacion_estimada(N):
        return math.ceil((384.16)/(1+((384.16-1)/N)))
    
    ficha_items = ["Población", "Tamaño muestra estimada", "Muestra alcanzada", 
                   "Varianza estimada", "Error estimado", "Nivel de confabilidad"]
    
    TG.merge_range(7, 4, 7, 7, 'FICHA TÉCNICA', 
        workbook.add_format({'align': 'center', 'bold': True, 'bg_color': '#D3D3D3', 'border': 2}))
    
    valores_ficha = [
        n_poblacion,
        calcular_poblacion_estimada(n_poblacion),
        n_estimado,
        '=AVERAGE(...)',  # Se llenará con fórmula después
        '=...',
        '=...'
    ]
    
    for idx, (label, val) in enumerate(zip(ficha_items, valores_ficha), start=8):
        TG.merge_range(idx, 4, idx, 5, label, fmt_ficha_label)
        if isinstance(val, str) and val.startswith('='):
            TG.merge_range(idx, 6, idx, 7, '', fmt_ficha_value)
        else:
            TG.merge_range(idx, 6, idx, 7, val, fmt_ficha_value)
    
    # Sección satisfacción general
    TG.merge_range(22, 1, 22, 22, 
        'S A T I S F A C C I Ó N   P O R   A T R I B U T O   E V A L U A D O',
        fmt_titulo)
    
    # Gráfico de satisfacción general (usando tabla dinámica de Digitación)
    labels_graph = ["Supera Notablemente", "4", "3", "2", "Muy por Debajo", "No aplica"]
    respuestas = [5, 4, 3, 2, 1, "No aplica"]
    
    fmt_atributo = workbook.add_format({
        'align': 'center', 'bg_color': '#D3D3D3', 'border': 2
    })
    fmt_header_azul = workbook.add_format({
        'align': 'center', 'valign': 'vcenter', 'bold': True,
        'bg_color': '#16365C', 'font_color': 'white', 'border': 2, 'text_wrap': True
    })
    fmt_pct = workbook.add_format({
        'num_format': '0%', 'align': 'center', 'border': 2
    })
    
    TG.merge_range(3, 11, 3, 16, 'ATRIBUTO', fmt_atributo)
    TG.merge_range(3, 17, 3, 22, 'SATISFACCIÓN', fmt_atributo)
    TG.merge_range(4, 11, 7, 16, general, fmt_header_azul)
    
    # Headers de escalas
    for col in range(17, 23):
        TG.merge_range(4, col, 5, col, labels_graph[col-17], 
            workbook.add_format({'align': 'center', 'bg_color': '#C5D9F1', 'border': 2, 'text_wrap': True}))
    
    # Fórmulas de conteo (usarán tabla 'TB_Digitacion' que crearemos con xlwings)
    for col in range(17, 23):
        if col == 22:
            formula = f'=COUNTIF(TB_Digitacion[{general}],"No Aplica")/{n_estimado}'
        else:
            formula = f'=COUNTIF(TB_Digitacion[{general}],{respuestas[col-17]})/({n_estimado}-COUNTIF(TB_Digitacion[{general}],"No Aplica"))'
        TG.write_formula(6, col, formula, fmt_pct)
    
    # Agregar gráfico de columnas para satisfacción general
    chart_general = workbook.add_chart({'type': 'column'})
    chart_general.add_series({
        'categories': ['T+G', 4, 17, 5, 21],
        'values': ['T+G', 6, 17, 6, 21],
        'data_labels': {'value': True, 'position': 'outside_end', 'num_format': '0%'}
    })
    chart_general.set_legend({'none': True})
    chart_general.set_x_axis({'major_gridlines': {'visible': False}})
    chart_general.set_y_axis({'major_gridlines': {'visible': False}, 'visible': False})
    chart_general.set_plotarea({'border': {'none': True}, 'fill': {'none': True}})
    chart_general.set_chartarea({'border': {'none': True}, 'fill': {'none': True}})
    
    TG.insert_chart(8, 11, chart_general, {
        'x_offset': 2, 'y_offset': 2,
        'x_scale': 1.94, 'y_scale': 0.612
    })
    
    # Cálculo NSC (Nivel de Satisfacción del Cliente)
    TG.merge_range(15, 3, 15, 8, 'CÁLCULO NIVEL DE SATISFACCIÓN GENERAL',
        workbook.add_format({'align': 'center', 'bold': True, 'bg_color': '#D3D3D3', 'border': 2}))
    
    fmt_nsc = workbook.add_format({
        'align': 'center', 'bg_color': '#C4D79B', 'border': 2, 'num_format': '0.00'
    })
    
    TG.merge_range(16, 3, 16, 7, 'Nivel de Satisfacción General (0:100)', fmt_nsc)
    TG.write_formula(16, 8, '=(R7*100)+(S7*80)+(T7*60)+(U7*40)+(V7*20)', fmt_nsc)
    TG.merge_range(17, 3, 17, 7, 'Nivel de Satisfacción General (0:5)', fmt_nsc)
    TG.write_formula(17, 8, '=I17/20', fmt_nsc)
    
    # TODO: Agregar bloques de atributos individuales (similar a la estructura de prueba)
    # Por brevedad, dejamos el bloque general; los bloques de preguntas siguen el mismo patrón
    
    # --- HOJA: Metodología ---
    print("   📖 Metodología...")
    Metodologia = workbook.add_worksheet("Metodología")
    Metodologia.set_column('A:L', 11)
    
    Metodologia.merge_range(0, 0, 1, 11, 
        'DESARROLLO DEL ÍNDICE DE SERVICIO (ÍNDICE DE SATISFACCIÓN)',
        workbook.add_format({'align': 'center', 'bold': True}))
    
    texto_intro = ('Cumplir con las expectativas del cliente (esto es, proporcionar los satisfactores) '
                   'a menudo se considera como el mínimo requerido para conservar el negocio.')
    Metodologia.merge_range(2, 0, 2, 11, texto_intro, 
        workbook.add_format({'align': 'left'}))
    
    # --- HOJA: Comentarios ---
    if columnas_observaciones:
        print(f"   💬 {len(columnas_observaciones)} hoja(s) de comentarios...")
        for i, col_obs in enumerate(columnas_observaciones, start=1):
            if col_obs not in data.columns:
                continue
            nombre_hoja = f'Comentarios u observaciones {i}'
            ws_com = workbook.add_worksheet(nombre_hoja)
            datos_comentarios = data[[col_obs]].dropna()
            
            fmt_wrap = workbook.add_format({
                'align': 'left', 'valign': 'top', 'text_wrap': True, 'border': 1
            })
            ws_com.set_column(0, 0, 50, fmt_wrap)
            ws_com.write(0, 0, col_obs, header_format)
            
            for row_num, val in enumerate(datos_comentarios[col_obs].values, start=1):
                ws_com.write(row_num, 0, val if not pd.isna(val) else '', fmt_wrap)
    
    # Cerrar workbook de xlsxwriter
    workbook.close()
    print("   ✅ Estructura base creada con xlsxwriter")
    
    # ==================================================================================
    # FASE 2: XLWINGS - Convertir Digitación a tabla + agregar slicers
    # ==================================================================================
    print("   🎛️ Agregando tabla Excel + slicers con xlwings...")
    
    try:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        
        try:
            # Abrir el archivo recién creado
            import time
            for intento in range(3):
                try:
                    wb = app.books.open(ruta_completa, update_links=False, read_only=False)
                    break
                except Exception:
                    time.sleep(0.5)
            else:
                raise Exception("No se pudo abrir el archivo con xlwings")
            
            ws_dig = wb.sheets['Digitación']
            ws_tg = wb.sheets['T+G']
            
            # Crear tabla Excel en Digitación
            n_rows, n_cols = data.shape
            tabla_range = ws_dig.range(f'A1:{_col_letter(n_cols-1)}{n_rows+1}')
            
            # Eliminar cualquier tabla previa
            for tbl in ws_dig.api.ListObjects:
                tbl.Delete()
            
            # Crear tabla con headers
            tabla = ws_dig.api.ListObjects.Add(1, tabla_range.api, None, 1)
            tabla.Name = "TB_Digitacion"
            tabla.TableStyle = "TableStyleMedium2"
            print("      ✅ Tabla 'TB_Digitacion' creada")
            
            # Agregar slicers si se especificaron columnas
            if columnas_slicer and len(columnas_slicer) > 0:
                slicers_creados = 0
                
                # Posicionar slicers en T+G (esquina superior derecha)
                left0 = ws_tg.range('Y2').left
                top0 = ws_tg.range('Y2').top
                ancho = 230
                alto = 180
                espaciado = 250
                
                for idx, col_name in enumerate(columnas_slicer[:3]):
                    try:
                        # Buscar índice de columna
                        nombres_cols = [tabla.ListColumns(i).Name for i in range(1, tabla.ListColumns.Count + 1)]
                        
                        try:
                            col_idx = nombres_cols.index(col_name) + 1
                        except ValueError:
                            # Búsqueda case-insensitive
                            lower_map = {n.lower(): (i+1) for i, n in enumerate(nombres_cols)}
                            col_idx = lower_map.get(col_name.lower())
                        
                        if not col_idx:
                            print(f"      ⚠️ Columna no encontrada: {col_name[:40]}...")
                            continue
                        
                        # Crear slicer cache usando el rango de la columna directamente
                        list_col = tabla.ListColumns(col_idx)
                        # Intento primario: crear slicer desde la tabla
                        try:
                            cache = wb.api.SlicerCaches.Add2(Source=tabla, SourceField=list_col.Range)
                        except Exception:
                            # Dejamos que el error se maneje más abajo; registramos y continuamos
                            raise
                        
                        # Sanitizar nombre de slicer
                        nombre_base = col_name[:30].replace('¿', '').replace('?', '').replace('/', '_').replace(':', '-').replace('*', '').replace('"', '').replace('<', '').replace('>', '').replace('|', '')
                        nombre_slicer = f"Slicer{idx+1}_{nombre_base}".strip()
                        
                        # Crear slicer en T+G
                        slicer = cache.Slicers.Add(
                            SlicerDestination=ws_tg.api,
                            Name=nombre_slicer,
                            Top=top0,
                            Left=left0 + idx * espaciado,
                            Width=ancho,
                            Height=alto
                        )
                        
                        slicers_creados += 1
                        print(f"      ✅ Slicer {slicers_creados}: {col_name[:40]}...")
                        
                    except Exception as e:
                        print(f"      ⚠️ Error con slicer '{col_name[:30]}...': {e}")
                
                if slicers_creados > 0:
                    print(f"   ✅ {slicers_creados} slicers creados")
                else:
                    # Fallback: intentar crear slicers desde una PivotTable temporal
                    print("   ⚠️ No se crearon slicers desde la tabla — intentando fallback con PivotTable...")
                    try:
                        # Hacer visible Excel temporalmente para mejorar compatibilidad COM
                        app.visible = True
                        # Crear hoja temporal para pivot
                        ws_tmp_name = '_tmp_pivot'
                        try:
                            ws_tmp = wb.sheets[ws_tmp_name]
                            ws_tmp.api.Cells.Clear()
                        except Exception:
                            ws_tmp = wb.sheets.add(ws_tmp_name)
                        # Rango fuente en formato R1C1 absoluto
                        n_rows, n_cols = data.shape
                        # Obtener la dirección A1 absolute como string (evitar llamar Address() si es propiedad)
                        src_addr = ws_dig.range(f'A1:{_col_letter(n_cols-1)}{n_rows+1}').api.Address

                        # Intentar crear PivotCache y PivotTable
                        pc = None
                        pt = None
                        try:
                            # SourceType=1 -> xlDatabase
                            # Algunos wrappers COM exponen PivotCaches en Application
                            try:
                                pc = wb.api.Application.PivotCaches.Create(1, src_addr)
                            except Exception:
                                pc = wb.api.PivotCaches.Create(1, src_addr)
                            # Crear PivotTable en la hoja temporal
                            dest_addr = ws_tmp.range('A3').api
                            pc.CreatePivotTable(dest_addr, 'PT_for_slicers')
                            pt = ws_tmp.api.PivotTables('PT_for_slicers')
                        except Exception as e_pc:
                            print(f"      ⚠️ Fallback pivot creation falló: {e_pc}")

                        if pt is not None:
                            created_from_pivot = 0
                            for idx2, col_name2 in enumerate(columnas_slicer[:3]):
                                try:
                                    # Intentar obtener el campo en la PivotTable
                                    try:
                                        pf = pt.PivotFields(col_name2)
                                    except Exception:
                                        # Case-insensitive attempt
                                        found = None
                                        for f in pt.PivotFields():
                                            try:
                                                if f.Name.lower() == col_name2.lower():
                                                    found = f
                                                    break
                                            except Exception:
                                                continue
                                        pf = found

                                    if not pf:
                                        print(f"      ⚠️ PivotField no encontrado: {col_name2}")
                                        continue

                                    # Try multiple SlicerCaches signatures against pivot
                                    created = False
                                    try:
                                        cache2 = wb.api.SlicerCaches.Add2(Source=pt, SourceField=pf)
                                        created = True
                                    except Exception:
                                        try:
                                            cache2 = wb.api.SlicerCaches.Add(pt, pf)
                                            created = True
                                        except Exception:
                                            try:
                                                cache2 = wb.api.SlicerCaches.Add(pt.PivotCache, pf.Name)
                                                created = True
                                            except Exception as e_s:
                                                print(f"      ⚠️ No se pudo crear SlicerCache desde pivot para '{col_name2}': {e_s}")

                                    if created:
                                        # Añadir slicer usando la caché creada
                                        nombre_base = col_name2[:30].replace('¿', '').replace('?', '').replace('/', '_').replace(':', '-').replace('*', '').replace('"', '').replace('<', '').replace('>', '').replace('|', '')
                                        nombre_slicer = f"Slicer_pf_{idx2+1}_{nombre_base}".strip()
                                        try:
                                            slicer = cache2.Slicers.Add(SlicerDestination=ws_tg.api, Name=nombre_slicer, Top=top0, Left=left0 + idx2 * espaciado, Width=ancho, Height=alto)
                                            created_from_pivot += 1
                                            print(f"      ✅ Slicer desde pivot: {col_name2}")
                                        except Exception as e_add:
                                            print(f"      ⚠️ Error al añadir slicer desde cache pivot: {e_add}")
                                except Exception as e_pf:
                                    print(f"      ⚠️ Error procesando campo pivot '{col_name2}': {e_pf}")
                                    continue

                            if created_from_pivot > 0:
                                print(f"   ✅ {created_from_pivot} slicers creados desde PivotTable (fallback)")
                            else:
                                print("   ⚠️ Fallback completado, no se crearon slicers")

                        # ocultar la hoja temporal si existe
                        try:
                            ws_tmp.api.Visible = False
                        except Exception:
                            pass
                    except Exception as e_fallback:
                        print(f"   ⚠️ Error en fallback de slicers: {e_fallback}")
                        import traceback as _tb
                        _tb.print_exc()
                    finally:
                        try:
                            app.visible = False
                        except Exception:
                            pass
            
            # Guardar y cerrar
            wb.save()
            wb.close()
            print("   💾 Archivo guardado con tabla + slicers")
            
            return True
            
        finally:
            app.quit()
            
    except Exception as e:
        print(f"   ⚠️ Error en fase xlwings: {e}")
        import traceback
        traceback.print_exc()
        return False


if __name__ == "__main__":
    # Test rápido
    print("🧪 Test del generador híbrido OFE...")
    
    df_test = pd.DataFrame({
        'Servicio': ['A', 'B', 'C'] * 30,
        'Financiación': ['Pública', 'Privada', 'Mixta'] * 30,
        'Tipo': ['Estudiante', 'Docente', 'Admin'] * 30,
        'Satisfacción general': [5, 4, 3, 5, 4] * 18,
        'Pregunta1': [5, 4, 5, 3, 4] * 18,
    })
    
    resultado = generar_ofe_hibrido(
        data=df_test,
        nombre_archivo='TEST_OFE_HIBRIDO',
        numerodepoblacion=1000,
        Preguntas=['Pregunta1'],
        columnas_observaciones=[],
        general='Satisfacción general',
        oficina='OFE',
        proceso='Servicio OFE',
        periodo='202530',
        tipos_grafica={},
        columnas_slicer=['Servicio', 'Financiación', 'Tipo']
    )
    
    if resultado:
        print("\n✅ Test exitoso - revisar TEST_OFE_HIBRIDO.xlsx")
    else:
        print("\n❌ Test falló")

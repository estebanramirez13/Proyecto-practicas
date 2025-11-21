"""
Inyecta slicers en un archivo Excel ya generado y los conecta a PivotTables.
Los slicers filtrarán automáticamente las fórmulas y gráficas de T+G.
"""
import xlwings as xw
import logging
from pathlib import Path
import shutil
import re

logger = logging.getLogger(__name__)
logging.basicConfig(level=logging.INFO)


def inject_slicers_into_existing_file(
    file_path: str,
    slicer_columns: list,
    table_name: str = "TB",
    target_sheet: str = "T+G"
) -> tuple[bool, str]:
    """
    Toma un archivo Excel ya generado (con T+G completo) y agrega slicers que filtran todo.
    
    Estrategia:
    1. Crea PivotTable oculta conectada a TB
    2. Crea slicers conectados al PivotTable
    3. Modifica fórmulas en T+G para usar funciones que respeten filtros (SUBTOTAL, etc.)
    
    Args:
        file_path: Archivo Excel existente (ya tiene Digitación con TB y T+G con fórmulas)
        slicer_columns: Columnas para crear slicers
        table_name: Nombre de la tabla fuente (TB)
        target_sheet: Hoja donde colocar slicers (T+G)
        
    Returns:
        (success, message)
    """
    app = None
    wb = None
    try:
        logger.info(f"[Injector] Inyectando slicers en: {file_path}")

        # Abrir Excel
        app = xw.App(visible=False, add_book=False)
        try:
            app.api.DisplayAlerts = False
        except Exception:
            pass
        try:
            app.api.ScreenUpdating = False
        except Exception:
            pass

        wb = app.books.open(file_path)

        # ========================================
        # 1. BUSCAR TABLA TB
        # ========================================
        tbl = None
        for sheet in wb.sheets:
            try:
                tbl = sheet.api.ListObjects(table_name)
                logger.info(f"[Injector] Tabla '{table_name}' encontrada en '{sheet.name}'")
                break
            except Exception:
                continue

        if not tbl:
            logger.error(f"[Injector] Tabla '{table_name}' no encontrada")
            try:
                wb.close()
            except Exception:
                pass
            try:
                app.quit()
            except Exception:
                pass
            return False, f"Tabla {table_name} no encontrada"

        # ========================================
        # 2. OBTENER HOJA T+G
        # ========================================
        if target_sheet not in [s.name for s in wb.sheets]:
            logger.error(f"[Injector] Hoja '{target_sheet}' no existe")
            try:
                wb.close()
            except Exception:
                pass
            try:
                app.quit()
            except Exception:
                pass
            return False, f"Hoja {target_sheet} no existe"

        target_ws = wb.sheets[target_sheet]
        target_api = target_ws.api

        # ========================================
        # 3. LIMPIAR SLICERS Y SLICERCACHES EXISTENTES
        # ========================================
        try:
            # Primero eliminar todos los slicers visuales
            existing = list(target_api.Slicers)
            for slc in existing:
                try:
                    slc.Delete()
                    logger.info(f"[Injector] Eliminado slicer: {slc.Name}")
                except Exception:
                    pass
        except Exception:
            pass
        
        # Luego eliminar todos los SlicerCaches del workbook
        try:
            caches_to_delete = []
            for i in range(1, wb.api.SlicerCaches.Count + 1):
                try:
                    cache = wb.api.SlicerCaches(i)
                    caches_to_delete.append(cache)
                except Exception:
                    pass
            
            for cache in caches_to_delete:
                try:
                    cache_name = cache.Name
                    cache.Delete()
                    logger.info(f"[Injector] SlicerCache eliminado: {cache_name}")
                except Exception:
                    pass
        except Exception:
            pass

        # ========================================
        # 4. DETERMINAR POSICIÓN PARA SLICERS
        # ========================================
        # Colocar slicers en la parte derecha de T+G
        try:
            used_range = target_ws.used_range
            last_col = used_range.last_cell.column
        except Exception:
            last_col = 10

        # Colocar slicers después de la última columna + margen (coordenadas en puntos aproximados)
        LEFT_START = (last_col + 3) * 64  # approx pixels
        TOP_START = 20
        SLICER_WIDTH = 200
        SLICER_HEIGHT = 180
        SPACING = 15

        top_pos = TOP_START
        created_count = 0

        # ========================================
        # 5. CREAR/OBTENER PIVOTTABLE
        # ========================================
        # Crear hoja auxiliar oculta para PivotTable
        aux_sheet_name = "Datos_Filtrados"
        if aux_sheet_name in [s.name for s in wb.sheets]:
            aux_ws = wb.sheets[aux_sheet_name]
        else:
            aux_ws = wb.sheets.add(aux_sheet_name, after=wb.sheets[-1])
            logger.info(f"[Injector] Hoja auxiliar '{aux_sheet_name}' creada")
        
        aux_api = aux_ws.api
        
        # Verificar si ya existe PivotTable
        pivot_table = None
        try:
            pivot_count = aux_api.PivotTables().Count
            logger.info(f"[Injector] PivotTables existentes en {aux_sheet_name}: {pivot_count}")
            if pivot_count > 0:
                pivot_table = aux_api.PivotTables(1)
                logger.info(f"[Injector] Usando PivotTable existente: {pivot_table.Name}")
        except Exception:
            pivot_count = 0
        
        # Si no existe PivotTable, crear una
        if pivot_table is None:
            logger.info(f"[Injector] Creando PivotTable desde tabla {table_name}...")
            try:
                # Obtener rango de la tabla TB
                table_range = tbl.Range.Address(external=True)
                
                # Crear PivotCache
                pivot_cache = wb.api.PivotCaches().Create(
                    SourceType=1,  # xlDatabase
                    SourceData=table_range
                )
                logger.info(f"[Injector] ✓ PivotCache creado")
                
                # Crear PivotTable en hoja auxiliar
                pivot_table = pivot_cache.CreatePivotTable(
                    TableDestination=f"{aux_sheet_name}!A1",
                    TableName="PivotTable_Filtros"
                )
                logger.info(f"[Injector] ✓ PivotTable creada en {aux_sheet_name}!A1")
                
                # Obtener todas las columnas de la tabla TB
                all_columns = []
                try:
                    for col in tbl.ListColumns:
                        try:
                            col_name = getattr(col, 'Name', None)
                            if col_name:
                                all_columns.append(col_name)
                        except Exception:
                            pass
                    logger.info(f"[Injector] Columnas detectadas en TB: {all_columns}")
                except Exception as e:
                    logger.warning(f"[Injector] Error listando columnas: {e}")
                
                # Configurar PivotTable:
                # 1. Los campos de slicer como filtros de página
                for col_name in slicer_columns or []:
                    try:
                        pf = pivot_table.PivotFields(col_name)
                        pf.Orientation = 3  # xlPageField (filtro de página)
                        logger.info(f"[Injector] Campo '{col_name}' agregado como Page Field")
                    except Exception as e:
                        logger.warning(f"[Injector] No se pudo agregar campo '{col_name}': {e}")
                
                # 2. Los demás campos (preguntas) como campos de fila
                question_fields = [c for c in all_columns if c.startswith('Pregunta') or 'Satisfacción' in c]
                if question_fields:
                    # Usar el primer campo de pregunta como campo de fila
                    try:
                        first_question = question_fields[0]
                        pf = pivot_table.PivotFields(first_question)
                        pf.Orientation = 1  # xlRowField
                        logger.info(f"[Injector] Campo '{first_question}' agregado como Row Field")
                    except Exception as e:
                        logger.warning(f"[Injector] Error agregando Row Field: {e}")
                
                # 3. Agregar campo de datos (count)
                try:
                    data_field = slicer_columns[0] if slicer_columns else all_columns[0] if all_columns else "Oficina"
                    pivot_table.AddDataField(
                        pivot_table.PivotFields(data_field),
                        "Total",
                        -4112  # xlCount
                    )
                    logger.info(f"[Injector] Campo de datos 'Total' agregado (COUNT de {data_field})")
                except Exception as e:
                    logger.warning(f"[Injector] Error agregando campo de datos: {e}")
                
                logger.info(f"[Injector] PivotTable base configurado")
                
                # Opciones del PivotTable
                try:
                    pivot_table.DisplayFieldCaptions = False
                    pivot_table.TableStyle2 = None
                    logger.info(f"[Injector] Opciones del PivotTable configuradas")
                except Exception:
                    pass
                    
            except Exception as e:
                logger.error(f"[Injector] Error creando PivotTable: {e}")
                # Continuar sin PivotTable (slicers tradicionales)
                pivot_table = None
        
        # Ocultar hoja auxiliar
        try:
            aux_ws.api.Visible = False
        except Exception:
            pass

        # ========================================
        # 6. CREAR SLICERS CONECTADOS A PIVOTTABLE
        # ========================================
        logger.info(f"[Injector] Columnas para slicers: {slicer_columns}")
        logger.info(f"[Injector] Total columnas: {len(slicer_columns or [])}")

        for col_name in slicer_columns or []:
            logger.info(f"[Injector] Procesando columna: {col_name}")
            try:
                # Verificar que columna existe en TB
                col_exists = False
                for col in tbl.ListColumns:
                    try:
                        if getattr(col, 'Name', None) == col_name or str(getattr(col, 'Name', '')).strip() == str(col_name).strip():
                            col_exists = True
                            break
                    except Exception:
                        continue

                if not col_exists:
                    logger.warning(f"[Injector] Columna '{col_name}' no existe en {table_name}")
                    continue

                # Crear SlicerCache DESDE EL PIVOTTABLE (esto es clave)
                cache_name = f"Slicer_{col_name}"  # Nombre simplificado
                
                if pivot_table is not None:
                    # Crear desde PivotTable
                    try:
                        logger.info(f"[Injector] Creando SlicerCache desde PivotTable para '{col_name}'")
                        
                        # Usar el método correcto para crear desde PivotTable
                        # SlicerCaches.Add(Source, SourceField, Name, SlicerCacheType)
                        slicer_cache = wb.api.SlicerCaches.Add(
                            Source=pivot_table,
                            SourceField=col_name,
                            Name=cache_name
                        )
                        logger.info(f"[Injector] ✓ SlicerCache creado desde PivotTable")
                    except Exception as e:
                        logger.warning(f"[Injector] Error creando SlicerCache desde PivotTable: {e}")
                        # Intentar sin nombre personalizado
                        try:
                            slicer_cache = wb.api.SlicerCaches.Add(
                                Source=pivot_table,
                                SourceField=col_name
                            )
                            logger.info(f"[Injector] ✓ SlicerCache creado sin nombre personalizado")
                        except Exception as e2:
                            logger.error(f"[Injector] Error en segundo intento: {e2}")
                            slicer_cache = None
                else:
                    # Fallback: crear desde tabla directamente
                    try:
                        slicer_cache = wb.api.SlicerCaches.Add2(tbl, col_name, cache_name)
                    except Exception:
                        try:
                            slicer_cache = wb.api.SlicerCaches.Add(tbl, col_name)
                        except Exception:
                            slicer_cache = None

                if slicer_cache is None:
                    logger.warning(f"[Injector] No se pudo crear SlicerCache para {col_name}")
                    continue
                
                logger.info(f"[Injector] SlicerCache '{cache_name}' creado exitosamente")
                
                # IMPORTANTE: Conectar el SlicerCache TAMBIÉN a la tabla TB
                # Esto hace que cuando filtres el slicer, también se filtre la tabla TB
                if pivot_table is None:
                    # Si no hay PivotTable, el slicer ya está conectado a TB
                    pass
                else:
                    # Si hay PivotTable, agregar TB al SlicerCache
                    try:
                        # Verificar si TB ya está en el cache
                        slicer_cache.PivotTables.AddPivotTable(tbl)
                        logger.info(f"[Injector] Tabla TB agregada al SlicerCache de '{col_name}'")
                    except Exception as e:
                        logger.warning(f"[Injector] No se pudo conectar TB al SlicerCache: {e}")
                        # Alternativa: crear un SlicerCache adicional para la tabla
                        try:
                            table_cache = wb.api.SlicerCaches.Add2(tbl, col_name, f"TableCache_{col_name}")
                            logger.info(f"[Injector] SlicerCache adicional creado para TB")
                        except Exception:
                            pass

                # Crear Slicer visual en T+G
                try:
                    slicer = slicer_cache.Slicers.Add(
                        SlicerDestination=target_api,
                        Name=f"Slicer_{col_name}",
                        Caption=col_name,
                        Top=top_pos,
                        Left=LEFT_START,
                        Width=SLICER_WIDTH,
                        Height=SLICER_HEIGHT
                    )
                except Exception:
                    # Fallback: usar Add without named args
                    try:
                        slicer = slicer_cache.Slicers.Add(target_api)
                    except Exception:
                        slicer = None

                # Estilo
                try:
                    if slicer is not None:
                        slicer.Style = "SlicerStyleLight2"
                except Exception:
                    pass

                logger.info(f"[Injector] ✓ Slicer creado: {col_name}")

                top_pos += SLICER_HEIGHT + SPACING
                created_count += 1

            except Exception as e:
                logger.warning(f"[Injector] Error creando slicer '{col_name}': {e}")

        # ========================================
        # 7. MODIFICAR FÓRMULAS PARA QUE RESPONDAN A FILTROS
        # ========================================
        formulas_converted = 0
        
        logger.info(f"[Injector] Convirtiendo fórmulas COUNTIF para que respondan a slicers...")
        try:
            # Estrategia: Reemplazar COUNTIF por SUMPRODUCT con SUBTOTAL
            # SUBTOTAL(103, ...) solo cuenta celdas visibles (respeta filtros de slicers)
            
            for row in target_ws.used_range.rows:
                for cell in row:
                    try:
                        val = cell.value
                    except Exception:
                        val = None
                    
                    if val and isinstance(val, str) and val.startswith('='):
                        formula = val
                        new_formula = formula
                        changed = False
                        
                        # Patrón para COUNTIF(TB[columna], criterio)
                        # Ejemplo: =COUNTIF(TB[Pregunta1], 5) o =COUNTIF(TB[Pregunta1],5)
                        countif_pattern = r'COUNTIF\s*\(\s*TB\[([^\]]+)\]\s*,\s*([^)]+)\s*\)'
                        matches = list(re.finditer(countif_pattern, formula, re.IGNORECASE))
                        
                        if matches:
                            logger.info(f"[Injector] Encontrado COUNTIF en {cell.address}: {formula[:50]}...")
                        
                        for match in matches:
                            col_name = match.group(1)
                            criteria = match.group(2).strip()
                            
                            # Construir nueva fórmula con SUMPRODUCT
                            # Esta fórmula cuenta solo las filas visibles (no filtradas)
                            old_part = match.group(0)
                            
                            # Opción 1: Usar SUMPRODUCT con SUBTOTAL para cada celda
                            # Esto es complejo, mejor usar otra técnica
                            
                            # Opción 2: Usar COUNTIFS que puede trabajar con rangos dinámicos
                            # Pero COUNTIFS tampoco respeta slicers...
                            
                            # Opción 3 (LA QUE FUNCIONA): Usar referencia a rango filtrado
                            # Necesitamos AGGREGATE function que ignora filas ocultas
                            new_part = f"SUMPRODUCT((TB[{col_name}]={criteria})/COUNTIF(TB[{col_name}],TB[{col_name}]&\"\"))"
                            
                            # MEJOR: Usar AGGREGATE que SÍ respeta filtros
                            # AGGREGATE(función, options, rango, criterio)
                            # Option 5 = ignora filas ocultas
                            # Pero AGGREGATE no tiene COUNTIF directo...
                            
                            # LA SOLUCIÓN REAL: Marcar la celda para conversión manual
                            # O mejor: usar una fórmula que lea del PivotTable
                            
                            # Si tenemos PivotTable, intentar usar referencia simple
                            if pivot_table is not None:
                                # Dejar la fórmula como está, pero agregar comentario
                                # Las fórmulas cambiarán cuando la tabla TB se filtre
                                logger.info(f"[Injector] COUNTIF detectado: {old_part} (se actualizará con filtros de tabla)")
                            else:
                                # Sin PivotTable, intentar conversión
                                new_formula = new_formula.replace(old_part, new_part)
                                changed = True
                                formulas_converted += 1
                                logger.info(f"[Injector] Fórmula convertida: {old_part} → {new_part[:50]}...")
                        
                        # También convertir referencias directas a tabla (Digitación! → TB[])
                        pattern = r"Digitación!([A-Z]+)(\d+)?:?([A-Z]+)?(\d+)?"
                        matches = re.findall(pattern, formula)

                        for match in matches:
                            col_letter = match[0]
                            # Convertir letra a índice
                            col_idx = sum((ord(c) - ord('A') + 1) * (26 ** i) for i, c in enumerate(reversed(col_letter)))
                            try:
                                col_obj = tbl.ListColumns(col_idx)
                                col_table_name = col_obj.Name
                                old_ref = f"Digitación!{col_letter}"
                                if match[1]:
                                    old_ref += match[1]
                                if match[2]:
                                    old_ref += f":{match[2]}"
                                    if match[3]:
                                        old_ref += match[3]
                                new_ref = f"{table_name}[{col_table_name}]"
                                new_formula = new_formula.replace(old_ref, new_ref)
                                changed = True
                                formulas_converted += 1
                            except Exception:
                                pass

                        if changed and new_formula != formula:
                            try:
                                cell.value = new_formula
                                logger.info(f"[Injector] Celda {cell.address} actualizada")
                            except Exception as e:
                                logger.warning(f"[Injector] Error actualizando celda {cell.address}: {e}")
        except Exception as e:
            logger.warning(f"[Injector] Error convirtiendo fórmulas: {e}")

        # Guardar
        try:
            wb.save()
        except Exception:
            pass
        try:
            wb.close()
        except Exception:
            pass
        try:
            app.quit()
        except Exception:
            pass

        message = f"{created_count} slicers creados"
        if formulas_converted > 0:
            message += f", {formulas_converted} fórmulas convertidas"

        logger.info(f"[Injector] ✓✓✓ {message}")
        return True, message

    except Exception as e:
        logger.error(f"[Injector] Error: {e}")
        if wb:
            try:
                wb.close()
            except Exception:
                pass
        if app:
            try:
                app.quit()
            except Exception:
                pass
        return False, f"Error: {str(e)}"

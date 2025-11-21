"""
Clonador T+G usando xlwings (lee directamente desde Excel)
Ventaja: Lee TODO sin problemas de XML, slicers, etc.
"""
import xlwings as xw
import xlsxwriter

def clonar_tg_con_xlwings(archivo_referencia, workbook_destino, data, columna_general, n_estimado):
    """
    Clona la hoja T+G desde el archivo de referencia usando xlwings (Excel COM)
    
    Args:
        archivo_referencia: Ruta al archivo .xlsx de referencia
        workbook_destino: Objeto xlsxwriter.Workbook donde se creará la hoja T+G
        data: DataFrame con los datos (no usado, solo para compatibilidad)
        columna_general: Nombre de la columna general (no usado)
        n_estimado: Número estimado (no usado)
    
    Returns:
        Worksheet de xlsxwriter con el T+G clonado
    """
    print("\n🎯 Iniciando clonación con xlwings (Excel directo)...")
    
    # Abrir Excel (invisible)
    app = xw.App(visible=False)
    app.display_alerts = False
    
    try:
        # Abrir archivo de referencia
        print(f"📖 Abriendo archivo de referencia con Excel...")
        wb_ref = app.books.open(archivo_referencia)
        ws_ref = wb_ref.sheets['T+G']
        
        # Crear hoja T+G en el workbook de destino
        TG = workbook_destino.add_worksheet("T+G")
        print(f"✅ Hoja T+G creada en destino")
        
        # Obtener rango usado
        used_range = ws_ref.used_range
        max_row = used_range.last_cell.row
        max_col = used_range.last_cell.column
        
        print(f"📐 Dimensiones detectadas: {max_row} filas × {max_col} columnas")
        
        # Limitar a un rango razonable
        max_row = min(max_row, 200)
        max_col = min(max_col, 50)
        
        print(f"📋 Copiando rango: {max_row} filas × {max_col} columnas")
        
        # ====================
        # 1. COPIAR ANCHOS DE COLUMNA
        # ====================
        print("📏 Copiando anchos de columna...")
        for col in range(1, max_col + 1):
            try:
                ancho = ws_ref.range((1, col)).column_width
                # xlwings usa puntos, xlsxwriter usa caracteres
                ancho_chars = ancho / 7.5  # Aproximación
                TG.set_column(col - 1, col - 1, ancho_chars)
            except:
                pass
        
        # ====================
        # 2. COPIAR ALTURAS DE FILA
        # ====================
        print("📏 Copiando alturas de fila...")
        for row in range(1, min(max_row + 1, 100)):  # Limitar altura a primeras 100 filas
            try:
                altura = ws_ref.range((row, 1)).row_height
                TG.set_row(row - 1, altura)
            except:
                pass
        
        # ====================
        # 3. DETECTAR CELDAS COMBINADAS (simplificado)
        # ====================
        print("🔗 Detectando celdas combinadas...")
        merged_ranges = []
        merged_cells_skip = set()
        
        # Iterar sobre todas las celdas y detectar cuáles están combinadas
        for row in range(1, min(max_row + 1, 100)):  # Solo primeras 100 filas
            for col in range(1, min(max_col + 1, 30)):  # Solo primeras 30 columnas
                if (row - 1, col - 1) in merged_cells_skip:
                    continue
                
                try:
                    cell = ws_ref.range((row, col))
                    merge_area = cell.api.MergeArea
                    
                    # Si la celda está combinada, MergeArea tendrá más de una celda
                    if merge_area.Count > 1:
                        first_row = merge_area.Row - 1
                        first_col = merge_area.Column - 1
                        last_row = first_row + merge_area.Rows.Count - 1
                        last_col = first_col + merge_area.Columns.Count - 1
                        
                        # Solo agregar si es la primera celda del merge
                        if row - 1 == first_row and col - 1 == first_col:
                            merged_ranges.append({
                                'first_row': first_row,
                                'first_col': first_col,
                                'last_row': last_row,
                                'last_col': last_col,
                                'value': cell.value
                            })
                        
                        # Marcar todas las celdas del merge para saltarlas
                        for r in range(first_row, last_row + 1):
                            for c in range(first_col, last_col + 1):
                                if not (r == first_row and c == first_col):
                                    merged_cells_skip.add((r, c))
                except:
                    pass
        
        print(f"   ✓ {len(merged_ranges)} rangos combinados detectados")
        
        # ====================
        # 4. COPIAR VALORES Y FORMATOS CELDA POR CELDA
        # ====================
        print("📝 Copiando contenido de celdas...")
        celdas_copiadas = 0
        
        # Crear conjunto de celdas combinadas (excepto primera de cada merge)
        # Ya lo creamos arriba en merged_cells_skip
        
        for row in range(1, max_row + 1):
            for col in range(1, max_col + 1):
                row_idx = row - 1
                col_idx = col - 1
                
                # Saltar celdas que no son la primera de un merge
                if (row_idx, col_idx) in merged_cells_skip:
                    continue
                
                try:
                    cell = ws_ref.range((row, col))
                    valor = cell.value
                    
                    # Obtener formato
                    formato = workbook_destino.add_format()
                    
                    # Background color
                    try:
                        color = cell.api.Interior.Color
                        if color != 16777215:  # No es blanco
                            # Convertir RGB de Excel a hex
                            r = color & 0xFF
                            g = (color >> 8) & 0xFF
                            b = (color >> 16) & 0xFF
                            formato.set_bg_color(f'#{r:02X}{g:02X}{b:02X}')
                    except:
                        pass
                    
                    # Font
                    try:
                        if cell.api.Font.Bold:
                            formato.set_bold()
                        formato.set_font_size(int(cell.api.Font.Size))
                        font_color = cell.api.Font.Color
                        if font_color != -4105:  # Automático
                            r = font_color & 0xFF
                            g = (font_color >> 8) & 0xFF
                            b = (font_color >> 16) & 0xFF
                            formato.set_font_color(f'#{r:02X}{g:02X}{b:02X}')
                    except:
                        pass
                    
                    # Alignment
                    try:
                        h_align = cell.api.HorizontalAlignment
                        if h_align == -4108:  # xlCenter
                            formato.set_align('center')
                        elif h_align == -4131:  # xlLeft
                            formato.set_align('left')
                        elif h_align == -4152:  # xlRight
                            formato.set_align('right')
                        
                        v_align = cell.api.VerticalAlignment
                        if v_align == -4108:  # xlCenter
                            formato.set_align('vcenter')
                        elif v_align == -4160:  # xlTop
                            formato.set_align('vtop')
                        elif v_align == -4107:  # xlBottom
                            formato.set_align('vbottom')
                    except:
                        pass
                    
                    # Borders
                    try:
                        for edge, xlsxwriter_edge in [(7, 'left'), (10, 'right'), (8, 'top'), (9, 'bottom')]:
                            border_style = cell.api.Borders(edge).LineStyle
                            if border_style != -4142:  # Tiene borde
                                formato.set_border()
                                break
                    except:
                        pass
                    
                    # Escribir valor
                    if valor is not None:
                        formula = cell.formula
                        if formula and formula.startswith('='):
                            TG.write_formula(row_idx, col_idx, formula, formato)
                        else:
                            TG.write(row_idx, col_idx, valor, formato)
                        celdas_copiadas += 1
                    
                except Exception as e:
                    pass
        
        print(f"   ✓ {celdas_copiadas} celdas copiadas")
        
        # ====================
        # 5. APLICAR CELDAS COMBINADAS
        # ====================
        print("🔗 Aplicando celdas combinadas...")
        for mr in merged_ranges:
            try:
                valor = mr['value']
                formato = workbook_destino.add_format({'align': 'center', 'valign': 'vcenter'})
                TG.merge_range(
                    mr['first_row'], mr['first_col'],
                    mr['last_row'], mr['last_col'],
                    valor, formato
                )
            except:
                pass
        
        print(f"   ✓ {len(merged_ranges)} rangos combinados aplicados")
        
        # Cerrar archivo de referencia
        wb_ref.close()
        
    finally:
        # Cerrar Excel
        app.quit()
    
    print("\n✅ Clonación completada con xlwings")
    return TG

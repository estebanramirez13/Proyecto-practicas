"""
Generador OFE V2 - Enfoque profesional: Template-based generation
Usa el archivo de referencia como plantilla y reemplaza solo los datos
"""

def excel_exportar(data, nombre_archivo, numerodepoblacion, Preguntas, columnas_observaciones, 
                   general, oficina, proceso, perido, tipos_grafica, habilitar_filtros=False):
    import pandas as pd
    import shutil
    import openpyxl
    from openpyxl.styles import PatternFill, Font
    import os
    
    # Ruta del archivo template
    template_path = os.path.abspath("Informe de Calidad OFE 202530.xlsx")
    output_path = f"{nombre_archivo}.xlsx"
    
    print(f"[GENERADOR OFE V2 - Template-based]")
    print(f"   Template: {os.path.basename(template_path)}")
    print(f"   Datos input: {data.shape[0]} filas x {data.shape[1]} columnas")
    
    try:
        # 1. Copiar template
        shutil.copy2(template_path, output_path)
        print(f"   [1/4] Template copiado")
        
        # 2. Abrir y actualizar datos
        wb = openpyxl.load_workbook(output_path)
        
        # 3. Reemplazar hoja Digitación con nuevos datos
        if 'Digitación' in wb.sheetnames:
            # Eliminar hoja vieja
            del wb['Digitación']
        
        # Crear nueva hoja con datos
        ws_dig = wb.create_sheet('Digitación', 1)  # Posición 1 (después de Cuestionario)
        
        # Escribir encabezados
        for col_idx, col_name in enumerate(data.columns, 1):
            ws_dig.cell(1, col_idx, col_name)
        
        # Escribir datos
        for row_idx, row_data in enumerate(data.values, 2):
            for col_idx, value in enumerate(row_data, 1):
                ws_dig.cell(row_idx, col_idx, value)
        
        print(f"   [2/4] Datos actualizados ({data.shape[0]} registros)")
        
        # 4. Resaltar columnas si se solicitó
        if habilitar_filtros:
            # Detectar columnas categóricas
            columnas_resaltar = []
            for col in data.columns:
                if len(col) <= 80:
                    try:
                        n_unicos = data[col].nunique()
                        if 2 <= n_unicos <= 100:
                            columnas_resaltar.append(col)
                    except:
                        pass
            
            columnas_resaltar = columnas_resaltar[:5]  # Top 5
            
            # Resaltar encabezados
            fill_amarillo = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
            font_negrita = Font(bold=True, color="BF8F00")
            
            for col_idx, col_name in enumerate(data.columns, 1):
                if col_name in columnas_resaltar:
                    cell = ws_dig.cell(1, col_idx)
                    cell.fill = fill_amarillo
                    cell.font = font_negrita
            
            print(f"   [3/4] {len(columnas_resaltar)} columnas resaltadas")
        else:
            print(f"   [3/4] Sin filtros dinámicos")
        
        # 5. Actualizar metadatos en T+G
        if 'T+G' in wb.sheetnames:
            ws_tg = wb['T+G']
            # Buscar y actualizar celdas con metadata
            for row in ws_tg.iter_rows(min_row=1, max_row=50):
                for cell in row:
                    if cell.value == 'OFICINA':
                        # Actualizar oficina en celda siguiente
                        next_cell = ws_tg.cell(cell.row, cell.column + 2)
                        next_cell.value = oficina
                    elif cell.value == 'SERVICIO' or cell.value == 'PROCESO':
                        next_cell = ws_tg.cell(cell.row, cell.column + 2)
                        next_cell.value = proceso
        
        # 6. Guardar
        wb.save(output_path)
        wb.close()
        
        print(f"   [4/4] Archivo guardado: {output_path}")
        print(f"[OK] Generación completada exitosamente")
        
        return True
        
    except Exception as e:
        print(f"[ERROR] {e}")
        import traceback
        traceback.print_exc()
        return False

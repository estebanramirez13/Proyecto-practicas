"""
Script para clonar la estructura exacta del T+G desde un archivo de referencia
Extrae: posiciones, merged cells, formatos, formulas, dimensiones
"""
import openpyxl
from openpyxl.styles import Font, Fill, Alignment, Border, Side, PatternFill
from copy import copy
import json

def extraer_estructura_tg(archivo_referencia, archivo_salida_json):
    """
    Extrae toda la estructura del T+G y la guarda en JSON
    """
    print(f"📖 Leyendo archivo de referencia: {archivo_referencia}")
    wb = openpyxl.load_workbook(archivo_referencia)
    ws = wb['T+G']
    
    estructura = {
        'merged_cells': [],
        'celdas': [],
        'dimensiones_columnas': {},
        'dimensiones_filas': {},
        'max_row': ws.max_row,
        'max_col': ws.max_column
    }
    
    # Extraer merged cells
    print("📋 Extrayendo celdas combinadas...")
    for merged_range in ws.merged_cells.ranges:
        estructura['merged_cells'].append(str(merged_range))
    
    # Extraer dimensiones de columnas
    print("📏 Extrayendo anchos de columna...")
    for col_letter, col_dimension in ws.column_dimensions.items():
        if col_dimension.width:
            estructura['dimensiones_columnas'][col_letter] = col_dimension.width
    
    # Extraer dimensiones de filas
    print("📏 Extrayendo alturas de fila...")
    for row_num, row_dimension in ws.row_dimensions.items():
        if row_dimension.height:
            estructura['dimensiones_filas'][row_num] = row_dimension.height
    
    # Extraer información de cada celda (hasta fila 100)
    print("📊 Extrayendo contenido y formatos de celdas...")
    for row in range(1, min(101, ws.max_row + 1)):
        for col in range(1, min(36, ws.max_column + 1)):  # Hasta columna AJ (36)
            cell = ws.cell(row, col)
            
            # Solo procesar celdas con contenido o formato
            if cell.value is not None or cell.fill.start_color.index != '00000000':
                col_letter = openpyxl.utils.get_column_letter(col)
                
                celda_info = {
                    'fila': row,
                    'col': col,
                    'coord': f"{col_letter}{row}",
                    'valor': cell.value,
                    'tipo': cell.data_type,
                    'formato': {}
                }
                
                # Extraer formato de fuente
                if cell.font:
                    celda_info['formato']['font'] = {
                        'bold': cell.font.bold,
                        'italic': cell.font.italic,
                        'size': cell.font.size,
                        'color': cell.font.color.rgb if cell.font.color else None,
                        'name': cell.font.name
                    }
                
                # Extraer formato de relleno
                if cell.fill and cell.fill.start_color:
                    celda_info['formato']['fill'] = {
                        'type': cell.fill.fill_type,
                        'color': cell.fill.start_color.rgb if hasattr(cell.fill.start_color, 'rgb') else str(cell.fill.start_color.index)
                    }
                
                # Extraer alineación
                if cell.alignment:
                    celda_info['formato']['alignment'] = {
                        'horizontal': cell.alignment.horizontal,
                        'vertical': cell.alignment.vertical,
                        'wrap_text': cell.alignment.wrap_text
                    }
                
                # Extraer bordes
                if cell.border:
                    celda_info['formato']['border'] = {
                        'left': {'style': cell.border.left.style} if cell.border.left else None,
                        'right': {'style': cell.border.right.style} if cell.border.right else None,
                        'top': {'style': cell.border.top.style} if cell.border.top else None,
                        'bottom': {'style': cell.border.bottom.style} if cell.border.bottom else None,
                    }
                
                # Number format
                if cell.number_format:
                    celda_info['formato']['number_format'] = cell.number_format
                
                estructura['celdas'].append(celda_info)
    
    # Guardar en JSON
    print(f"💾 Guardando estructura en: {archivo_salida_json}")
    with open(archivo_salida_json, 'w', encoding='utf-8') as f:
        json.dump(estructura, f, indent=2, ensure_ascii=False, default=str)
    
    print(f"✅ Estructura extraída:")
    print(f"   - {len(estructura['merged_cells'])} celdas combinadas")
    print(f"   - {len(estructura['celdas'])} celdas con contenido/formato")
    print(f"   - {len(estructura['dimensiones_columnas'])} columnas con ancho personalizado")
    print(f"   - {len(estructura['dimensiones_filas'])} filas con altura personalizada")
    
    return estructura


def aplicar_estructura_tg(workbook, estructura_json, data, nombre_columna_general):
    """
    Aplica la estructura extraída a una nueva hoja T+G
    Reemplaza referencias dinámicas con los datos reales
    """
    print("\n🎨 Aplicando estructura al nuevo archivo...")
    
    # Cargar estructura
    with open(estructura_json, 'r', encoding='utf-8') as f:
        estructura = json.load(f)
    
    TG = workbook.add_worksheet("T+G")
    
    # Aplicar dimensiones de columnas
    print("📏 Aplicando anchos de columna...")
    for col_letter, width in estructura['dimensiones_columnas'].items():
        col_idx = openpyxl.utils.column_index_from_string(col_letter) - 1
        TG.set_column(col_idx, col_idx, width)
    
    # Aplicar dimensiones de filas
    print("📏 Aplicando alturas de fila...")
    for row_num, height in estructura['dimensiones_filas'].items():
        TG.set_row(int(row_num) - 1, height)
    
    # Crear diccionario de formatos
    formatos_cache = {}
    
    def get_formato(formato_info):
        """Crea un formato de XlsxWriter basado en la info extraída"""
        key = json.dumps(formato_info, sort_keys=True)
        if key in formatos_cache:
            return formatos_cache[key]
        
        opciones = {}
        
        # Font
        if 'font' in formato_info and formato_info['font']:
            if formato_info['font'].get('bold'):
                opciones['bold'] = True
            if formato_info['font'].get('italic'):
                opciones['italic'] = True
            if formato_info['font'].get('size'):
                opciones['font_size'] = formato_info['font']['size']
            if formato_info['font'].get('color'):
                color = formato_info['font']['color']
                if isinstance(color, str) and len(color) == 8:
                    opciones['font_color'] = '#' + color[2:]  # Quitar alpha
        
        # Fill
        if 'fill' in formato_info and formato_info['fill']:
            color = formato_info['fill'].get('color')
            if color and color != '00000000':
                if isinstance(color, str) and len(color) == 8:
                    opciones['bg_color'] = '#' + color[2:]
                elif isinstance(color, str) and color.startswith('#'):
                    opciones['bg_color'] = color
        
        # Alignment
        if 'alignment' in formato_info and formato_info['alignment']:
            if formato_info['alignment'].get('horizontal'):
                opciones['align'] = formato_info['alignment']['horizontal']
            if formato_info['alignment'].get('vertical'):
                opciones['valign'] = formato_info['alignment']['vertical']
            if formato_info['alignment'].get('wrap_text'):
                opciones['text_wrap'] = True
        
        # Border
        if 'border' in formato_info and formato_info['border']:
            for side in ['left', 'right', 'top', 'bottom']:
                if formato_info['border'].get(side) and formato_info['border'][side].get('style'):
                    style = formato_info['border'][side]['style']
                    if style == 'thin':
                        opciones[side] = 1
                    elif style == 'medium':
                        opciones[side] = 2
                    elif style == 'thick':
                        opciones[side] = 5
        
        # Number format
        if 'number_format' in formato_info and formato_info['number_format']:
            opciones['num_format'] = formato_info['number_format']
        
        formato = workbook.add_format(opciones)
        formatos_cache[key] = formato
        return formato
    
    # Aplicar merged cells primero
    print("🔗 Aplicando celdas combinadas...")
    for merged_str in estructura['merged_cells']:
        # Parsear el rango (ej: "B1:W1")
        parts = merged_str.split(':')
        if len(parts) == 2:
            start_cell = openpyxl.utils.coordinate_from_string(parts[0])
            end_cell = openpyxl.utils.coordinate_from_string(parts[1])
            
            start_row = start_cell[1] - 1
            start_col = openpyxl.utils.column_index_from_string(start_cell[0]) - 1
            end_row = end_cell[1] - 1
            end_col = openpyxl.utils.column_index_from_string(end_cell[0]) - 1
            
            # Obtener el valor y formato de la primera celda
            primera_celda = next((c for c in estructura['celdas'] 
                                 if c['fila'] == start_row + 1 and c['col'] == start_col + 1), None)
            
            if primera_celda:
                valor = primera_celda.get('valor', '')
                formato = get_formato(primera_celda.get('formato', {}))
                TG.merge_range(start_row, start_col, end_row, end_col, valor, formato)
    
    # Aplicar celdas individuales (que no están en merged)
    print("📝 Aplicando contenido de celdas...")
    merged_coords = set()
    for merged_str in estructura['merged_cells']:
        # Marcar todas las celdas que están en rangos combinados
        parts = merged_str.split(':')
        if len(parts) == 2:
            start = openpyxl.utils.coordinate_from_string(parts[0])
            end = openpyxl.utils.coordinate_from_string(parts[1])
            for r in range(start[1], end[1] + 1):
                for c in range(openpyxl.utils.column_index_from_string(start[0]), 
                              openpyxl.utils.column_index_from_string(end[0]) + 1):
                    merged_coords.add(f"{openpyxl.utils.get_column_letter(c)}{r}")
    
    for celda in estructura['celdas']:
        # Saltar si está en un rango combinado
        if celda['coord'] in merged_coords:
            continue
        
        row = celda['fila'] - 1
        col = celda['col'] - 1
        valor = celda.get('valor')
        formato = get_formato(celda.get('formato', {}))
        
        # Escribir la celda
        if celda.get('tipo') == 'f':  # Es una fórmula
            TG.write_formula(row, col, valor, formato)
        elif valor is not None:
            TG.write(row, col, valor, formato)
    
    print("✅ Estructura aplicada correctamente")
    return TG


if __name__ == "__main__":
    # Archivo de referencia
    archivo_ref = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"
    archivo_json = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\estructura_tg_ofe.json"
    
    # Extraer estructura
    extraer_estructura_tg(archivo_ref, archivo_json)
    
    print("\n✅ Proceso completado. Ahora puedes usar 'aplicar_estructura_tg()' en tu script.")

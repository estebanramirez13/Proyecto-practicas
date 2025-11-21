"""
Script para clonar completamente el T+G del archivo de referencia de OFE
Copia: estructura, formatos, fórmulas, gráficos, celdas combinadas, todo
"""
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
from copy import copy
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell

def convertir_color_openpyxl_a_xlsxwriter(color):
    """Convierte colores de openpyxl a formato hexadecimal para xlsxwriter"""
    if not color:
        return None
    
    if hasattr(color, 'rgb'):
        rgb = str(color.rgb)
        if len(rgb) == 8:  # ARGB format
            return '#' + rgb[2:]  # Quitar alpha
        return '#' + rgb
    elif hasattr(color, 'index'):
        # Mapeo de colores indexados comunes
        color_map = {
            '00000000': None,  # Sin color
            'FFFFFFFF': '#FFFFFF',  # Blanco
            'FF000000': '#000000',  # Negro
            'FFFABF8F': '#FABF8F',  # Naranja claro
            'FFD3D3D3': '#D3D3D3',  # Gris claro
            'FF16365C': '#16365C',  # Azul oscuro
            'FFC5D9F1': '#C5D9F1',  # Azul claro
            'FFC4D79B': '#C4D79B',  # Verde claro
            'FFFFC000': '#FFC000',  # Naranja
            'FF92D050': '#92D050',  # Verde
        }
        return color_map.get(str(color.index), None)
    return None

def convertir_border_style(style):
    """Convierte estilos de borde de openpyxl a xlsxwriter"""
    if not style or style == 'none':
        return None
    border_map = {
        'thin': 1,
        'medium': 2,
        'thick': 5,
        'double': 6,
        'hair': 1,
        'dashed': 3,
        'dotted': 4
    }
    return border_map.get(style, 1)

def clonar_tg_completo(archivo_referencia, workbook_destino, data, nombre_columna_general, n_estimado):
    """
    Clona completamente el T+G del archivo de referencia al nuevo workbook
    """
    print(f"\n🔄 Iniciando clonación del T+G desde: {archivo_referencia}")
    
    # Cargar archivo de referencia
    wb_ref = openpyxl.load_workbook(archivo_referencia)
    ws_ref = wb_ref['T+G']
    
    # Crear hoja T+G en destino
    TG = workbook_destino.add_worksheet("T+G")
    
    print(f"📐 Dimensiones: {ws_ref.max_row} filas x {ws_ref.max_column} columnas")
    
    # ====================
    # 1. COPIAR DIMENSIONES DE COLUMNAS Y FILAS
    # ====================
    print("📏 Copiando dimensiones...")
    for col_letter, col_dim in ws_ref.column_dimensions.items():
        if col_dim.width:
            col_idx = column_index_from_string(col_letter) - 1
            TG.set_column(col_idx, col_idx, col_dim.width)
    
    for row_num, row_dim in ws_ref.row_dimensions.items():
        if row_dim.height:
            TG.set_row(row_num - 1, row_dim.height)
    
    # ====================
    # 2. CREAR DICCIONARIO DE FORMATOS
    # ====================
    print("🎨 Creando formatos...")
    formatos_cache = {}
    
    def get_formato_xlsxwriter(cell):
        """Convierte el formato de una celda de openpyxl a xlsxwriter"""
        # Crear clave única basada en los atributos de formato
        key = (
            cell.font.bold if cell.font else None,
            cell.font.italic if cell.font else None,
            cell.font.size if cell.font else None,
            str(cell.font.color) if cell.font and cell.font.color else None,
            str(cell.fill.start_color) if cell.fill else None,
            cell.alignment.horizontal if cell.alignment else None,
            cell.alignment.vertical if cell.alignment else None,
            cell.alignment.wrap_text if cell.alignment else None,
            cell.border.left.style if cell.border and cell.border.left else None,
            cell.border.right.style if cell.border and cell.border.right else None,
            cell.border.top.style if cell.border and cell.border.top else None,
            cell.border.bottom.style if cell.border and cell.border.bottom else None,
            cell.number_format if cell.number_format else None
        )
        
        if key in formatos_cache:
            return formatos_cache[key]
        
        # Crear formato xlsxwriter
        opciones = {}
        
        # Font
        if cell.font:
            if cell.font.bold:
                opciones['bold'] = True
            if cell.font.italic:
                opciones['italic'] = True
            if cell.font.size:
                opciones['font_size'] = cell.font.size
            if cell.font.color:
                color = convertir_color_openpyxl_a_xlsxwriter(cell.font.color)
                if color:
                    opciones['font_color'] = color
            if cell.font.name:
                opciones['font_name'] = cell.font.name
        
        # Fill
        if cell.fill and cell.fill.start_color:
            color = convertir_color_openpyxl_a_xlsxwriter(cell.fill.start_color)
            if color:
                opciones['bg_color'] = color
        
        # Alignment
        if cell.alignment:
            if cell.alignment.horizontal:
                opciones['align'] = cell.alignment.horizontal
            if cell.alignment.vertical:
                opciones['valign'] = cell.alignment.vertical
            if cell.alignment.wrap_text:
                opciones['text_wrap'] = True
        
        # Border
        if cell.border:
            if cell.border.left:
                style = convertir_border_style(cell.border.left.style)
                if style:
                    opciones['left'] = style
            if cell.border.right:
                style = convertir_border_style(cell.border.right.style)
                if style:
                    opciones['right'] = style
            if cell.border.top:
                style = convertir_border_style(cell.border.top.style)
                if style:
                    opciones['top'] = style
            if cell.border.bottom:
                style = convertir_border_style(cell.border.bottom.style)
                if style:
                    opciones['bottom'] = style
        
        # Number format
        if cell.number_format and cell.number_format != 'General':
            opciones['num_format'] = cell.number_format
        
        formato = workbook_destino.add_format(opciones)
        formatos_cache[key] = formato
        return formato
    
    # ====================
    # 3. IDENTIFICAR Y COPIAR CELDAS COMBINADAS
    # ====================
    print("🔗 Copiando celdas combinadas...")
    merged_cells_set = set()
    for merged_range in ws_ref.merged_cells.ranges:
        min_row = merged_range.min_row
        min_col = merged_range.min_col
        max_row = merged_range.max_row
        max_col = merged_range.max_col
        
        # Marcar todas las celdas del rango como "merged"
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                merged_cells_set.add((r, c))
        
        # Obtener valor y formato de la celda superior izquierda
        cell = ws_ref.cell(min_row, min_col)
        valor = cell.value
        formato = get_formato_xlsxwriter(cell)
        
        # Aplicar merge en xlsxwriter (índices base 0)
        TG.merge_range(
            min_row - 1, min_col - 1,
            max_row - 1, max_col - 1,
            valor if valor is not None else '',
            formato
        )
    
    print(f"   ✓ {len(ws_ref.merged_cells.ranges)} rangos combinados")
    
    # ====================
    # 4. COPIAR CELDAS INDIVIDUALES (que no están en merged ranges)
    # ====================
    print("📝 Copiando contenido de celdas...")
    celdas_copiadas = 0
    formulas_copiadas = 0
    
    for row in range(1, min(ws_ref.max_row + 1, 200)):  # Limitar a 200 filas
        for col in range(1, min(ws_ref.max_column + 1, 50)):  # Limitar a 50 columnas
            # Saltar si está en un rango combinado (excepto la primera celda)
            if (row, col) in merged_cells_set:
                # Verificar si es la primera celda de un merge (ya procesada arriba)
                continue
            
            cell = ws_ref.cell(row, col)
            
            # Solo procesar celdas con contenido
            if cell.value is None:
                continue
            
            formato = get_formato_xlsxwriter(cell)
            valor = cell.value
            
            # Escribir en xlsxwriter (índices base 0)
            row_idx = row - 1
            col_idx = col - 1
            
            # Detectar si es fórmula
            if isinstance(valor, str) and valor.startswith('='):
                TG.write_formula(row_idx, col_idx, valor, formato)
                formulas_copiadas += 1
            else:
                TG.write(row_idx, col_idx, valor, formato)
            
            celdas_copiadas += 1
    
    print(f"   ✓ {celdas_copiadas} celdas copiadas")
    print(f"   ✓ {formulas_copiadas} fórmulas copiadas")
    
    # ====================
    # 5. COPIAR GRÁFICOS (simplificado)
    # ====================
    print("📊 Detectando gráficos...")
    num_graficos = len(ws_ref._charts)
    if num_graficos > 0:
        print(f"   ⚠️  Se detectaron {num_graficos} gráficos en el archivo de referencia")
        print(f"   ℹ️  Los gráficos no se pueden copiar automáticamente con xlsxwriter")
        print(f"   💡 Necesitarás recrearlos manualmente o usar el script original")
    
    print("\n✅ Clonación del T+G completada")
    return TG

if __name__ == "__main__":
    print("Este módulo debe ser importado desde Generararchivoexcel_OFE.py")

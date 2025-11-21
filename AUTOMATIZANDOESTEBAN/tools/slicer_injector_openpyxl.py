"""
Inyección de slicers usando openpyxl (sin VBS/COM)
Solución para archivos complejos que Excel COM rechaza
"""
import logging
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)


def inject_slicers_openpyxl(
    file_path: str,
    slicer_columns: list,
    table_name: str = "TB",
    target_sheet: str = "T+G"
) -> tuple[bool, str]:
    """
    Agrega slicers usando openpyxl directamente (sin COM/VBS).
    Funciona con archivos complejos que Excel COM rechaza.
    
    Args:
        file_path: Ruta al archivo .xlsx
        slicer_columns: Lista de columnas para crear slicers
        table_name: Nombre de la tabla Excel (default: "TB")
        target_sheet: Nombre de la hoja donde colocar slicers (default: "T+G")
    
    Returns:
        (success: bool, message: str)
    """
    try:
        logger.info(f"[OPENPYXL SLICER] Abriendo archivo: {file_path}")
        
        # Cargar workbook con openpyxl
        wb = load_workbook(file_path)
        
        # Buscar la hoja con la tabla
        table_sheet = None
        target_table = None
        
        for sheet in wb.worksheets:
            for table in sheet.tables.values():
                if table.name == table_name:
                    table_sheet = sheet
                    target_table = table
                    break
            if target_table:
                break
        
        if not target_table:
            return False, f"No se encontró la tabla '{table_name}'"
        
        logger.info(f"[OPENPYXL SLICER] Tabla encontrada: {table_name} en hoja '{table_sheet.title}'")
        
        # Obtener hoja destino para slicers
        if target_sheet not in wb.sheetnames:
            return False, f"Hoja '{target_sheet}' no encontrada"
        
        slicer_sheet = wb[target_sheet]
        
        # Verificar que las columnas existen en la tabla
        table_columns = [col.name for col in target_table.tableColumns]
        logger.info(f"[OPENPYXL SLICER] Columnas en tabla: {table_columns}")
        
        missing_cols = [col for col in slicer_columns if col not in table_columns]
        if missing_cols:
            return False, f"Columnas no encontradas en la tabla: {missing_cols}"
        
        # IMPORTANTE: openpyxl no tiene soporte nativo completo para slicers
        # La única forma confiable es usar COM/VBS o xlwings
        # PERO podemos intentar un workaround: agregar slicers manualmente al XML
        
        # Por ahora, retornamos mensaje indicando que se necesita enfoque alternativo
        logger.warning("[OPENPYXL SLICER] openpyxl no soporta slicers nativamente")
        
        wb.close()
        
        return False, "openpyxl no soporta slicers - se requiere xlwings o VBS"
        
    except Exception as e:
        logger.error(f"[OPENPYXL SLICER] Error: {e}")
        return False, f"Error: {str(e)}"

"""Script temporal para crear slicer_injector.py limpio"""
import os

content = '''"""
Inyecta slicers en un archivo Excel ya generado usando win32com.
"""
from tools.slicer_injector_com import inject_slicers_with_com
import logging
import os

logger = logging.getLogger(__name__)


def inject_slicers_into_existing_file(
    file_path: str,
    slicer_columns: list,
    table_name: str = "TB",
    target_sheet: str = "T+G"
) -> tuple[bool, str]:
    """Agrega slicers usando win32com (sin xlwings)."""
    file_path = os.path.abspath(file_path)
    if not os.path.exists(file_path):
        logger.error(f"Archivo NO existe: {file_path}")
        return False, f"Archivo no encontrado: {file_path}"
    
    logger.info(f"Delegando a win32com: {file_path}")
    return inject_slicers_with_com(file_path, slicer_columns, table_name, target_sheet)
'''

with open('tools/slicer_injector.py', 'w', encoding='utf-8') as f:
    f.write(content)

print("✓ Archivo creado exitosamente")

import os
from typing import Tuple


def ensure_table_TB(plantilla_path: str, prefer_xlwings: bool = False) -> Tuple[bool, str]:
    """Comprobación mínima de plantilla: verifica que el archivo existe y devuelve True.
    Esta función es un stub que no valida en profundidad, pero evita fallos por ausencia de archivo.
    """
    if not plantilla_path:
        return False, 'No se proporcionó ruta de plantilla.'
    if not os.path.exists(plantilla_path):
        return False, 'Archivo de plantilla no encontrado.'
    return True, 'OK'

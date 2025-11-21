"""
Repara archivo Excel generado por xlsxwriter para que sea compatible con Excel COM
"""
import openpyxl
import logging
import os

logger = logging.getLogger(__name__)


def repair_excel_for_com(file_path: str) -> tuple[bool, str]:
    """
    Repara un archivo Excel para hacerlo compatible con win32com.
    
    PROBLEMA: xlsxwriter genera archivos válidos pero Excel COM es muy estricto.
    SOLUCIÓN: Abrir con openpyxl y guardar de nuevo (esto normaliza el formato).
    
    Returns:
        (success, message)
    """
    try:
        logger.info(f"[REPAIR] Reparando archivo: {file_path}")
        
        # Abrir con openpyxl (acepta archivos de xlsxwriter)
        wb = openpyxl.load_workbook(file_path)
        
        # Guardar de nuevo (esto normaliza el formato para COM)
        wb.save(file_path)
        wb.close()
        
        logger.info("[REPAIR] ✓ Archivo reparado exitosamente")
        return True, "Archivo normalizado para COM"
        
    except Exception as e:
        logger.error(f"[REPAIR] Error: {e}")
        return False, f"Error al reparar: {str(e)}"

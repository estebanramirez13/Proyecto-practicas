"""
Inyecta slicers en un archivo Excel ya generado.
SOLUCIÓN CON LIMPIEZA: Elimina archivos [trash]/ y repara antes de agregar slicers
"""
import logging
import os
import subprocess
import tempfile
import zipfile
import shutil
import warnings

logger = logging.getLogger(__name__)


def clean_xlsx_corrupted_files(filepath):
    """
    Elimina archivos corruptos [trash]/ generados por xlsxwriter
    """
    try:
        with zipfile.ZipFile(filepath, 'r') as zip_read:
            all_files = zip_read.namelist()
            trash_files = [f for f in all_files if f.startswith('[trash]/')]
            
            if not trash_files:
                logger.info("[CLEANER] No hay archivos [trash]/ que limpiar")
                return True
            
            logger.info(f"[CLEANER] Eliminando {len(trash_files)} archivos corruptos [trash]/")
            
            temp_fd, temp_path = tempfile.mkstemp(suffix='.xlsx')
            os.close(temp_fd)
            
            try:
                with zipfile.ZipFile(temp_path, 'w', zipfile.ZIP_DEFLATED) as zip_write:
                    for file in all_files:
                        if not file.startswith('[trash]/'):
                            data = zip_read.read(file)
                            zip_write.writestr(file, data)
                
                shutil.move(temp_path, filepath)
                logger.info(f"[CLEANER] ✓ Limpiado: {len(trash_files)} archivos eliminados")
                return True
            except Exception as e:
                if os.path.exists(temp_path):
                    os.remove(temp_path)
                raise e
    except Exception as e:
        logger.error(f"[CLEANER] Error: {e}")
        return False


def repair_with_openpyxl(filepath):
    """
    Repara el archivo con openpyxl para corregir inconsistencias XML
    """
    try:
        logger.info("[REPAIR] Reparando archivo con openpyxl...")
        warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')
        
        from openpyxl import load_workbook
        wb = load_workbook(filepath)
        wb.save(filepath)
        wb.close()
        
        logger.info("[REPAIR] ✓ Archivo reparado")
        return True
    except Exception as e:
        logger.error(f"[REPAIR] Error: {e}")
        return False


def inject_slicers_into_existing_file(
    file_path: str,
    slicer_columns: list,
    table_name: str = "TB",
    target_sheet: str = "T+G"
) -> tuple[bool, str]:
    """
    Agrega slicers intentando primero xlwings (más robusto) y fallback a VBScript.
    NUEVA ESTRATEGIA: Limpia archivos corruptos ANTES de abrir con COM
    """
    file_path = os.path.abspath(file_path)
    if not os.path.exists(file_path):
        logger.error(f"Archivo NO existe: {file_path}")
        return False, f"Archivo no encontrado: {file_path}"
    
    logger.info(f"[SLICER] Archivo: {file_path}")
    logger.info(f"[SLICER] Columnas: {slicer_columns}")
    
    try:
        # PASO 0: LIMPIAR ARCHIVOS CORRUPTOS [trash]/ ANTES DE ABRIR
        logger.info("[SLICER] === LIMPIEZA DE ARCHIVOS CORRUPTOS ===")
        clean_xlsx_corrupted_files(file_path)
        logger.info("[SLICER] === ARCHIVO LIMPIO ===")
        
        # PASO 1: MATAR TODOS LOS PROCESOS DE EXCEL
        logger.info("[SLICER] Matando procesos Excel...")
        try:
            subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'], 
                         capture_output=True, timeout=5)
            import time
            time.sleep(2)  # Esperar a que se cierren completamente
        except:
            pass
        
        # PASO 2: INTENTAR CON XLWINGS PRIMERO (más robusto para archivos complejos)
        logger.info("[SLICER] === INTENTANDO CON XLWINGS ===")
        try:
            from tools.slicer_injector_xlwings import inject_slicers_xlwings
            success, message = inject_slicers_xlwings(file_path, slicer_columns, table_name, target_sheet)
            if success:
                logger.info("[SLICER] ✓ Slicers agregados con xlwings")
                return True, message
            else:
                logger.warning(f"[SLICER] xlwings falló: {message}")
        except Exception as e:
            logger.warning(f"[SLICER] xlwings no disponible o falló: {e}")
        
        # PASO 3: FALLBACK A VBS (método original)
        logger.info("[SLICER] === FALLBACK A VBS ===")
        
        # Crear script VBS SIMPLE
        import win32api
        try:
            short_path = win32api.GetShortPathName(file_path)
            logger.info(f"[SLICER] Ruta corta: {short_path}")
        except:
            short_path = file_path
        
        vbs_code = f'''
Option Explicit
Dim objExcel, objWorkbook, objSheet, tbl, objSlicerCache, objSlicer, col
Dim slicerColumns

slicerColumns = Array({', '.join([f'"{col}"' for col in slicer_columns])})

Set objExcel = CreateObject("Excel.Application")
objExcel.Visible = False
objExcel.DisplayAlerts = False

On Error Resume Next
Set objWorkbook = objExcel.Workbooks.Open("{short_path}")
If Err.Number <> 0 Then
    WScript.Echo "ERROR: " & Err.Description
    objExcel.Quit
    WScript.Quit 1
End If
On Error GoTo 0

WScript.Echo "Archivo abierto"

' Buscar tabla
Set tbl = Nothing
For Each objSheet In objWorkbook.Worksheets
    On Error Resume Next
    Set tbl = objSheet.ListObjects("{table_name}")
    On Error GoTo 0
    If Not tbl Is Nothing Then Exit For
Next

If tbl Is Nothing Then
    WScript.Echo "ERROR: Tabla no encontrada"
    objWorkbook.Close False
    objExcel.Quit
    WScript.Quit 1
End If

' Hoja destino
Set objSheet = objWorkbook.Worksheets("{target_sheet}")

' Crear slicers
Dim i, topPos
topPos = 20
For i = LBound(slicerColumns) To UBound(slicerColumns)
    col = slicerColumns(i)
    On Error Resume Next
    Set objSlicerCache = objWorkbook.SlicerCaches.Add(tbl, col)
    If Err.Number = 0 Then
        Set objSlicer = objSlicerCache.Slicers.Add(objSheet, , "Slicer_" & col, col, 20, 1400, 200, 180)
        topPos = topPos + 195
        WScript.Echo "Slicer: " & col
    End If
    Err.Clear
Next

objWorkbook.Save
objWorkbook.Close
objExcel.Quit
WScript.Echo "EXITO: Slicers agregados"
WScript.Quit 0
'''
        
        vbs_file = os.path.join(tempfile.gettempdir(), "add_slicers.vbs")
        with open(vbs_file, 'w', encoding='windows-1252') as f:
            f.write(vbs_code)
        
        logger.info(f"[SLICER] Ejecutando VBS...")
        result = subprocess.run(
            ['cscript.exe', '//NoLogo', vbs_file],
            capture_output=True,
            text=True,
            encoding='windows-1252',
            timeout=60
        )
        
        logger.info(f"[SLICER] Salida: {result.stdout}")
        
        if result.returncode == 0:
            return True, f"✅ Slicers agregados exitosamente\n{result.stdout}"
        else:
            return False, f"Error: {result.stdout or result.stderr}"
            
    except Exception as e:
        logger.error(f"[SLICER] Error: {e}")
        return False, f"Error: {str(e)}"

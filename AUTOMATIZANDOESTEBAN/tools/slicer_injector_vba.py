"""
Solución usando VBA para agregar slicers
"""
import subprocess
import os
import tempfile
import logging

logger = logging.getLogger(__name__)


def inject_slicers_with_vba(
    file_path: str,
    slicer_columns: list,
    table_name: str = "TB",
    target_sheet: str = "T+G"
) -> tuple[bool, str]:
    """
    Agrega slicers usando un script VBA externo.
    
    ESTRATEGIA:
    1. REPARAR archivo con openpyxl (xlsxwriter → openpyxl → Excel COM compatible)
    2. Crear un archivo .vbs (VBScript) que:
       - Abre Excel
       - Abre el archivo
       - Agrega slicers
       - Guarda y cierra
    3. Ejecutar el .vbs con cscript.exe (Windows Script Host)
    """
    try:
        logger.info("[VBA] PASO 1: Reparando archivo con openpyxl...")
        
        # Normalizar ruta
        file_path_original = os.path.abspath(file_path).replace('/', '\\')
        
        # CRÍTICO: Re-guardar con openpyxl para que Excel COM pueda abrirlo
        import openpyxl
        wb_repair = openpyxl.load_workbook(file_path_original)
        wb_repair.save(file_path_original)
        wb_repair.close()
        logger.info("[VBA] ✓ Archivo normalizado con openpyxl")
        
        import time
        time.sleep(2)  # Esperar a que se libere el archivo
        
        # CRÍTICO: Convertir a ruta corta (8.3) para VBS (evita problemas de encoding)
        import win32api
        try:
            file_path_short = win32api.GetShortPathName(file_path_original)
            logger.info(f"[VBA] Ruta corta para VBS: {file_path_short}")
        except Exception as e:
            logger.warning(f"[VBA] No se pudo obtener ruta corta: {e} - usando ruta original")
            file_path_short = file_path_original
        
        logger.info("[VBA] PASO 2: Creando script VBA para slicers...")
        
        # Crear script VBS con RUTA CORTA
        vbs_code = f'''
Option Explicit

Dim objExcel, objWorkbook, objSheet, objTable, objSlicerCache, objSlicer
Dim arrColumns, col, i, topPos

' Configuración
Const FILE_PATH = "{file_path_short}"
Const TABLE_NAME = "{table_name}"
Const TARGET_SHEET = "{target_sheet}"
Dim slicerColumns
slicerColumns = Array({', '.join([f'"{col}"' for col in slicer_columns])})

' Crear Excel
Set objExcel = CreateObject("Excel.Application")
objExcel.Visible = False
objExcel.DisplayAlerts = False  ' CRÍTICO: No mostrar alertas de reparación

' Abrir archivo (Excel lo reparará automáticamente sin mostrar diálogo)
On Error Resume Next
Set objWorkbook = objExcel.Workbooks.Open(FILE_PATH, , False, , , , True)  ' ReadOnly=False, IgnoreReadOnly=True

If Err.Number <> 0 Then
    WScript.Echo "ERROR: No se pudo abrir el archivo - " & Err.Description
    objExcel.Quit
    WScript.Quit 1
End If
On Error GoTo 0

WScript.Echo "Archivo abierto exitosamente"

' Buscar la tabla
Dim tbl
Set tbl = Nothing
For Each objSheet In objWorkbook.Worksheets
    On Error Resume Next
    Set tbl = objSheet.ListObjects(TABLE_NAME)
    On Error GoTo 0
    If Not tbl Is Nothing Then Exit For
Next

If tbl Is Nothing Then
    WScript.Echo "ERROR: Tabla no encontrada"
    objWorkbook.Close False
    objExcel.Quit
    WScript.Quit 1
End If

' Obtener hoja destino
Set objSheet = objWorkbook.Worksheets(TARGET_SHEET)

' Limpiar slicers existentes
On Error Resume Next
For Each objSlicer In objSheet.Slicers
    objSlicer.Delete
Next
On Error GoTo 0

' Crear slicers
topPos = 20
For i = LBound(slicerColumns) To UBound(slicerColumns)
    col = slicerColumns(i)
    
    On Error Resume Next
    Set objSlicerCache = objWorkbook.SlicerCaches.Add(tbl, col)
    
    If Err.Number = 0 Then
        Set objSlicer = objSlicerCache.Slicers.Add(objSheet, , "Slicer_" & col, col, 20, 1400, 200, 180)
        topPos = topPos + 195
        WScript.Echo "Slicer creado: " & col
    Else
        WScript.Echo "Error con slicer: " & col & " - " & Err.Description
    End If
    Err.Clear
    On Error GoTo 0
Next

' Guardar y cerrar
objWorkbook.Save
objWorkbook.Close
objExcel.Quit

WScript.Echo "EXITO: Slicers agregados"
WScript.Quit 0
'''
        
        # Guardar script VBS con encoding Windows-1252 (ANSI)
        vbs_file = os.path.join(tempfile.gettempdir(), "add_slicers.vbs")
        with open(vbs_file, 'w', encoding='windows-1252') as f:
            f.write(vbs_code)
        
        logger.info(f"[VBA] Script creado: {vbs_file}")
        logger.info(f"[VBA] Ejecutando script...")
        
        # Ejecutar con cscript
        result = subprocess.run(
            ['cscript.exe', '//NoLogo', vbs_file],
            capture_output=True,
            text=True,
            encoding='windows-1252',  # Importante para leer la salida
            timeout=60
        )
        
        logger.info(f"[VBA] Return code: {result.returncode}")
        logger.info(f"[VBA] Stdout:\n{result.stdout}")
        logger.info(f"[VBA] Stderr:\n{result.stderr}")
        
        if result.returncode == 0:
            return True, f"✅ Slicers agregados exitosamente\n{result.stdout}"
        else:
            error_msg = result.stderr if result.stderr else result.stdout
            logger.error(f"[VBA] Fallo con código {result.returncode}")
            return False, f"Error VBA (código {result.returncode}):\n{error_msg}"
            
    except subprocess.TimeoutExpired:
        return False, "Timeout - El script VBA tardó demasiado"
    except Exception as e:
        logger.error(f"[VBA] Error: {e}")
        return False, f"Error al ejecutar VBA: {str(e)}"

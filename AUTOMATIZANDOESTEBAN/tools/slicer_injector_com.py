"""
Inyecta slicers usando win32com directamente (sin xlwings)
MÁS CONFIABLE para archivos en OneDrive
"""
import win32com.client
import pythoncom
import logging
import os
import time
import shutil
import tempfile

logger = logging.getLogger(__name__)


def inject_slicers_with_com(
    file_path: str,
    slicer_columns: list,
    table_name: str = "TB",
    target_sheet: str = "T+G"
) -> tuple[bool, str]:
    """
    Crea slicers usando win32com directamente (más bajo nivel que xlwings).
    ESTRATEGIA ANTI-ONEDRIVE:
    1. Copiar archivo a carpeta TEMP (fuera de OneDrive)
    2. Abrir copia con win32com (sin bloqueos)
    3. Modificar copia
    4. Reemplazar original con copia modificada
    """
    excel = None
    wb = None
    temp_file = None
    
    try:
        logger.info("[COM] Iniciando proceso anti-OneDrive...")
        
        # Convertir a ruta absoluta de Windows
        file_path = os.path.abspath(file_path)
        logger.info(f"[COM] Archivo original: {file_path}")
        
        # PASO 0: REPARAR ARCHIVO (xlsxwriter → openpyxl → COM compatible)
        logger.info("[COM] PASO 0: Reparando archivo para compatibilidad COM...")
        try:
            import openpyxl
            wb_repair = openpyxl.load_workbook(file_path)
            wb_repair.save(file_path)
            wb_repair.close()
            logger.info("[COM] ✓ Archivo reparado (xlsxwriter → openpyxl → COM compatible)")
        except Exception as e:
            logger.warning(f"[COM] No se pudo reparar (continuando): {e}")
        
        # Esperar a que se libere
        time.sleep(2)
        
        # PASO 1: COPIAR A TEMP (fuera de OneDrive)
        temp_dir = tempfile.gettempdir()
        temp_file = os.path.join(temp_dir, f"temp_slicer_{os.path.basename(file_path)}")
        temp_file = os.path.abspath(temp_file)  # Asegurar ruta absoluta
        
        logger.info(f"[COM] PASO 1: Copiando a TEMP...")
        try:
            shutil.copy2(file_path, temp_file)
            logger.info(f"[COM] ✓ Copiado a: {temp_file}")
        except Exception as e:
            logger.error(f"[COM] Error copiando: {e}")
            raise
        
        # Esperar a que se complete la copia
        time.sleep(1)
        
        # Verificar que existe
        if not os.path.exists(temp_file):
            raise FileNotFoundError(f"Archivo temporal no se creó: {temp_file}")
        
        logger.info(f"[COM] Tamaño archivo temp: {os.path.getsize(temp_file)} bytes")
        
        # Inicializar COM
        logger.info("[COM] Inicializando COM...")
        pythoncom.CoInitialize()
        
        # CRÍTICO: Cerrar TODAS las instancias de Excel antes de abrir
        logger.info("[COM] Cerrando instancias previas de Excel...")
        try:
            import win32com.client
            # Intentar conectar a instancias existentes y cerrarlas
            try:
                existing_excel = win32com.client.GetActiveObject("Excel.Application")
                logger.info("[COM] Encontrada instancia de Excel activa - cerrando...")
                existing_excel.Quit()
                time.sleep(2)
            except:
                logger.info("[COM] No hay instancias de Excel activas")
        except Exception as e:
            logger.warning(f"[COM] Error al cerrar Excel previo: {e}")
        
        # Crear aplicación Excel NUEVA
        logger.info("[COM] Creando Excel.Application NUEVA...")
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.AskToUpdateLinks = False  # No preguntar por links
        excel.EnableEvents = False  # Deshabilitar eventos
        
        # Abrir COPIA en TEMP con ruta COMPLETA
        logger.info(f"[COM] Abriendo copia TEMP: {temp_file}")
        logger.info(f"[COM] Usando ruta absoluta: {os.path.abspath(temp_file)}")
        
        # CRÍTICO: win32com necesita ruta completa sin barras mixtas
        temp_file_win = temp_file.replace('/', '\\')
        logger.info(f"[COM] Ruta normalizada: {temp_file_win}")
        
        # Parámetros adicionales para Workbooks.Open
        # ReadOnly=False, UpdateLinks=0 (no actualizar)
        try:
            wb = excel.Workbooks.Open(
                Filename=temp_file_win,
                UpdateLinks=0,  # No actualizar links
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
                Notify=False
            )
            logger.info("[COM] ✓✓✓ Archivo abierto exitosamente")
        except Exception as open_error:
            logger.error(f"[COM] Error al abrir: {open_error}")
            logger.error(f"[COM] Tipo de error: {type(open_error)}")
            raise
        
        # Buscar tabla TB
        tbl = None
        tbl_sheet = None
        for sheet in wb.Worksheets:
            try:
                tbl = sheet.ListObjects(table_name)
                tbl_sheet = sheet
                logger.info(f"[COM] Tabla '{table_name}' encontrada en '{sheet.Name}'")
                break
            except:
                continue
        
        if not tbl:
            wb.Close(SaveChanges=False)
            excel.Quit()
            pythoncom.CoUninitialize()
            return False, f"Tabla {table_name} no encontrada"
        
        # Buscar hoja destino
        target_ws = None
        for sheet in wb.Worksheets:
            if sheet.Name == target_sheet:
                target_ws = sheet
                break
        
        if not target_ws:
            wb.Close(SaveChanges=False)
            excel.Quit()
            pythoncom.CoUninitialize()
            return False, f"Hoja {target_sheet} no encontrada"
        
        # Crear slicers
        created_count = 0
        left_pos = 1000  # Posición inicial
        top_pos = 20
        
        for col_name in slicer_columns:
            try:
                logger.info(f"[COM] Creando slicer para: {col_name}")
                
                # Crear SlicerCache
                slicer_cache = wb.SlicerCaches.Add(tbl, col_name)
                
                # Crear Slicer visual
                slicer = slicer_cache.Slicers.Add(
                    target_ws,
                    Name=f"Slicer_{col_name}",
                    Caption=col_name,
                    Top=top_pos,
                    Left=left_pos,
                    Width=200,
                    Height=180
                )
                
                created_count += 1
                top_pos += 195  # Siguiente posición
                logger.info(f"[COM] ✓ Slicer '{col_name}' creado")
                
            except Exception as e:
                logger.warning(f"[COM] No se pudo crear slicer '{col_name}': {e}")
                continue
        
        # Guardar y cerrar COPIA
        logger.info("[COM] Guardando copia modificada...")
        wb.Save()
        wb.Close()
        excel.Quit()
        pythoncom.CoUninitialize()
        
        # PASO 2: REEMPLAZAR ORIGINAL con COPIA
        logger.info(f"[COM] Esperando 2s antes de reemplazar...")
        time.sleep(2)
        
        logger.info(f"[COM] Reemplazando original con copia modificada...")
        shutil.copy2(temp_file, file_path)
        
        # Limpiar archivo temporal
        try:
            os.remove(temp_file)
            logger.info("[COM] Archivo temporal eliminado")
        except Exception as e:
            logger.warning(f"[COM] No se pudo eliminar temp: {e}")
        
        if created_count > 0:
            message = f"✅ {created_count} slicers creados exitosamente (método anti-OneDrive)"
            logger.info(f"[COM] {message}")
            return True, message
        else:
            return False, "No se pudo crear ningún slicer"
            
    except Exception as e:
        logger.error(f"[COM] Error: {e}")
        
        # Limpiar
        if wb:
            try:
                wb.Close(SaveChanges=False)
            except:
                pass
        if excel:
            try:
                excel.Quit()
            except:
                pass
        try:
            pythoncom.CoUninitialize()
        except:
            pass
        
        # Limpiar archivo temporal
        if temp_file and os.path.exists(temp_file):
            try:
                os.remove(temp_file)
            except:
                pass
        
        return False, f"Error al crear slicers: {str(e)}"

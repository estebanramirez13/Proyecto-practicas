"""
Limpiador de archivos XLSX corruptos por xlsxwriter
Elimina la carpeta [trash]/ y repara con openpyxl
"""
import zipfile
import os
import tempfile
import shutil
from openpyxl import load_workbook
import warnings

def clean_xlsx_trash(filepath):
    """
    Elimina archivos corruptos de la carpeta [trash]/ en un archivo XLSX
    
    Args:
        filepath: Ruta al archivo .xlsx a limpiar
        
    Returns:
        bool: True si se limpiaron archivos, False si no había trash
    """
    try:
        # Leer archivo original
        with zipfile.ZipFile(filepath, 'r') as zip_read:
            all_files = zip_read.namelist()
            
            # Identificar archivos trash
            trash_files = [f for f in all_files if f.startswith('[trash]/')]
            
            if not trash_files:
                print(f"✓ No hay archivos [trash]/ que limpiar")
                return False
            
            print(f"🧹 Encontrados {len(trash_files)} archivos corruptos en [trash]/")
            
            # Crear archivo temporal limpio
            temp_fd, temp_path = tempfile.mkstemp(suffix='.xlsx')
            os.close(temp_fd)
            
            try:
                # Escribir nuevo ZIP sin archivos trash
                with zipfile.ZipFile(temp_path, 'w', zipfile.ZIP_DEFLATED) as zip_write:
                    for file in all_files:
                        if not file.startswith('[trash]/'):
                            data = zip_read.read(file)
                            zip_write.writestr(file, data)
                
                # Reemplazar archivo original
                shutil.move(temp_path, filepath)
                print(f"✅ Archivo limpiado: {len(trash_files)} archivos corruptos eliminados")
                return True
                
            except Exception as e:
                # Limpiar archivo temporal en caso de error
                if os.path.exists(temp_path):
                    os.remove(temp_path)
                raise e
                
    except Exception as e:
        print(f"❌ Error limpiando archivo: {e}")
        return False

def repair_with_openpyxl(filepath):
    """
    Abre y re-guarda el archivo con openpyxl para repararlo
    
    Args:
        filepath: Ruta al archivo .xlsx a reparar
        
    Returns:
        bool: True si se reparó exitosamente
    """
    try:
        print(f"🔧 Reparando archivo con openpyxl...")
        
        # Suprimir warnings de openpyxl
        warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')
        
        # Cargar y re-guardar
        wb = load_workbook(filepath)
        wb.save(filepath)
        wb.close()
        
        print(f"✅ Archivo reparado con openpyxl")
        return True
        
    except Exception as e:
        print(f"❌ Error reparando con openpyxl: {e}")
        return False

def full_clean_and_repair(filepath):
    """
    Limpieza completa: elimina [trash]/ y repara con openpyxl
    
    Args:
        filepath: Ruta al archivo .xlsx
        
    Returns:
        bool: True si todo fue exitoso
    """
    # Paso 1: Limpiar archivos trash
    clean_xlsx_trash(filepath)
    
    # Paso 2: Reparar con openpyxl
    return repair_with_openpyxl(filepath)

if __name__ == "__main__":
    # Test con Informe_OFE.xlsx
    test_file = "Informe_OFE.xlsx"
    if os.path.exists(test_file):
        print(f"\n🧪 Limpieza y reparación completa de {test_file}...")
        success = full_clean_and_repair(test_file)
        
        if success:
            # Verificar resultado
            with zipfile.ZipFile(test_file, 'r') as z:
                trash = [f for f in z.namelist() if f.startswith('[trash]/')]
                print(f"\n📊 Archivos [trash]/ restantes: {len(trash)}")
                print(f"📦 Total archivos en ZIP: {len(z.namelist())}")
    else:
        print(f"❌ No se encontró {test_file}")

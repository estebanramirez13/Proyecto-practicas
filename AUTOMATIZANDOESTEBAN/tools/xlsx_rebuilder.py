"""
Reconstruye un archivo XLSX corrupto copiando solo los datos válidos
a un archivo nuevo creado desde cero con openpyxl
"""
import openpyxl
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
import warnings
import logging
import os
import shutil

logger = logging.getLogger(__name__)
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')


def rebuild_xlsx_clean(source_path, dest_path=None):
    """
    Reconstruye un archivo XLSX copiando datos a un archivo nuevo limpio
    
    Args:
        source_path: Archivo corrupto generado por xlsxwriter  
        dest_path: Ruta de salida (si None, sobreescribe source_path)
    
    Returns:
        bool: True si fue exitoso
    """
    if dest_path is None:
        dest_path = source_path + ".tmp"
        replace_original = True
    else:
        replace_original = False
    
    try:
        logger.info(f"[REBUILD] Cargando archivo corrupto: {source_path}")
        source_wb = load_workbook(source_path, data_only=False)
        
        logger.info(f"[REBUILD] Creando archivo nuevo limpio")
        dest_wb = Workbook()
        dest_wb.remove(dest_wb.active)  # Eliminar hoja por defecto
        
        # Copiar cada hoja
        for sheet_name in source_wb.sheetnames:
            logger.info(f"[REBUILD] Copiando hoja: {sheet_name}")
            source_sheet = source_wb[sheet_name]
            dest_sheet = dest_wb.create_sheet(title=sheet_name)
            
            # Copiar valores y fórmulas
            for row in source_sheet.iter_rows():
                for cell in row:
                    dest_cell = dest_sheet[cell.coordinate]
                    
                    # Copiar valor o fórmula
                    if cell.value is not None:
                        if isinstance(cell.value, str) and cell.value.startswith('='):
                            dest_cell.value = cell.value  # Fórmula
                        else:
                            dest_cell.value = cell.value  # Valor
                    
                    # Copiar formato básico
                    if cell.has_style:
                        try:
                            dest_cell.font = cell.font.copy()
                            dest_cell.border = cell.border.copy()
                            dest_cell.fill = cell.fill.copy()
                            dest_cell.number_format = cell.number_format
                            dest_cell.alignment = cell.alignment.copy()
                        except:
                            pass  # Ignorar errores de estilo
            
            # Copiar dimensiones de columnas
            for col in source_sheet.column_dimensions:
                if col in source_sheet.column_dimensions:
                    dest_sheet.column_dimensions[col].width = source_sheet.column_dimensions[col].width
            
            # Copiar alturas de filas
            for row in source_sheet.row_dimensions:
                if row in source_sheet.row_dimensions:
                    dest_sheet.row_dimensions[row].height = source_sheet.row_dimensions[row].height
            
            # Copiar tablas
            if hasattr(source_sheet, 'tables') and source_sheet.tables:
                for table_name, table_coords in source_sheet.tables.items():
                    try:
                        logger.info(f"[REBUILD]   Copiando tabla: {table_name}")
                        source_table = source_sheet.tables[table_name]
                        
                        # Crear tabla nueva
                        new_table = Table(
                            displayName=table_name,
                            ref=source_table.ref
                        )
                        new_table.tableStyleInfo = TableStyleInfo(
                            name="TableStyleMedium2",
                            showFirstColumn=False,
                            showLastColumn=False,
                            showRowStripes=True,
                            showColumnStripes=False
                        )
                        dest_sheet.add_table(new_table)
                    except Exception as e:
                        logger.warning(f"[REBUILD]   Error copiando tabla {table_name}: {e}")
        
        # Guardar archivo limpio
        logger.info(f"[REBUILD] Guardando archivo reconstruido: {dest_path}")
        dest_wb.save(dest_path)
        
        source_wb.close()
        dest_wb.close()
        
        # Reemplazar original si es necesario
        if replace_original:
            logger.info(f"[REBUILD] Reemplazando archivo original")
            os.replace(dest_path, source_path)
        
        logger.info(f"[REBUILD] ✅ Reconstrucción exitosa")
        return True
        
    except Exception as e:
        logger.error(f"[REBUILD] ❌ Error: {e}")
        if replace_original and os.path.exists(dest_path):
            os.remove(dest_path)
        return False


if __name__ == "__main__":
    import sys
    logging.basicConfig(level=logging.INFO, format='%(message)s')
    
    test_file = "Informe_OFE.xlsx"
    if len(sys.argv) > 1:
        test_file = sys.argv[1]
    
    if os.path.exists(test_file):
        print(f"\n🔨 Reconstruyendo {test_file}...")
        backup = test_file.replace('.xlsx', '_backup.xlsx')
        shutil.copy(test_file, backup)
        print(f"📦 Backup creado: {backup}")
        
        success = rebuild_xlsx_clean(test_file)
        if success:
            print(f"\n✅ Archivo reconstruido exitosamente")
            
            # Verificar
            import zipfile
            with zipfile.ZipFile(test_file, 'r') as z:
                trash = [f for f in z.namelist() if '[trash]' in f]
                print(f"📊 Archivos [trash]/ en archivo nuevo: {len(trash)}")
                print(f"📦 Total archivos: {len(z.namelist())}")
        else:
            print(f"\n❌ Error en reconstrucción")
    else:
        print(f"❌ No se encontró {test_file}")

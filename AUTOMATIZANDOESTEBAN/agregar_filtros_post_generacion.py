"""
Post-procesador para agregar filtros a archivos Excel YA GENERADOS
NO modifica hojas con fórmulas (T+G, Metodología, etc.)
SOLO agrega formato y filtros en hoja Digitación
"""
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.worksheet.table import Table, TableStyleInfo

def agregar_filtros_amarillos(archivo_excel, columnas_resaltar):
    """
    Agrega formato amarillo a columnas específicas en la hoja Digitación
    
    Args:
        archivo_excel: Ruta al archivo .xlsx
        columnas_resaltar: Lista de nombres de columnas a resaltar
    """
    if not columnas_resaltar:
        print("   ⚠️  No hay columnas para resaltar")
        return
    
    try:
        print(f"\n📝 Post-procesando: {archivo_excel}")
        print(f"   Columnas a resaltar: {len(columnas_resaltar)}")
        
        # Cargar workbook
        wb = openpyxl.load_workbook(archivo_excel)
        
        # Verificar que existe hoja Digitación
        if "Digitación" not in wb.sheetnames:
            print("   ⚠️  No se encontró hoja 'Digitación'")
            wb.close()
            return
        
        ws = wb["Digitación"]
        print(f"   📊 Hoja 'Digitación': {ws.max_row} filas x {ws.max_column} columnas")
        
        # Leer headers (primera fila)
        headers = {}
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(1, col_idx)
            if cell.value:
                headers[cell.value] = col_idx
        
        print(f"   📋 {len(headers)} columnas detectadas")
        
        # Formato amarillo
        amarillo = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        bold_font = Font(bold=True)
        
        # Aplicar formato a columnas resaltadas
        resaltadas = 0
        for col_name in columnas_resaltar:
            if col_name in headers:
                col_idx = headers[col_name]
                # Resaltar SOLO la cabecera (fila 1)
                cell = ws.cell(1, col_idx)
                cell.fill = amarillo
                cell.font = bold_font
                resaltadas += 1
                print(f"      ✓ Columna '{col_name[:40]}...' resaltada")
        
        if resaltadas == 0:
            print("   ⚠️  Ninguna columna coincidió con los nombres proporcionados")
            wb.close()
            return
        
        # Habilitar auto-filtro en toda la tabla
        if ws.auto_filter:
            # Ya tiene filtro, solo actualizamos
            print("   📌 Filtro ya existente, actualizando...")
        else:
            # Agregar filtro
            ws.auto_filter.ref = ws.dimensions
            print("   📌 Filtro agregado a toda la tabla")
        
        # Guardar cambios
        wb.save(archivo_excel)
        wb.close()
        
        print(f"\n   ✅ {resaltadas} columnas resaltadas exitosamente")
        print(f"   💾 Archivo guardado: {archivo_excel}")
        
    except Exception as e:
        print(f"\n   ❌ Error en post-procesamiento: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    # Prueba
    agregar_filtros_amarillos(
        "TEST_TESORERIA_OFE.xlsx",
        ["Usted es:", "Base", "DESC_PROGRAMA"]
    )

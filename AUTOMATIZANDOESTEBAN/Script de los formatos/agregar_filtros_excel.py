"""
Módulo para agregar capacidades de filtrado avanzado a reportes Excel OFE.
Solución profesional que modifica el archivo usando openpyxl para agregar 
capacidades de filtrado dinámico en columnas clave.

Autor: Sistema automatizado
"""

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
import sys
import time
import os


def agregar_filtros_avanzados(ruta_archivo, columnas_filtro=None, sheet_name='Digitación'):
    """
    Agrega filtros automáticos y resalta columnas de filtrado en la hoja de datos.
    
    Args:
        ruta_archivo (str): Ruta al archivo Excel generado
        columnas_filtro (list): Lista de nombres de columnas para resaltar como filtros clave
        sheet_name (str): Nombre de la hoja donde aplicar filtros (default: 'Digitación')
    
    Returns:
        bool: True si se aplicaron filtros exitosamente
    """
    
    if not os.path.exists(ruta_archivo):
        print(f"❌ Archivo no encontrado: {ruta_archivo}")
        return False
    
    # Esperar un momento para que el archivo esté disponible
    time.sleep(1)
    
    try:
        print(f"📂 Abriendo archivo con openpyxl: {os.path.basename(ruta_archivo)}")
        wb = openpyxl.load_workbook(ruta_archivo)
        
        if sheet_name not in wb.sheetnames:
            print(f"⚠️ Hoja '{sheet_name}' no encontrada")
            wb.close()
            return False
        
        ws = wb[sheet_name]
        
        # Obtener dimensiones de datos
        max_row = ws.max_row
        max_col = ws.max_column
        
        if max_row < 2:
            print("⚠️ No hay datos suficientes para aplicar filtros")
            wb.close()
            return False
        
        print(f"   📊 Datos: {max_row} filas x {max_col} columnas")
        
        # Verificar si ya hay una tabla
        tabla_existente = None
        for table in ws.tables.values():
            tabla_existente = table
            break
        
        if tabla_existente:
            print(f"   ✅ Tabla existente detectada: {tabla_existente.name}")
            
            # Asegurar que la tabla tenga AutoFilter habilitado
            if not tabla_existente.autoFilter:
                tabla_existente.autoFilter = tabla_existente.ref
                print("   🎛️ AutoFilter activado en tabla existente")
            
            # Resaltar columnas de filtro si se especificaron
            if columnas_filtro:
                headers = [cell.value for cell in ws[1]]
                for col_name in columnas_filtro:
                    if col_name in headers:
                        col_idx = headers.index(col_name) + 1
                        col_letter = get_column_letter(col_idx)
                        
                        # Resaltar encabezado de columna de filtro
                        header_cell = ws[f"{col_letter}1"]
                        header_cell.fill = openpyxl.styles.PatternFill(
                            start_color="FFF2CC",  # Amarillo suave
                            end_color="FFF2CC",
                            fill_type="solid"
                        )
                        header_cell.font = openpyxl.styles.Font(bold=True, color="BF8F00")
                        
                        print(f"   🔸 Columna resaltada: {col_name} (columna {col_letter})")
        else:
            # No hay tabla, aplicar AutoFilter manualmente
            print("   ℹ️ No se detectó tabla, aplicando AutoFilter...")
            ws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{max_row}"
            print(f"   🎛️ AutoFilter aplicado en rango A1:{get_column_letter(max_col)}{max_row}")
        
        # Agregar hoja de instrucciones separada
        if "Instrucciones_Filtros" not in wb.sheetnames:
            ws_instrucciones = wb.create_sheet("Instrucciones_Filtros", 1)  # Después de Digitación
            
            # Título
            ws_instrucciones['A1'] = "💡 CÓMO USAR LOS FILTROS DINÁMICOS"
            ws_instrucciones['A1'].font = openpyxl.styles.Font(bold=True, size=14, color="1F4E78")
            ws_instrucciones.row_dimensions[1].height = 25
            
            # Instrucciones
            instrucciones = [
                "",
                "📊 COLUMNAS RESALTADAS EN AMARILLO:",
                "",
            ]
            
            if columnas_filtro:
                instrucciones.append("Las siguientes columnas están resaltadas en la hoja 'Digitación' porque contienen")
                instrucciones.append("datos categóricos útiles para segmentar la información:")
                instrucciones.append("")
                for i, col in enumerate(columnas_filtro[:5], 1):
                    instrucciones.append(f"   {i}. {col}")
                instrucciones.append("")
            
            instrucciones.extend([
                "🎯 PASOS PARA FILTRAR DATOS:",
                "",
                "   1. Vaya a la hoja 'Digitación'",
                "   2. Busque las columnas resaltadas en AMARILLO (son las más útiles)",
                "   3. Haga clic en ▼ junto al nombre de cualquier columna",
                "   4. Seleccione los valores que desea ver",
                "   5. Haga clic en 'Aceptar'",
                "",
                "💡 CONSEJOS:",
                "",
                "   • Puede filtrar por MÚLTIPLES columnas simultáneamente",
                "   • Los gráficos en 'T+G' NO se actualizan automáticamente con filtros",
                "   • Para quitar filtros: clic en ▼ > 'Borrar filtro'",
                "   • Para quitar TODOS los filtros: pestaña Datos > Borrar",
                "",
                "📈 EJEMPLO DE USO:",
                "",
                "   Pregunta: '¿Cuántos estudiantes de Ingeniería Civil respondieron?'",
                "   Solución:",
                "      1. Filtrar columna 'DESC_PROGRAMA' → Seleccionar 'Ingeniería Civil'",
                "      2. Filtrar columna 'Usted es:' → Seleccionar 'Estudiante'",
                "      3. Ver total de filas filtradas en la parte inferior",
                "",
            ])
            
            # Escribir instrucciones
            for i, texto in enumerate(instrucciones, 3):
                cell = ws_instrucciones[f'A{i}']
                cell.value = texto
                
                if texto.startswith("📊") or texto.startswith("🎯") or texto.startswith("💡") or texto.startswith("📈"):
                    cell.font = openpyxl.styles.Font(bold=True, size=11, color="C65911")
                elif texto.strip().startswith(("1.", "2.", "3.", "4.", "5.", "•")):
                    cell.font = openpyxl.styles.Font(size=10)
                
            # Ajustar ancho de columna
            ws_instrucciones.column_dimensions['A'].width = 90
            
            print("   📄 Hoja de instrucciones creada")
        
        # Guardar cambios
        wb.save(ruta_archivo)
        wb.close()
        
        print(f"✅ Filtros dinámicos aplicados exitosamente")
        return True
        
    except PermissionError:
        print(f"❌ El archivo está abierto en Excel. Cierre el archivo e intente nuevamente.")
        return False
    except Exception as e:
        print(f"❌ Error aplicando filtros: {type(e).__name__}: {e}")
        import traceback
        traceback.print_exc()
        return False


def probar_con_archivo_real():
    """Prueba con el archivo OFE real generado"""
    
    # Buscar archivo de prueba más reciente
    archivos = [f for f in os.listdir('.') if f.startswith('PRUEBA_OFE_REAL') and f.endswith('.xlsx')]
    if not archivos:
        print("❌ No se encontró archivo PRUEBA_OFE_REAL*.xlsx")
        print("   Genere uno primero con: py -3 test_ofe_real.py")
        return
    
    archivo = sorted(archivos)[-1]
    print(f"🧪 Probando con archivo: {archivo}\n")
    
    # Columnas detectadas del dataset real OFE
    columnas_filtro = ['Servicio', 'Financiación', 'Tipo de encuestado']
    
    resultado = agregar_filtros_avanzados(
        archivo,
        columnas_filtro=columnas_filtro,
        sheet_name='Digitación'
    )
    
    if resultado:
        print(f"\n✅ Archivo listo: {archivo}")
        print("   Abra el archivo y use los filtros en la hoja 'Digitación'")


if __name__ == '__main__':
    if len(sys.argv) > 1:
        # Modo: se especificó archivo por argumento
        archivo = sys.argv[1]
        columnas = sys.argv[2:] if len(sys.argv) > 2 else None
        agregar_filtros_avanzados(archivo, columnas_filtro=columnas)
    else:
        # Modo prueba
        probar_con_archivo_real()

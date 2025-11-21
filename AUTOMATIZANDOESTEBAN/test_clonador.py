"""Script de diagnóstico del clonador T+G.

Se conserva para uso manual local. Para evitar ejecuciones durante la
colección de pytest movemos la lógica a una función `main()` y añadimos
guardia `if __name__ == '__main__'`.
"""

import os


def main():
    import sys
    print("=" * 60)
    print("🔍 DIAGNÓSTICO DEL CLONADOR T+G")
    print("=" * 60)

    # 1. Verificar que el archivo de referencia existe
    archivo_ref = r"C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"
    print(f"\n1️⃣ Verificando archivo de referencia...")
    print(f"   Ruta: {archivo_ref}")
    if os.path.exists(archivo_ref):
        print(f"   ✅ Archivo encontrado")
        print(f"   Tamaño: {os.path.getsize(archivo_ref):,} bytes")
    else:
        print(f"   ❌ Archivo NO encontrado")
        return 1

    # 2. Intentar importar openpyxl
    print(f"\n2️⃣ Verificando openpyxl...")
    try:
        import openpyxl
        print(f"   ✅ openpyxl importado correctamente")
        print(f"   Versión: {openpyxl.__version__}")
    except Exception as e:
        print(f"   ❌ Error al importar openpyxl: {e}")
        return 2

    # 3. Intentar abrir el archivo de referencia
    print(f"\n3️⃣ Intentando abrir archivo de referencia...")
    try:
        wb_ref = openpyxl.load_workbook(archivo_ref, data_only=False)
        print(f"   ✅ Archivo abierto correctamente")
        print(f"   Hojas disponibles: {wb_ref.sheetnames}")
    except Exception as e:
        print(f"   ❌ Error al abrir archivo: {e}")
        return 3

    # 4. Verificar que existe la hoja T+G
    print(f"\n4️⃣ Verificando hoja 'T+G'...")
    if 'T+G' in wb_ref.sheetnames:
        ws = wb_ref['T+G']
        print(f"   ✅ Hoja 'T+G' encontrada")
        print(f"   Dimensiones: {ws.max_row} filas × {ws.max_column} columnas")
        print(f"   Primera celda: {ws.cell(1, 1).value}")
    else:
        print(f"   ❌ Hoja 'T+G' no encontrada")
        print(f"   Hojas disponibles: {wb_ref.sheetnames}")
        return 4

    # 5. Intentar importar el módulo clonador
    print(f"\n5️⃣ Importando módulo clonador...")
    try:
        from clonar_tg_ofe import clonar_tg_completo
        print(f"   ✅ Módulo clonar_tg_ofe importado")
    except Exception as e:
        print(f"   ❌ Error al importar módulo: {e}")
        import traceback
        traceback.print_exc()
        return 5

    # 6. Intentar crear un workbook de prueba con xlsxwriter
    print(f"\n6️⃣ Creando workbook de prueba...")
    try:
        import xlsxwriter
        import pandas as pd

        wb_test = xlsxwriter.Workbook('test_clonador_output.xlsx')
        data_test = pd.DataFrame({'A': [1, 2, 3], 'B': [4, 5, 6]})

        print(f"   ✅ xlsxwriter listo")
        print(f"   Probando clonador completo...")

        # Ejecutar clonador
        TG = clonar_tg_completo(archivo_ref, wb_test, data_test, 'B', 3)

        wb_test.close()

        print(f"\n✅ CLONADOR FUNCIONÓ CORRECTAMENTE")
        print(f"   Archivo de prueba creado: test_clonador_output.xlsx")

    except Exception as e:
        print(f"\n❌ ERROR EN EL CLONADOR:")
        print(f"   {e}")
        import traceback
        traceback.print_exc()
        return 10

    print("\n" + "=" * 60)
    print("✅ TODAS LAS PRUEBAS PASARON")
    print("=" * 60)
    return 0


if __name__ == '__main__':
    import sys
    sys.exit(main())

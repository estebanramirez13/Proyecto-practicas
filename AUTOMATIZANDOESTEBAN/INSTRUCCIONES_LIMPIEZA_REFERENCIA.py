"""
INSTRUCCIONES PARA LIMPIAR ARCHIVO DE REFERENCIA
=================================================

El archivo "Informe de Calidad OFE 202530.xlsx" tiene extensiones XML
que openpyxl no puede leer (slicers, controles ActiveX, etc.).

OPCIÓN 1 - LIMPIAR MANUALMENTE (RECOMENDADA):
---------------------------------------------
1. Abre "Informe de Calidad OFE 202530.xlsx" en Excel
2. Haz clic en "Archivo" → "Guardar como..."
3. Guárdalo con el nombre: "Informe_OFE_LIMPIO.xlsx"
4. Cierra Excel
5. Ejecuta de nuevo la aplicación Streamlit

OPCIÓN 2 - GUARDAR SOLO LA HOJA T+G:
------------------------------------
1. Abre "Informe de Calidad OFE 202530.xlsx" en Excel
2. Click derecho en la pestaña "T+G" → "Mover o copiar..."
3. Selecciona "(crear nuevo libro)"
4. Marca "Crear una copia"
5. Guarda el nuevo archivo como "Referencia_TG_OFE.xlsx"
6. Cierra Excel

OPCIÓN 3 - COPIAR/PEGAR EN NUEVO ARCHIVO:
-----------------------------------------
1. Abre "Informe de Calidad OFE 202530.xlsx" en Excel
2. Selecciona toda la hoja T+G (Ctrl+A)
3. Copia (Ctrl+C)
4. Crea un nuevo libro de Excel (Ctrl+N)
5. Pega (Ctrl+V)
6. Guarda como "Referencia_TG_OFE_SIMPLE.xlsx"

Después de hacer cualquiera de estas opciones, vuelve aquí
y yo actualizaré el código para usar el nuevo archivo limpio.

"""
print(__doc__)

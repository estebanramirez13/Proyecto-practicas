"""
Clonador T+G usando xlwings OPTIMIZADO
Lee todo como arrays de una vez para máxima velocidad
"""
import xlwings as xw
import xlsxwriter

def clonar_tg_con_xlwings_rapido(archivo_referencia, workbook_destino, data, columna_general, n_estimado):
    """
    Clona la hoja T+G desde el archivo de referencia usando xlwings (Excel COM)
    Versión OPTIMIZADA: copia valores masivamente
    """
    print("\n🎯 Iniciando clonación RÁPIDA con xlwings...")
    
    # Abrir Excel (invisible)
    app = xw.App(visible=False)
    app.display_alerts = False
    app.screen_updating = False  # Desactivar actualización de pantalla
    
    try:
        # Abrir archivo de referencia
        print(f"📖 Abriendo archivo de referencia...")
        wb_ref = app.books.open(archivo_referencia)
        ws_ref = wb_ref.sheets['T+G']
        
        # Crear hoja T+G en el workbook de destino
        TG = workbook_destino.add_worksheet("T+G")
        print(f"✅ Hoja T+G creada en destino")
        
        # Definir rango fijo basado en la estructura conocida
        # Del archivo de referencia sabemos que hay contenido hasta fila 200 aprox
        max_row = 200
        max_col = 30  # Columnas A-AD
        
        print(f"📋 Copiando rango: {max_row} filas × {max_col} columnas")
        
        # ====================
        # 1. COPIAR TODO EL CONTENIDO DE UNA VEZ
        # ====================
        print("📝 Leyendo valores del archivo de referencia...")
        valores = ws_ref.range((1, 1), (max_row, max_col)).value
        
        print("✍️  Escribiendo valores en el archivo de destino...")
        celdas_copiadas = 0
        formato_basico = workbook_destino.add_format()
        
        for row_idx in range(max_row):
            for col_idx in range(max_col):
                try:
                    valor = valores[row_idx][col_idx] if max_row > 1 else valores[col_idx]
                    if valor is not None:
                        TG.write(row_idx, col_idx, valor, formato_basico)
                        celdas_copiadas += 1
                except:
                    pass
        
        print(f"   ✓ {celdas_copiadas} celdas copiadas")
        
        # ====================
        # 2. COPIAR ANCHOS DE COLUMNA
        # ====================
        print("📏 Copiando anchos de columna...")
        for col in range(1, max_col + 1):
            try:
                ancho = ws_ref.range((1, col)).column_width
                ancho_chars = ancho / 7.5  # Convertir de puntos a caracteres
                TG.set_column(col - 1, col - 1, ancho_chars)
            except:
                pass
        
        # ====================
        # 3. COPIAR ALGUNAS ALTURAS CLAVE
        # ====================
        print("📏 Copiando alturas de filas...")
        for row in range(1, min(50, max_row + 1)):  # Solo primeras 50 filas
            try:
                altura = ws_ref.range((row, 1)).row_height
                TG.set_row(row - 1, altura)
            except:
                pass
        
        # ====================
        # 4. APLICAR FORMATOS CLAVE (título, encabezados)
        # ====================
        print("🎨 Aplicando formatos principales...")
        
        # Formato del título principal (fila 1)
        formato_titulo = workbook_destino.add_format({
            'bold': True,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': '#FABF8F',
            'font_size': 12,
            'border': 2
        })
        
        # Intentar aplicar formato al título (suele estar combinado en fila 1)
        try:
            TG.merge_range(0, 1, 0, 22, valores[0][1] if valores[0][1] else 'EVALUACIÓN DE LA CALIDAD DE LOS SERVICIOS', formato_titulo)
        except:
            pass
        
        # Cerrar archivo de referencia
        wb_ref.close()
        
    finally:
        # Cerrar Excel
        app.quit()
    
    print("\n✅ Clonación completada")
    return TG

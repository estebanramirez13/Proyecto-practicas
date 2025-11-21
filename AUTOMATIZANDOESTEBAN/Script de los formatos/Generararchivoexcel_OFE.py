def excel_exportar(data, nombre_archivo,numerodepoblacion, Preguntas,columnas_observaciones,general,oficina,proceso, perido,tipos_grafica, habilitar_filtros=False, usar_plantilla=False):
    """
    Generador OFE - Usa Tesorería (PROBADO Y FUNCIONAL)
    NO post-procesa para evitar corrupción de archivos
    
    Parámetros:
        usar_plantilla: Si True, usa el generador basado en plantilla con slicers dinámicos (xlwings)
    """
    import importlib.util
    import pandas as pd
    import sys
    import os
    
    sys.path.append(os.path.dirname(os.path.abspath(__file__)).replace('Script de los formatos', ''))
    
    # ====== AUTO-DETECCIÓN DE PREGUNTAS ======
    if not Preguntas or len(Preguntas) == 0:
        print("\n🔍 Detectando preguntas automáticamente...")
        Preguntas = []
        for col in data.columns:
            if "5 -" in col or "Supera notablemente" in col:
                if col != general and col not in columnas_observaciones:
                    Preguntas.append(col)
        
        if Preguntas:
            print(f"   ✅ {len(Preguntas)} preguntas detectadas")
    
    # ====== AUTO-DETECCIÓN DE PREGUNTA GENERAL ======
    if not general or general == "General":
        for col in data.columns:
            if "satisfacción general" in col.lower() or "satisfaccion general" in col.lower():
                general = col
                print(f"   ✅ Pregunta general detectada")
                break
    
    # ====== DETECCIÓN DE COLUMNAS IDEALES PARA FILTRADO ======
    columnas_filtrado = []
    if habilitar_filtros:
        print("\n🔎 Identificando columnas ideales para filtrado...")
        for col in data.columns:
            if len(col) <= 100:
                try:
                    n_unicos = data[col].nunique()
                    if 2 <= n_unicos <= 100:
                        if col not in Preguntas and col not in columnas_observaciones and col != general:
                            columnas_filtrado.append(col)
                            print(f"   📌 {col} ({n_unicos} valores)")
                except:
                    pass
        
        columnas_filtrado = columnas_filtrado[:5]
    
    try:
        # ====== MODO PLANTILLA CON SLICERS DINÁMICOS (XLWINGS) ======
        if usar_plantilla:
            print("\n🎨 MODO PLANTILLA: Generando con slicers dinámicos...")
            print("   • Template: Informe de Calidad OFE 202530.xlsx")
            print("   • Generador: xlwings con fallback robusto")
            print("   • Slicers: Segmentación automática OFE\n")
            
            # Importar el generador basado en plantilla
            from generar_excel_ofe_xlwings import generar_ofe_desde_plantilla_xlwings
            
            # Ruta del template
            ruta_plantilla = os.path.abspath(
                os.path.join(os.path.dirname(__file__), '..', 'Informe de Calidad OFE 202530.xlsx')
            )
            
            if not os.path.exists(ruta_plantilla):
                print(f"⚠️  Template no encontrado en: {ruta_plantilla}")
                print("   Generando con modo estándar...")
                usar_plantilla = False
            else:
                # Generar con plantilla
                ruta_salida = f"{nombre_archivo}.xlsx"
                exito = generar_ofe_desde_plantilla_xlwings(
                    ruta_archivo=ruta_salida,
                    data=data,
                    columnas_slicer=None,  # Auto-detecta las columnas de slicers
                    ruta_plantilla=ruta_plantilla,
                    perfil='OFE'
                )
                
                if exito:
                    print("\n" + "="*80)
                    print("✅ INFORME OFE CON PLANTILLA GENERADO EXITOSAMENTE")
                    print("="*80)
                    print(f"📄 Archivo: {nombre_archivo}.xlsx")
                    print(f"📊 Hoja 'T+G': Tablas y gráficas del template preservadas")
                    print(f"🎛️  Hoja 'Segmentación': 3 slicers dinámicos creados")
                    print(f"   • Usted es:")
                    print(f"   • Servicio accedido")
                    print(f"   • Forma de financiación")
                    print("\n💡 USO:")
                    print("   1. Abrir Excel y dirigirse a la hoja 'Segmentación'")
                    print("   2. Usar los slicers para filtrar los datos")
                    print("   3. Las tablas de 'Digitación' se filtrarán automáticamente")
                    print("="*80)
                    return  # Salir exitosamente
                else:
                    print("⚠️  Generación con plantilla falló, usando modo estándar...")
                    usar_plantilla = False
        
        # ====== GENERAR CON TESORERÍA (SIN MODIFICACIONES) ======
        if not usar_plantilla:
            print("\n⚙️  Generando informe estándar...")
            spec = importlib.util.spec_from_file_location(
                "modulo_tesoreria", 
                os.path.abspath(os.path.join(os.path.dirname(__file__), 'Generararchivoexcel_Tesoreria.py'))
            )
            modulo_base = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(modulo_base)

        # Generar informe completo
        modulo_base.excel_exportar(
            data, nombre_archivo, numerodepoblacion, Preguntas, 
            columnas_observaciones, general, oficina, proceso, perido, tipos_grafica
        )

        print("\n" + "="*80)
        print("✅ INFORME OFE GENERADO EXITOSAMENTE")
        print("="*80)
        print(f"📄 Archivo: {nombre_archivo}.xlsx")
        print(f"📊 {len(Preguntas)} preguntas procesadas")
        print(f"📈 Matriz de Satisfacción-Importancia incluida")
        
        if habilitar_filtros and columnas_filtrado:
            print(f"\n💡 COLUMNAS RECOMENDADAS PARA FILTRADO MANUAL EN EXCEL:")
            for i, col in enumerate(columnas_filtrado, 1):
                print(f"   {i}. {col}")
            print("\n📝 Para aplicar filtros:")
            print("   1. Abrir Excel > Hoja 'Digitación'")
            print("   2. Seleccionar cualquier celda de la tabla")
            print("   3. Datos > Filtro (o Ctrl+Shift+L)")
            print("   4. Usar desplegables en las columnas listadas arriba")
        
        print("="*80)
        
    except Exception as e:
        print(f"\n❌ Error: {e}")
        import traceback
        traceback.print_exc()
        raise

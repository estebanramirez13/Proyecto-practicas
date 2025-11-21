import streamlit as st
import pandas as pd
import importlib.util
from pathlib import Path
import os
import datetime

# Set project root for robust imports
PROJECT_ROOT = Path(__file__).resolve().parent

from tools.column_sanitizer import ensure_columns

st.set_page_config(page_title="Generador de Informes OFE", page_icon="📊", layout="wide")

# --- Estilos ---
st.markdown("""
    <style>
    .main-title {
        text-align: center;
        font-size: 36px;
        color: #2c3e50;
        margin-top: 20px;
        font-weight: bold;
    }
    .section-title {
        font-size: 20px;
        margin-top: 25px;
        color: #34495e;
        border-bottom: 1px solid #ccc;
        padding-bottom: 6px;
    }
    </style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">📊 Generador de Informes de Calidad</div>', unsafe_allow_html=True)

# --- 1. CARGA DE ARCHIVO ---
st.markdown('<div class="section-title">1️⃣ Subir archivo Excel</div>', unsafe_allow_html=True)
archivo_excel = st.file_uploader("Cargar archivo .xlsx", type=["xlsx"])

if archivo_excel:
    st.session_state["archivo_excel"] = archivo_excel
if "archivo_excel" in st.session_state and archivo_excel is None:
    archivo_excel = st.session_state["archivo_excel"]

df = pd.DataFrame()
if archivo_excel is not None:
    try:
        df = pd.read_excel(archivo_excel)
        st.session_state["df_encuesta"] = df
        st.success("✅ Archivo cargado exitosamente")
    except Exception as e:
        st.error(f"❌ Error al leer el archivo: {e}")
elif "df_encuesta" in st.session_state:
    df = st.session_state["df_encuesta"]

# --- 2. CONFIGURACIÓN ---
if not df.empty:
    st.markdown('<div class="section-title">2️⃣ Configuración del informe</div>', unsafe_allow_html=True)
    
    # Nombre de oficina
    oficina_nombre = st.text_input("🏢 Nombre de la oficina", value="Oficina Nueva")
    
    # Proceso
    proceso_nombre = st.text_input("📋 Nombre del proceso", value="Servicio General")
    
    # Nombre del archivo
    nombre_archivo = st.text_input("📝 Nombre del archivo de salida (sin extensión)", value="Informe_OFE")
    
    # Población
    numerodepoblacion = st.number_input("👥 Número de población", min_value=1, step=1, value=100)
    
    # Periodo
    periodo = st.text_input("📅 Periodo de la encuesta", value="2025-1")
    
    # Vista previa
    st.dataframe(df.head(), use_container_width=True)
    
    # --- 3. DETECCIÓN AUTOMÁTICA DE COLUMNAS ---
    st.markdown('<div class="section-title">3️⃣ Detección de columnas</div>', unsafe_allow_html=True)
    
    # Detectar columnas de preguntas (valores 1-5, No Aplica)
    posibles_valores = {"1", "2", "3", "4", "5", "No Aplica"}
    columnas_pregunta = []
    nombre_columna_general = ""
    
    for col in df.columns:
        valores = set(df[col].dropna().astype(str).unique())
        contiene_valores = valores.issubset(posibles_valores) or len(valores.intersection(posibles_valores)) >= 3
        es_general = "general" in col.lower()
        
        if contiene_valores and not es_general:
            columnas_pregunta.append(col)
        elif es_general:
            nombre_columna_general = col
    
    st.info(f"✅ Preguntas detectadas: {len(columnas_pregunta)}")
    
    # Permitir ajustar columnas
    columnas_seleccionadas = st.multiselect(
        "Columnas de preguntas:", 
        options=df.columns.tolist(), 
        default=columnas_pregunta
    )
    
    # Columna general
    if nombre_columna_general:
        st.info(f"✅ Columna general detectada: {nombre_columna_general}")
    else:
        nombre_columna_general = st.selectbox("Selecciona columna de satisfacción general:", df.columns.tolist())
    
    # Detectar observaciones
    palabras_obs = ["comentario", "sugerencia", "observacion"]
    columnas_obs = [col for col in df.columns if any(p in col.lower() for p in palabras_obs)]
    
    columnas_observaciones = st.multiselect(
        "Columnas de comentarios/observaciones:", 
        options=df.columns.tolist(), 
        default=columnas_obs
    )
    
    # --- 4. MODO DE GENERACIÓN ---
    st.markdown('<div class="section-title">4️⃣ Seleccionar modo de generación</div>', unsafe_allow_html=True)
    
    modo = st.radio(
        "¿Cómo quieres generar el informe?",
        options=[
            "📄 Sin filtros (tradicional)",
            "🎛️ Con filtros dinámicos (slicers interactivos)"
        ],
        index=1
    )
    
    generar_con_slicers = modo.startswith("🎛️")
    
    # Si elige con slicers, permitir seleccionar columnas para filtrar
    slicer_columns = []
    if generar_con_slicers:
        st.info("ℹ️ Los slicers permitirán filtrar TODA la información del informe de forma interactiva")
        
        # Filtrar columnas categóricas (no numéricas y con pocos valores únicos)
        columnas_disponibles = []
        for col in df.columns:
            if pd.api.types.is_numeric_dtype(df[col]):
                continue
            if df[col].nunique() > 50:
                continue
            columnas_disponibles.append(col)
        
        if columnas_disponibles:
            slicer_columns = st.multiselect(
                "🎚️ Selecciona columnas para usar como filtros:",
                options=columnas_disponibles,
                default=columnas_disponibles[:2] if len(columnas_disponibles) >= 2 else columnas_disponibles,
                help="Estas columnas aparecerán como filtros interactivos en el informe"
            )
        else:
            st.warning("⚠️ No se encontraron columnas categóricas para usar como filtros")
            generar_con_slicers = False
    
    # --- 5. GENERAR INFORME ---
    st.markdown('<div class="section-title">5️⃣ Generar informe</div>', unsafe_allow_html=True)
    
    if st.button("🚀 Generar Informe", type="primary"):
        if not columnas_seleccionadas:
            st.error("❌ Selecciona al menos una columna de pregunta")
        else:
            try:
                with st.spinner("⏳ Generando informe..."):
                    ruta_salida = f"{nombre_archivo}.xlsx"
                    # Si es oficina nueva y con filtros, migrar a tablas dinámicas y slicers
                    if oficina_nombre.strip().lower() == "oficina nueva" and generar_con_slicers and slicer_columns:
                        from helpers.reporte_oficina_nueva_slicers import generar_reporte_oficina_nueva_con_slicers
                        st.info("🚀 Generando informe con segmentación dinámica y slicers...")
                        resultado = generar_reporte_oficina_nueva_con_slicers(
                            df,
                            plantilla_path="Script de los formatos/plantilla_ofe.xlsx", # Ajusta si tu plantilla tiene otro nombre
                            output_path=ruta_salida,
                            campos_slicer=slicer_columns
                        )
                        if resultado.get("success"):
                            st.success(f"✅ Informe generado exitosamente: {ruta_salida}")
                            with open(ruta_salida, "rb") as f:
                                st.download_button(
                                    label="📥 Descargar informe",
                                    data=f,
                                    file_name=os.path.basename(ruta_salida),
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                )
                        else:
                            st.error(f"🚨 Error: {resultado.get('error')}")
                    else:
                        # Flujo tradicional
                        ruta_script = "Script de los formatos/Generararchivoexcel_OFE.py"
                        if not os.path.isfile(ruta_script):
                            st.error(f"❌ No se encontró el script: {ruta_script}")
                        else:
                            spec = importlib.util.spec_from_file_location("modulo_ofe", ruta_script)
                            modulo = importlib.util.module_from_spec(spec)
                            spec.loader.exec_module(modulo)
                            if hasattr(modulo, "excel_exportar"):
                                expected_cols = set(columnas_seleccionadas)
                                if nombre_columna_general:
                                    expected_cols.add(nombre_columna_general)
                                expected_cols.update(columnas_observaciones)
                                expected_cols.update(slicer_columns)
                                df = ensure_columns(df, expected_cols)
                                modulo.excel_exportar(
                                    df, 
                                    nombre_archivo,
                                    numerodepoblacion,
                                    columnas_seleccionadas,
                                    columnas_observaciones,
                                    nombre_columna_general,
                                    oficina_nombre,
                                    proceso_nombre,
                                    periodo,
                                    {}  # tipos_grafica vacío
                                )
                                if os.path.exists(ruta_salida):
                                    st.success(f"✅ Informe generado exitosamente: {ruta_salida}")
                                    with open(ruta_salida, "rb") as f:
                                        st.download_button(
                                            label="📥 Descargar informe",
                                            data=f,
                                            file_name=os.path.basename(ruta_salida),
                                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                        )
                            else:
                                st.error("❌ El script no contiene la función 'excel_exportar'")
            except Exception as e:
                st.error(f"🚨 Error al generar: {e}")
                import traceback
                st.code(traceback.format_exc())

# --- PIE DE PÁGINA ---
st.markdown('<div class="footer">Desarrollado con ❤️ · Universidad del Norte · 2025</div>', unsafe_allow_html=True)

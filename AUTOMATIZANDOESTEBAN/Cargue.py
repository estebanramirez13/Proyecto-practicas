import streamlit as st
import pandas as pd
import importlib.util
from pathlib import Path
import sys
import datetime
import os
from datetime import datetime, timezone

PROJECT_ROOT = Path(__file__).resolve().parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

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

# Advertencia importante
st.info("💡 **Nota importante:** Si vas a generar un informe con slicers, asegúrate de cerrar Excel completamente antes de generar.")

# --- 1. CARGA DE ARCHIVO ---
st.markdown('<div class="section-title">1️⃣ Subir archivo Excel</div>', unsafe_allow_html=True)
archivo_excel = st.file_uploader("Cargar archivo .xlsx", type=["xlsx"])

if archivo_excel:
    st.session_state["archivo_excel"] = archivo_excel
if "archivo_excel" in st.session_state and archivo_excel is None:
    archivo_excel = st.session_state["archivo_excel"]

df = pd.DataFrame()
columnas_atributos_seleccionadas = []  # Inicializar como variable global

if archivo_excel is not None:
    try:
        # Preguntar fila de encabezado
        st.info("🔍 ¿En qué fila comienzan los encabezados (nombres de columnas)?")
        header_row = st.number_input(
            "Fila de encabezado (1 = primera fila):", 
            min_value=1, 
            max_value=20, 
            value=1, 
            step=1,
            help="Indica en qué fila están los nombres de las columnas. Normalmente es la fila 1."
        )
        
        # Leer Excel con la fila de encabezado especificada
        df = pd.read_excel(archivo_excel, header=header_row-1)
        st.session_state["df_encuesta"] = df
        st.success(f"✅ Archivo cargado exitosamente (encabezado en fila {header_row})")
    except Exception as e:
        st.error(f"❌ Error al leer el archivo: {e}")
elif "df_encuesta" in st.session_state:
    df = st.session_state["df_encuesta"]

# --- 2. CONFIGURACIÓN ---
has_data = not df.empty
st.markdown('<div class="section-title">2️⃣ Configuración del informe</div>', unsafe_allow_html=True)

# Nombre de oficina & Proceso — preferimos selectboxes basados en config/oficinas.json
offices_config = {}
try:
    import json
    oficinas_path = PROJECT_ROOT / 'config' / 'oficinas.json'
    if os.path.exists(oficinas_path):
        with open(oficinas_path, 'r', encoding='utf-8') as f:
            offices_config = json.load(f)
except Exception:
    offices_config = {}

# Mostrar selectbox de oficina (permitir seleccionar antes de subir archivo)
offices_list = sorted(list(offices_config.keys())) if offices_config else []
if offices_list:
    # Añadir opción para crear una nueva oficina (para mantener comportamiento anterior)
    offices_with_new = offices_list + ["➕ Oficina nueva..."]
    selected_office = st.selectbox("🏢 Nombre de la oficina", options=offices_with_new, index=0)

    if selected_office == "➕ Oficina nueva...":
        # Comportamiento antiguo: permitir escribir el nombre de la oficina y proceso
        oficina_nombre = st.text_input("🏢 Nombre de la oficina", value="Oficina Nueva")
        proceso_nombre = st.text_input("📋 Nombre del proceso", value="Servicio General")
    else:
        oficina_nombre = selected_office
        # Procesos disponibles según oficina seleccionada
        procesos_opts = offices_config.get(oficina_nombre, {}).get('procesos', [])
        if procesos_opts:
            proceso_nombre = st.selectbox("📋 Nombre del proceso", options=procesos_opts, index=0)
        else:
            proceso_nombre = st.text_input("📋 Nombre del proceso", value="Servicio General")
else:
    # Fallback: si no hay config, permitir texto libre
    oficina_nombre = st.text_input("🏢 Nombre de la oficina", value="Oficina Nueva")
    proceso_nombre = st.text_input("📋 Nombre del proceso", value="Servicio General")

# Nombre del archivo
nombre_archivo = st.text_input("📝 Nombre del archivo de salida (sin extensión)", value="Informe_OFE", disabled=not has_data)

# Población
numerodepoblacion = st.number_input("👥 Número de población", min_value=1, step=1, value=100, disabled=not has_data)

# Periodo
periodo = st.text_input("📅 Periodo de la encuesta", value="2025-1", disabled=not has_data)

if has_data:
    st.dataframe(df.head(), width='stretch')
else:
    st.info("Carga un archivo .xlsx para ver una vista previa aquí y habilitar las opciones de configuración.")

# --- 3. DETECCIÓN AUTOMÁTICA DE COLUMNAS ---
st.markdown('<div class="section-title">3️⃣ Detección de columnas</div>', unsafe_allow_html=True)

if has_data:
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
        "📊 Columnas de preguntas:", 
        options=df.columns.tolist(), 
        default=columnas_pregunta,
        help="Estas son las columnas que contienen las respuestas de la encuesta (1-5, No Aplica)"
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
        "📝 Columnas de comentarios/observaciones:", 
        options=df.columns.tolist(), 
        default=columnas_obs
    )
else:
    st.info("Sube un archivo para que el sistema detecte columnas automáticamente.")
    columnas_seleccionadas = []
    nombre_columna_general = ""
    columnas_observaciones = []

# --- 4. MODO DE GENERACIÓN ---
st.markdown('<div class="section-title">4️⃣ Seleccionar modo de generación</div>', unsafe_allow_html=True)

modo = st.radio(
    "¿Cómo quieres generar el informe?",
    options=[
        "📄 Sin filtros (tradicional)",
        "🎛️ Con filtros dinámicos (slicers interactivos)"
    ],
    index=1,
    disabled=not has_data
)

generar_con_slicers = modo.startswith("🎛️") if has_data else False

# Si elige con slicers, permitir seleccionar columnas para filtrar
slicer_columns = []
if generar_con_slicers and has_data:
    st.info("ℹ️ Los slicers permitirán filtrar TODA la información del informe de forma interactiva")

    # Detectar automáticamente columnas no-pregunta (potenciales filtros)
    columnas_disponibles_para_filtros = []
    for col in df.columns:
        # Excluir preguntas, general y observaciones
        if col in columnas_seleccionadas or col == nombre_columna_general or col in columnas_observaciones:
            continue
        # Solo columnas categóricas con pocos valores únicos
        if pd.api.types.is_numeric_dtype(df[col]):
            continue
        if df[col].nunique() > 50:
            continue
        columnas_disponibles_para_filtros.append(col)

    if columnas_disponibles_para_filtros:
        slicer_columns = st.multiselect(
            "🎚️ Selecciona columnas para usar como filtros:",
            options=columnas_disponibles_para_filtros,
            default=columnas_disponibles_para_filtros[:2] if len(columnas_disponibles_para_filtros) >= 2 else columnas_disponibles_para_filtros,
            help="Ejemplo: Oficina, Departamento, Género, etc. Estas columnas aparecerán como filtros interactivos"
        )
    else:
        st.warning("⚠️ No se encontraron columnas para usar como filtros. Todas las columnas son preguntas o tienen demasiados valores únicos.")
        generar_con_slicers = False

# --- 5. GENERAR INFORME ---
st.markdown('<div class="section-title">5️⃣ Generar informe</div>', unsafe_allow_html=True)

if st.button("🚀 Generar Informe", type="primary", disabled=not has_data):
    if not columnas_seleccionadas:
        st.error("❌ Selecciona al menos una columna de pregunta")
    else:
            try:
                with st.spinner("⏳ Generando informe..."):
                    # Usar siempre el generador prueba (que funciona)
                    from pathlib import Path
                    ruta_script = Path(PROJECT_ROOT) / "Script de los formatos" / "Generararchivoexcel_prueba.py"
                    if not ruta_script.is_file():
                        st.error(f"❌ No se encontró el script: {ruta_script}")
                    else:
                        # Cargar módulo
                        spec = importlib.util.spec_from_file_location("modulo_base", str(ruta_script))
                        modulo = importlib.util.module_from_spec(spec)
                        spec.loader.exec_module(modulo)
                        
                        if hasattr(modulo, "excel_exportar"):
                            # Generar archivo usando ExportParams
                            from tools.generator_contract import ExportParams
                            import os
                            
                            # Obtener ruta absoluta donde se guardará el archivo
                            ruta_salida = os.path.abspath(f"{nombre_archivo}.xlsx")
                            
                            num_total_questions = len(columnas_seleccionadas)
                            st.info(f"📊 Generando informe con {num_total_questions} preguntas")
                            
                            # Advertir si >25 preguntas y pidió slicers
                            if generar_con_slicers and num_total_questions > 25:
                                st.warning(
                                    f"⚠️ El dataset tiene {num_total_questions} preguntas — el límite para slicers automáticos es 25 preguntas.\n\n"
                                    "**El informe se generará SIN slicers.**\n\n"
                                    "**Opciones:**\n"
                                    "- Usa filtros normales de Excel (toma 30 segundos agregarlos manualmente)\n"
                                    "- Divide tu encuesta en grupos de ≤25 preguntas y genera múltiples informes\n"
                                    "- Genera sin el modo 'Con filtros dinámicos'"
                                )
                            
                            # 🔧 SANITIZAR NOMBRES DE COLUMNAS (quitar caracteres especiales)
                            # Esto es CRÍTICO para que los slicers funcionen
                            import re
                            column_mapping = {}
                            sanitized_columns = []
                            for col in df.columns:
                                # Quitar caracteres especiales: : - / \ etc.
                                sanitized = re.sub(r'[^a-zA-Z0-9_\sáéíóúÁÉÍÓÚñÑ]', '', col)  
                                sanitized = re.sub(r'\s+', '_', sanitized)  # Espacios → _
                                sanitized = sanitized.strip('_')  # Quitar _ inicial/final
                                # Evitar duplicados
                                if sanitized in sanitized_columns:
                                    counter = 2
                                    while f"{sanitized}_{counter}" in sanitized_columns:
                                        counter += 1
                                    sanitized = f"{sanitized}_{counter}"
                                column_mapping[col] = sanitized
                                sanitized_columns.append(sanitized)
                            
                            # Crear DataFrame con columnas sanitizadas
                            df_sanitized = df.copy()
                            df_sanitized.columns = sanitized_columns
                            
                            # Actualizar listas de columnas
                            columnas_seleccionadas_sanitized = [column_mapping[c] for c in columnas_seleccionadas]
                            columnas_observaciones_sanitized = [column_mapping[c] for c in columnas_observaciones]
                            nombre_columna_general_sanitized = column_mapping.get(nombre_columna_general, nombre_columna_general)
                            slicer_columns_sanitized = [column_mapping[c] for c in slicer_columns] if slicer_columns else []
                            
                            # Mostrar columnas que cambiaron
                            columnas_cambiadas = {orig: san for orig, san in column_mapping.items() if orig != san}
                            if columnas_cambiadas and generar_con_slicers:
                                st.info(f"🔧 Sanitizadas {len(columnas_cambiadas)} columnas con caracteres especiales para permitir slicers")
                            
                            # Crear objeto de parámetros CON COLUMNAS SANITIZADAS
                            params = ExportParams(
                                data=df_sanitized,
                                output_path=nombre_archivo,
                                meta={
                                    'numerodepoblacion': numerodepoblacion,
                                    'preguntas': columnas_seleccionadas_sanitized,
                                    'comentarios': columnas_observaciones_sanitized,
                                    'general': nombre_columna_general_sanitized,
                                    'oficina': oficina_nombre,
                                    'proceso': proceso_nombre,
                                    'periodo': periodo,
                                    'tipos_grafica': {}
                                },
                                options={}
                            )
                            
                            # Llamar al generador
                            modulo.excel_exportar(params)
                            
                            # ESPERAR a que el archivo se libere completamente
                            import time
                            st.info("⏳ Esperando que el archivo se libere completamente...")
                            time.sleep(5)  # Esperar 5 segundos para que xlsxwriter libere el archivo
                            
                            # Verificar que el archivo existe y está accesible
                            if not os.path.exists(ruta_salida):
                                st.error(f"❌ El archivo no se generó: {ruta_salida}")
                                st.stop()
                            
                            # Si se pidieron slicers, decidir si intentar inyectarlos
                            if generar_con_slicers and slicer_columns_sanitized:
                                # LÍMITE BASADO EN TESTING EXHAUSTIVO:
                                # Tests confirmaron que funciona hasta 27 preguntas (~34 gráficos)
                                # cuando NO hay [trash]/. Usamos 25 como límite conservador.
                                MAX_QUESTIONS_FOR_SLICERS = 25

                                num_rows = len(df_sanitized)
                                num_questions = len(columnas_seleccionadas_sanitized)

                                # SIEMPRE limpiar [trash]/ antes de inyectar
                                # (xlsxwriter puede generar [trash]/ aleatoriamente)
                                chart_count = 0
                                had_trash = False
                                try:
                                    import zipfile
                                    with zipfile.ZipFile(ruta_salida) as zchk:
                                        trash_entries = [n for n in zchk.namelist() if n.startswith('[trash]/')]
                                        had_trash = len(trash_entries) > 0
                                        chart_files = [n for n in zchk.namelist() if n.startswith('xl/charts/')]
                                        chart_count = len(chart_files)
                                    
                                    # Limpiar [trash]/ si existe
                                    if had_trash:
                                        st.info(f"🧹 Limpiando {len(trash_entries)} archivos corruptos [trash]/...")
                                        from tools.slicer_injector import clean_xlsx_corrupted_files, repair_with_openpyxl
                                        if clean_xlsx_corrupted_files(ruta_salida):
                                            st.success("✓ Archivo limpiado")
                                            # Reparar con openpyxl
                                            if repair_with_openpyxl(ruta_salida):
                                                st.success("✓ Archivo reparado")
                                        else:
                                            st.warning("⚠️ No se pudo limpiar completamente")
                                except Exception as e:
                                    st.warning(f"⚠️ Error al limpiar: {e}")
                                    chart_count = 0

                                # Registrar telemetría ligera (append JSONL)
                                try:
                                    import json
                                    from pathlib import Path
                                    logs_dir = PROJECT_ROOT / 'logs'
                                    logs_dir.mkdir(parents=True, exist_ok=True)
                                    telemetry_path = logs_dir / 'slicer_telemetry.jsonl'

                                    # Decidir si intentar inyectar
                                    # SIEMPRE intentar si el usuario lo pidió
                                    will_attempt = True
                                    reason_skipped = None

                                    telemetry = {
                                        'timestamp': datetime.now(timezone.utc).isoformat() + 'Z',
                                        'oficina': oficina_nombre,
                                        'num_rows': int(num_rows),
                                        'num_questions': int(num_questions),
                                        'chart_count': int(chart_count),
                                        'file_size_bytes': int(os.path.getsize(ruta_salida)) if os.path.exists(ruta_salida) else 0,
                                        'slicers_requested': True,
                                        'slicers_attempted': bool(will_attempt),
                                        'had_trash': bool(had_trash),
                                        'reason_skipped': reason_skipped
                                    }

                                    with open(telemetry_path, 'a', encoding='utf-8') as tf:
                                        tf.write(json.dumps(telemetry, ensure_ascii=False) + '\n')
                                except Exception:
                                    pass

                                # Intentar inyectar si corresponde
                                if will_attempt:
                                    try:
                                        from agregar_pivot_slicers import agregar_pivot_dinamico

                                        st.warning("⚠️ IMPORTANTE: Cierra Excel si tienes el archivo abierto")
                                        st.info("🎛️ Agregando PivotTable + Slicers interactivos...")

                                        success = agregar_pivot_dinamico(
                                            ruta_archivo=ruta_salida,
                                            columnas_slicer=slicer_columns_sanitized,
                                            columna_valores=nombre_columna_general_sanitized
                                        )

                                        if success:
                                            st.success(f"✅ Slicers agregados - ahora filtran toda la hoja T+G")
                                        else:
                                            st.warning(f"⚠️ No se pudieron agregar slicers")
                                            st.info("El informe se generó pero sin slicers")

                                    except Exception as e:
                                        error_str = str(e)
                                        if "está usando el archivo" in error_str or "abierto en estos momentos" in error_str:
                                            st.error("❌ No se puede modificar el archivo - Excel lo tiene abierto")
                                            st.info("💡 Cierra Excel completamente y vuelve a generar el informe")
                                        else:
                                            st.warning(f"⚠️ Error agregando slicers: {e}")
                                        st.info("El informe se generó pero sin slicers")
                            
                            # Mostrar éxito
                            if os.path.exists(ruta_salida):
                                st.success(f"✅ Informe generado exitosamente: {ruta_salida}")
                                
                                # Botón de descarga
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

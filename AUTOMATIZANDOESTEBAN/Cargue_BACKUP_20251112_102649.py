import streamlit as st
import pandas as pd
import importlib.util
import tempfile
import sys
import os
import ast
import json
import io
import shutil
import platform
import datetime
import json

# Make sure the repository root (this file's directory) is on sys.path so
# imports like `from tools...` work when Streamlit changes the current
# working directory. This keeps imports robust when launching the app from
# different locations or from the Streamlit runner.
try:
    _HERE = os.path.dirname(os.path.abspath(__file__))
    if _HERE and _HERE not in sys.path:
        sys.path.insert(0, _HERE)
except Exception:
    pass


def validar_plantilla_minima(path):
    """Valida de forma mínima que la plantilla contiene:
    - hoja 'Digitación'
    - hoja 'T+G'
    - una tabla llamada 'TB' en la hoja 'Digitación'
    Devuelve (bool, mensaje).
    """
    try:
        from openpyxl import load_workbook
    except Exception:
        return (False, "openpyxl no está instalado; la validación automática no está disponible.")
    try:
        wb = load_workbook(path)
    except Exception as e:
        return (False, f"No se pudo abrir la plantilla: {e}")
    if 'Digitación' not in wb.sheetnames:
        return (False, "Falta la hoja 'Digitación' en la plantilla.")
    if 'T+G' not in wb.sheetnames:
        return (False, "Falta la hoja 'T+G' en la plantilla.")
    ws = wb['Digitación']
    tables = getattr(ws, 'tables', {})
    if 'TB' not in tables:
        return (False, "La hoja 'Digitación' no contiene una tabla llamada 'TB'.")
    return (True, "Plantilla mínima válida: contiene 'Digitación' con tabla 'TB' y hoja 'T+G'.")


from tools.runtime_helpers import escribir_log_ejecucion, probe_xlwings_available

def probe_xlwings_available(timeout_seconds: int = 5) -> bool:
    """Prueba no destructiva para verificar si xlwings + Excel están disponibles en el equipo.
    Devuelve True si se puede instanciar una aplicación Excel y cerrarla inmediatamente.
    Atrapa y devuelve False en cualquier excepción.
    """
    try:
        # Import dinámico para evitar importar xlwings en entornos no Windows
        import importlib
        xw_spec = importlib.util.find_spec('xlwings')
        if xw_spec is None:
            return False
        import xlwings as xw
        # Intentar levantar una instancia mínima y cerrarla
        app = None
        try:
            app = xw.App(visible=False)
            # dar un pequeño tiempo para que la app inicie (no bloqueante)
            # No hacemos operaciones adicionales; sólo queremos comprobar disponibilidad
            app.api.DisplayAlerts = False
            return True
        finally:
            try:
                if app is not None:
                    app.kill()
            except Exception:
                try:
                    if app is not None:
                        app.quit()
                except Exception:
                    pass
    except Exception:
        return False
from tools.column_sanitizer import ensure_columns
from tools.generator_adapter import wrap_legacy_generator
from tools.generator_contract import ExportParams

# Diccionario de oficinas vinculado a un único script común y procesos asociados
diccionario_oficinas = {
    "Dirección de Tecnología Informática y Comunicaciones": {
        "script": "Generararchivoexcel_mantenimiento_tic_trimestre",
        "procesos": ["Sistemas de Información desarrollo, mantenimiento y soporte a usuarios"]
    },
    "Operaciones Tic": {
        "script": "Generararchivoexcel_mantenimiento_tic_CSU",
        "procesos": ["Soporte de Servicios TIC"]
    },
    "Dirección de servicios Administrativos": {
        "script": "Generararchivoexcel_mantenimientoDSA",
        "procesos": ["Mantenimiento DSA"]
    },
    "Admisiones": {
        "script": "Generararchivoexcel_admisiones_posgrado",
        "procesos": ["Satisfacción con respecto al servicio recibido durante el proceso de admisión a posgrado"]
    },
    "Financiamiento Empresarial": {
        "script": "Generararchivoexcel_Financiamiento_Empresarial",
        "procesos": ["Servicio prestado en facturación a través de distintas plataformas"]
    },
    "Dirección Financiera": {
        "script": "Generararchivoexcel_registro_provedores",
        "procesos": ["Registro de Proveedores"]
    },
    "Sección de Compras": {
        "script": "Generararchivoexcel_Adquisicion_bienes",
        "procesos": ["Adquisición de bienes"]
    },
    "Laboratorio de Geotecnia y Materiales de Construcción": {
        "script": "Generararchivoexcel_laboratorio_geotecnia",
        "procesos": ["Servicios del Laboratorio de Geotecnia y Materiales de Construcción"]
    },
    "Departamento de Registro": {
        "script": "Generararchivoexcel_coordinadores",
        "procesos": ["Informe de calidad coordinadores de Pregrado"]
    },
    "Departamenro de Ingeniería Mecánica": {
        "script": "Generararchivoexcel_laboratori_cimm",
        "procesos": ["CIMM"]
    },
    "Tesorería": {
        "script": "Generararchivoexcel_Tesoreria",
        "procesos": ["Recaudo Web - Zona Pago", "Recaudo Web - Place to Pay", "Presencial Caja"]
    },
    "Oficina de Registro": {
        "script": "Generararchivoexcel_oficinaregistro_grado",
        "procesos": ["Trámite de Grado"]
    },
    "Oficina de Planeación": {
        "script": "Generararchivoexcel_planeacion",
        "procesos": ["Satisfación de estadisticas institucionales"]
    },
    "Dirección de Gestión y Relaciones Internacionales": {
        "script": "Generararchivoexcel_movilidad_entrante",
        "procesos": ["Movilidad Estudiantil Internacional Entrante No 1","Movilidad Estudiantil Internacional Entrante No 2","Gestión de la Movilidad Estudiantil Internacional (saliente)"]
    },
    "Prueba": {
        "script": "Generararchivoexcel_prueba",
        "procesos": ["Prueba grafica"]
    },
    "Almacen": {
        "script": "Generararchivoexcel_Almacen",
        "procesos": ["Entrega de Insumos y Compras Directas - Entrega de Activos"]
    },
    "Sección de Servicios Generales": {
        "script": "Generararchivoexcel_servicio_transporte_seguridad_Aseo",
        "procesos": ["Servicio de transporte","Seguridad en Uninorte","Servicios de Aseo"]
    },
    "Registro": {
        "script": "Generararchivoexcel_certificaciones",
        "procesos": ["Certificaciones académicas por vía Web"]
    },
    "OFE": {
        "script": "Generararchivoexcel_OFE",
        "procesos": ["Servicio OFE"]
    }
}

# Cargar/guardar oficinas en archivo JSON para persistir entre reinicios
CONFIG_DIR = "config"
OFICINAS_JSON = os.path.join(CONFIG_DIR, "oficinas.json")
try:
    if os.path.exists(OFICINAS_JSON):
        with open(OFICINAS_JSON, "r", encoding="utf-8") as f:
            diccionario_oficinas = json.load(f)
    else:
        os.makedirs(CONFIG_DIR, exist_ok=True)
        with open(OFICINAS_JSON, "w", encoding="utf-8") as f:
            json.dump(diccionario_oficinas, f, ensure_ascii=False, indent=2)
except Exception as e:
    st.warning(f"No se pudo cargar/guardar oficinas.json: {e}")

# Persistir y permitir actualizar dinámicamente el diccionario de oficinas
if "diccionario_oficinas" not in st.session_state:
    st.session_state["diccionario_oficinas"] = diccionario_oficinas

# Usar el diccionario desde session_state a partir de aquí
diccionario_oficinas = st.session_state["diccionario_oficinas"]

st.set_page_config(page_title="Generador de Informes OFE", page_icon="�", layout="wide")

# --- Estilos personalizados ---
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
    .footer {
        text-align: center;
        font-size: 13px;
        color: #999;
        margin-top: 30px;
    }
    </style>
""", unsafe_allow_html=True)
st.markdown('<div class="main-title">📊 Generador de Informes de Calidad</div>', unsafe_allow_html=True)

# --- Sección: Carga del archivo ---
st.markdown('<div class="section-title">1️⃣ Subir archivo Excel</div>', unsafe_allow_html=True)
archivo_excel = st.file_uploader("Cargar archivo .xlsx", type=["xlsx"])
 
if archivo_excel:
    st.session_state["archivo_excel"] = archivo_excel
if "archivo_excel" in st.session_state and archivo_excel is None:
    archivo_excel = st.session_state["archivo_excel"]

if archivo_excel is not None:
    try:
        # Leer provisionalmente sin forzar header: el usuario podrá indicar la fila de encabezado
        df_raw = pd.read_excel(archivo_excel, header=None)
        # Por defecto, interpretar primera fila como encabezado
        df = pd.read_excel(archivo_excel)
        st.session_state["df_encuesta"] = df
        st.session_state["df_raw_no_header"] = df_raw
    except Exception as e:
        st.error(f"❌ Error al leer el archivo: {e}")
elif "df_encuesta" in st.session_state:
    df = st.session_state["df_encuesta"]
# Variables para almacenar selecciones
# No resetear df a vacío; conservar el DataFrame cargado si existe
if 'df_encuesta' in st.session_state:
    df = st.session_state['df_encuesta']
else:
    df = pd.DataFrame()

columnas_seleccionadas = []
columnas_pregunta_detectadas = []
columnas_observaciones_detectadas = []
nombre_columna_general = ""
ruta_archivo_generado = None

# --- Sección: Configuración ---
# --- Sección: Configuración ---
st.markdown('<div class="section-title">2️⃣ Seleccionar oficina y parámetros</div>', unsafe_allow_html=True)

# UI para agregar una nueva oficina dinámicamente
with st.expander("➕ Agregar nueva oficina", expanded=False):
    nueva_oficina_nombre = st.text_input("Nombre de la nueva oficina", key="nueva_oficina_nombre")
    # Listar scripts disponibles en la carpeta de formatos
    try:
        scripts_disponibles = []
        for f in os.listdir("Script de los formatos"):
            if f.endswith(".py") and not f.startswith("__"):
                scripts_disponibles.append(os.path.splitext(f)[0])
        scripts_disponibles.sort()
    except Exception:
        scripts_disponibles = []

    nueva_oficina_script = st.selectbox(
        "Script asociado",
        options=(scripts_disponibles if scripts_disponibles else [""]),
        help="Selecciona el script que generará el informe para esta oficina",
        key="nueva_oficina_script"
    )
    # Opción para crear un script nuevo desde plantilla
    st.caption("¿No encuentras el script? Crea uno nuevo desde la plantilla 'Generararchivoexcel_prueba'.")
    nuevo_script_nombre = st.text_input("Crear nuevo script (sin .py)", key="nuevo_script_nombre")
    if st.button("Crear script desde plantilla", key="btn_crear_script"):
        if not nuevo_script_nombre:
            st.warning("Ingresa el nombre del nuevo script.")
        else:
            src = os.path.join("Script de los formatos", "Generararchivoexcel_prueba.py")
            dst = os.path.join("Script de los formatos", f"{nuevo_script_nombre}.py")
            if not os.path.exists(src):
                st.error("No se encontró la plantilla 'Generararchivoexcel_prueba.py'.")
            elif os.path.exists(dst):
                st.warning("Ya existe un script con ese nombre.")
            else:
                try:
                    with open(src, "r", encoding="utf-8") as f:
                        contenido = f.read()
                    with open(dst, "w", encoding="utf-8") as f:
                        f.write(contenido)
                    st.success(f"Script '{nuevo_script_nombre}.py' creado correctamente.")
                    # Actualizar selección al nuevo script
                    st.session_state["nueva_oficina_script"] = nuevo_script_nombre
                except Exception as e:
                    st.error(f"No se pudo crear el script: {e}")
    nueva_oficina_procesos_texto = st.text_area(
        "Procesos (uno por línea)",
        help="Ejemplos:\n- Trámite de Grado\n- Atención al Usuario\n- Soporte de Servicios",
        key="nueva_oficina_procesos"
    )
    if st.button("Agregar oficina", key="btn_agregar_oficina"):
        procesos_lista = [p.strip() for p in nueva_oficina_procesos_texto.splitlines() if p.strip()]
        if not nueva_oficina_nombre:
            st.warning("Ingresa el nombre de la nueva oficina.")
        elif not nueva_oficina_script:
            st.warning("Selecciona el script asociado.")
        elif not procesos_lista:
            st.warning("Ingresa al menos un proceso (uno por línea).")
        elif nueva_oficina_nombre in diccionario_oficinas:
            st.error("Ya existe una oficina con ese nombre.")
        else:
            st.session_state["diccionario_oficinas"][nueva_oficina_nombre] = {
                "script": nueva_oficina_script,
                "procesos": procesos_lista,
            }
            st.session_state["oficina_seleccionada"] = nueva_oficina_nombre
            st.success(f"Oficina '{nueva_oficina_nombre}' agregada correctamente.")
            # Guardar en JSON para persistir
            try:
                with open(OFICINAS_JSON, "w", encoding="utf-8") as f:
                    json.dump(st.session_state["diccionario_oficinas"], f, ensure_ascii=False, indent=2)
            except Exception as e:
                st.warning(f"No se pudo guardar oficinas.json: {e}")

# Selección de oficina usando el diccionario actualizado
oficinas_keys = list(diccionario_oficinas.keys())
if not oficinas_keys:
    st.error("No hay oficinas configuradas. Agrega una nueva oficina para continuar.")
    st.stop()

oficina_por_defecto = st.session_state.get("oficina_seleccionada", oficinas_keys[0])
if oficina_por_defecto not in oficinas_keys:
    oficina_por_defecto = oficinas_keys[0]

oficina_seleccionada = st.selectbox(
    "🏢 Selecciona la oficina",
    options=oficinas_keys,
    index=oficinas_keys.index(oficina_por_defecto)
)
st.session_state["oficina_seleccionada"] = oficina_seleccionada
procesos_disponibles = diccionario_oficinas[oficina_seleccionada]["procesos"]
if not procesos_disponibles:
    st.warning("Esta oficina no tiene procesos configurados aún. Agréguelos desde el panel 'Agregar nueva oficina'.")
    procesos_disponibles = ["(Sin procesos definidos)"]

valor_guardado = st.session_state.get("proceso_seleccionado", procesos_disponibles[0])
if valor_guardado not in procesos_disponibles:
    valor_guardado = procesos_disponibles[0]

proceso_seleccionado = st.selectbox(
    "🧪 Selecciona el proceso asociado",
    options=procesos_disponibles,
    index=procesos_disponibles.index(valor_guardado)
)
st.session_state["proceso_seleccionado"] = proceso_seleccionado
nombre_archivo = st.text_input("📝 Nombre del archivo de salida (sin extensión)", value="exportado")
numerodepoblacion = st.number_input("👥 Número de población", min_value=1, step=1)

# --- Selección de periodo ---
periodo_unico  = st.text_input("📝 Escribir periodo en que se relizo la encuesta", value="Periodo")

# --- Segmentación ---
st.markdown('<div class="section-title">🎯 Segmentación = filtros/slicers en un único informe (Opcional)</div>', unsafe_allow_html=True)

# Opciones: único informe o informe con filtros dinámicos (slicers) en la misma hoja T+G
opcion_segmentacion = st.radio(
    "Selecciona cómo deseas trabajar con los datos:",
    options=[
        "Informe único sin filtros (estándar)",
        "Informe único CON FILTROS DINÁMICOS (slicers en la hoja T+G)"
    ],
    index=0,
    help="Selecciona 'CON FILTROS DINÁMICOS' si quieres que el informe incluya segmentaciones (slicers) en la misma hoja T+G para filtrar los datos en un único archivo."
)

# Si elige la segunda opción, habilitamos el intento de crear/usar slicers en la plantilla
habilitar_filtros_dinamicos = opcion_segmentacion.startswith("Informe único CON FILTROS")
habilitar_segmentacion = False  # no generamos múltiples archivos por segmento; 'segmentación' significa slicers en un único archivo

columnas_segmentacion = []  # antiguamente generaba múltiples archivos; se mantiene vacío porque ahora segmentación = slicers

# --- Vista previa del archivo cargado ---
if archivo_excel is not None:
    df = pd.read_excel(archivo_excel)
    st.success("✅ Archivo cargado exitosamente")
    #st.dataframe(df.head(), use_container_width=True)

    # --- Nueva UI: fila de encabezado / detección automática ---
    st.markdown('<div class="section-title">🔢 Detectar fila de encabezado y mapear columnas</div>', unsafe_allow_html=True)
    header_row = st.number_input("Fila que contiene los nombres de columnas (1 = primera fila)", min_value=1, value=1, step=1)
    if st.button("🔍 Detectar fila de encabezado automáticamente"):
        # Heurística simple: buscar fila entre 0..9 con más valores no nulos y más strings
        df_raw = st.session_state.get("df_raw_no_header")
        detected = 0
        best_score = -1
        if df_raw is not None:
            maxcheck = min(10, df_raw.shape[0])
            for r in range(maxcheck):
                row = df_raw.iloc[r].astype(str).replace('nan', '').replace('None','')
                non_empty = row.apply(lambda x: bool(str(x).strip())).sum()
                uniques = len([v for v in row if str(v).strip()])
                score = non_empty + uniques
                if score > best_score:
                    best_score = score
                    detected = r + 1
        if detected:
            header_row = detected
            st.success(f"Fila detectada como encabezado: {header_row}")
            # Volver a leer con ese header
            try:
                df = pd.read_excel(archivo_excel, header=header_row-1)
                st.session_state["df_encuesta"] = df
            except Exception as e:
                st.warning(f"No se pudo leer usando la fila detectada: {e}")
        else:
            st.info("No se detectó automáticamente una fila de encabezado clara. Ajusta manualmente.")

    # Permitir al usuario forzar la lectura con la fila de encabezado elegida
    if st.button("🔁 Aplicar fila de encabezado seleccionada"):
        try:
            df = pd.read_excel(archivo_excel, header=header_row-1)
            st.session_state["df_encuesta"] = df
            st.success(f"Usando fila {header_row} como encabezado")
        except Exception as e:
            st.error(f"No se pudo leer el archivo con la fila indicada: {e}")

    #Oficina con filtros
    oficina_filtros=["Almacen","Prueba","Sección de Servicios Generales","Registro"]
    proceso_filtros=["Entrega de Insumos y Compras Directas - Entrega de Activos","Prueba grafica","Servicio de transporte","Seguridad en Uninorte","Servicios de Aseo","Certificaciones académicas por vía Web"]
   
    if oficina_seleccionada in oficina_filtros and proceso_seleccionado in proceso_filtros:
        st.markdown('<div class="section-title">🔍 Filtros específicos para prueba</div>', unsafe_allow_html=True)

        if archivo_excel is not None and not df.empty:
            columnas_filtrar = st.sidebar.multiselect("Selecciona las columnas para aplicar filtros:", options=df.columns.tolist())

            for columna in columnas_filtrar:
                valores_unicos = df[columna].dropna().unique().tolist()
                valores_seleccionados = st.sidebar.multiselect(f"Selecciona los valores para '{columna}':", options=valores_unicos)

                if valores_seleccionados:
                    df = df[df[columna].isin(valores_seleccionados)]

            st.sidebar.success(f"✅ Registros filtrados: {len(df)}")
            st.dataframe(df, use_container_width=True)

        else:
            st.sidebar.warning("⚠️ Sube un archivo Excel para aplicar los filtros.")
    else:   
        st.dataframe(df, use_container_width=True)
    columnas_todo_no_aplica = [col for col in df.columns if (df[col] == "No Aplica").all()]
    # --- Detectar columnas de preguntas automáticamente ---
    posibles_valores = {"1", "2", "3", "4", "5", "No Aplica"}
    for col in df.columns:
        valores = set(df[col].dropna().astype(str).unique())
        contiene_valores = valores.issubset(posibles_valores) or len(valores.intersection(posibles_valores)) >= 3
        es_general = "general" in col.lower()
        es_numero = "numero" in col.lower()
        if contiene_valores and not es_general and not es_numero and not df[col].isna().all():
            columnas_pregunta_detectadas.append(col)
        elif "general" in col.lower():
            nombre_columna_general = col
    columnas_pregunta_detectadas=[x for x in columnas_pregunta_detectadas if x not in columnas_todo_no_aplica]
    st.markdown('<div class="section-title">🧮 Columnas detectadas como preguntas</div>', unsafe_allow_html=True)
    st.info(f"Preguntas detectadas automáticamente (Sin incluir la pregunta de satisfacción general ): {columnas_pregunta_detectadas}")
    columnas_seleccionadas = st.multiselect("🧾 Selecciona columnas adicionales (opcional)", options=df.columns.tolist(), default=columnas_pregunta_detectadas)

    # --- Detectar columnas de observaciones ---
    palabras_clave_obs = ["comentario", "sugerencia", "observacion"]
    for col in df.columns:
        if any(palabra in col.lower() for palabra in palabras_clave_obs):
            columnas_observaciones_detectadas.append(col)

    st.markdown('<div class="section-title">📝 Columnas de comentarios u observaciones</div>', unsafe_allow_html=True)
    columnas_observaciones = st.multiselect("✏️ Selecciona columnas de observación", options=df.columns.tolist(), default=columnas_observaciones_detectadas)

    #st.markdown(f"**📌 Columna general detectada:** `{nombre_columna_general}`")
    # Asegurar que el valor por defecto pasado a multiselect sea una lista y exista en las opciones
    opciones_cols = df.columns.tolist() if not df.empty else []
    default_general = [nombre_columna_general] if nombre_columna_general in opciones_cols else []
    seleccion_general = st.multiselect(
        "📌 Selecciona la columna general (opcional)",
        options=opciones_cols,
        default=default_general
    )
    # Si el usuario selecciona al menos una columna, tomar la primera; si no, dejar cadena vacía
    nombre_columna_general = seleccion_general[0] if seleccion_general else ""

    # Nueva UI: selección de columnas que actuarán como filtros/slicers en T+G
    st.markdown('<div class="section-title">🎛️ Columnas a usar como filtros (slicers) en T+G</div>', unsafe_allow_html=True)
    columnas_para_filtros = st.multiselect("Selecciona las columnas que deseas usar como filtros/slicers:", options=df.columns.tolist(), help="Estas columnas serán las que el usuario podrá filtrar en el informe. Si eliges 'Con filtros', la app intentará usar la plantilla y xlwings para preservar slicers.")

    # Permitir subir/ligar plantilla por oficina
    st.markdown('<div class="section-title">📁 Plantilla (opcional)</div>', unsafe_allow_html=True)
    plantilla_file = st.file_uploader("Subir plantilla .xlsx/.xlsm (si ya existe una plantilla con slicers para esta oficina)", type=["xlsx","xlsm"], key=f"uploader_plantilla_{oficina_seleccionada}")
    if plantilla_file is not None:
        plantillas_dir = os.path.join(os.getcwd(), "plantillas")
        os.makedirs(plantillas_dir, exist_ok=True)
        # Save uploaded file using its extension; also keep a canonical mi_template.xlsm if user uploaded an xlsm
        filename = plantilla_file.name
        _, ext = os.path.splitext(filename)
        ext = ext.lower() if ext else '.xlsx'
        oficina_dest = os.path.join(plantillas_dir, f"{oficina_seleccionada}{ext}")
        with open(oficina_dest, "wb") as f:
            f.write(plantilla_file.getbuffer())
        st.success(f"Plantilla subida y guardada como: {oficina_dest}")
        plantilla_path = oficina_dest
        # If the user uploaded a macro-enabled workbook, also copy it to the canonical mi_template.xlsm
        if ext == '.xlsm':
            mi_template = os.path.join(plantillas_dir, 'mi_template.xlsm')
            try:
                shutil.copyfile(oficina_dest, mi_template)
                st.info(f"También se guardó como plantilla global: {mi_template}")
            except Exception:
                pass
    else:
        plantilla_path = os.path.join(os.getcwd(), "plantillas", f"{oficina_seleccionada}.xlsx")
        if os.path.exists(plantilla_path):
            st.info(f"Se encontró plantilla para la oficina: {plantilla_path}")
        # Si la plantilla existe (o fue subida), intentar arreglarla automáticamente si falta la tabla 'TB'.
        try:
            from tools.template_fixers import ensure_table_TB
            method, ok_msg, detail = ensure_table_TB(plantilla_path)
            # ensure_table_TB returns (method, success_bool, message) but some callers used different naming
            # Normalize
            # If method is None, nothing was done
            if method is not None:
                # If success message returned in ok_msg as bool, swap
                if isinstance(ok_msg, bool):
                    success = ok_msg
                    message = detail
                else:
                    success = bool(ok_msg)
                    message = detail
                if success:
                    st.success(f"Plantilla procesada ({method}): {message}")
                else:
                    st.warning(f"Plantilla procesada ({method}) con advertencia: {message}")
        except Exception:
            # No interrumpimos la app si el fixer falla
            pass
        # Botones rápidos para asegurar que el equipo tiene xlwings y para preparar la plantilla usando Excel
        try:
            import sys, subprocess
            col1, col2 = st.columns([1,1])
            with col1:
                if st.button("🔧 Instalar xlwings (si falta) "):
                    try:
                        st.info("Instalando xlwings... esto puede tardar unos minutos.")
                        res = subprocess.run([sys.executable, '-m', 'pip', 'install', 'xlwings'], check=False, capture_output=True, text=True)
                        if res.returncode == 0:
                            st.success("xlwings instalado correctamente. Reinicia la app si es necesario.")
                        else:
                            st.error(f"No se pudo instalar xlwings: {res.stderr[:400]}")
                    except Exception as e:
                        st.error(f"Error al ejecutar la instalación: {e}")
            with col2:
                if st.button("🧰 Preparar plantilla con Excel ahora (Windows)"):
                    try:
                        from tools.template_fixers import ensure_table_TB
                        method2, ok2, msg2 = ensure_table_TB(plantilla_path, prefer_xlwings=True)
                        # normalize
                        success2 = bool(ok2) if not isinstance(ok2, bool) else ok2
                        if success2:
                            st.success(f"Preparación con {method2}: {msg2}")
                            st.session_state['preserve_slicers'] = True
                        else:
                            st.error(f"Preparación con {method2} falló: {msg2}")
                    except Exception as e:
                        st.error(f"Error preparando plantilla con Excel: {e}")
        except Exception:
            # No interrumpimos la app si el fixer falla
            pass
        # Mostrar controles relacionados con la plantilla: descarga, checklist y preserve checkbox
        # Botón para descargar plantilla base si existe
        plantilla_base = os.path.join(os.getcwd(), 'plantillas', 'mi_template.xlsx')
        if os.path.exists(plantilla_base):
            try:
                with open(plantilla_base, 'rb') as _f:
                    plantilla_bytes = _f.read()
                st.download_button("⬇️ Descargar plantilla base (editar en Excel)", data=plantilla_bytes, file_name='mi_template.xlsx')
            except Exception:
                pass

        # Descargable: checklist práctico para preparar plantilla (texto)
        plantilla_exists = os.path.exists(plantilla_path)
        default_preserve = plantilla_exists
        checklist_text = (
            "Pasos para preparar la plantilla para preservación de pivots/slicers:\n"
            "1) Abrir plantillas/mi_template.xlsx en Microsoft Excel.\n"
            "2) En la hoja 'Digitación' seleccionar datos y convertir en 'Tabla'. Establecer el nombre de la tabla como 'TB'.\n"
            "3) En la hoja 'T+G' insertar PivotTables usando la tabla 'TB' como origen.\n"
            "4) Insertar Segmentaciones (Slicers) en T+G y vincularlos a los PivotTables.\n"
            "5) Guardar el archivo como plantillas/{Oficina}.xlsx y volver a la app.\n"
        )
        try:
            st.download_button("📋 Descargar checklist de preparación (TXT)", data=checklist_text, file_name='plantilla_checklist.txt')
        except Exception:
            pass

        # Casilla única para solicitar preservación (solo mostramos una vez)
        # Persistimos la elección en session_state para que sobreviva a reruns
        default_preserve_session = st.session_state.get('preserve_slicers', default_preserve)
        preserve_slicers = st.checkbox(
            "Usar plantilla + Excel para conservar pivots/segmentaciones (Windows sólo) — marcar sólo si tienes plantilla preparada",
            value=default_preserve_session,
            help=("Marca solo si estás en Windows y tienes Microsoft Excel instalado y una plantilla preparada. "
                  "La plantilla debe contener una tabla llamada 'TB' en la hoja 'Digitación' y los PivotTables/Segmentaciones "
                  "deben estar configurados en la hoja 'T+G'. Si no cumples estos requisitos o no estás en Windows, deja la casilla sin marcar")
        )
        st.session_state['preserve_slicers'] = bool(preserve_slicers)

        # Mostrar resultado de validación si la plantilla existe
        if plantilla_exists:
            ok, msg = validar_plantilla_minima(plantilla_path)
            if ok:
                st.success(msg)
            else:
                st.warning(msg)

        # Detectar SO y avisar si el usuario marca preservación pero no está en Windows
        is_windows = platform.system().lower().startswith('win')
        if preserve_slicers and not is_windows:
            st.warning("La preservación de pivots/slicers requiere Excel en Windows. Actualmente no estás en Windows: la app no podrá ejecutar esa ruta.")

        # Indicador de disponibilidad de xlwings/Excel en Windows (prueba rápida y segura)
        if is_windows:
            try:
                xl_ok = probe_xlwings_available()
                if xl_ok:
                    st.info("🔌 xlwings/Excel disponible en este equipo (prueba rápida OK). La ruta de preservación debería funcionar si la plantilla está preparada.")
                else:
                    st.warning("⚠️ xlwings/Excel no parece disponible (o no se pudo instanciar). La ruta de preservación podría fallar.")
            except Exception:
                # Si la comprobación falla por cualquier motivo, no interrumpimos la app
                xl_ok = False

            # Botón de diagnóstico a demanda para que soporte pruebe xlwings sin generar el informe
            if st.button("🔎 Probar xlwings ahora"):
                try:
                    probe_result = probe_xlwings_available()
                    st.session_state['xlwings_probe_last'] = bool(probe_result)
                    if probe_result:
                        st.success("Prueba xlwings: OK — se pudo instanciar Excel de forma no destructiva.")
                    else:
                        st.error("Prueba xlwings: falló — no se pudo instanciar Excel. Revisa instalación/permiso o ejecuta localmente en Windows con Office.")
                except Exception as e:
                    st.error(f"Prueba xlwings: error inesperado: {e}")
    # Asegurar que la variable 'preserve_slicers' existe en este scope incluso si el usuario subió
    # una plantilla (la casilla se define en el otro branch). Usamos session_state como fuente única.
    preserve_slicers = bool(st.session_state.get('preserve_slicers', False))
    st.subheader("🎛️ Configuración de Filtros Interactivos (Slicers)")

    # Checkbox principal
    preserve_slicers = st.checkbox(
        "Generar con filtros interactivos (Slicers)",
        value=True,
        help="Crea slicers dinámicos que filtran TODAS las tablas de la hoja T+G"
    )

    # Si el checkbox está marcado, mostrar selector de columnas
    slicer_columns = []
    if preserve_slicers:
        st.info("ℹ️ Selecciona las columnas que quieres filtrar con slicers")
        
        # Obtener columnas del DataFrame procesado
        # Preferir variables procesadas si existen (df_final, df_procesado) y
        # si no están definidas, usar el DataFrame `df` cargado en la sesión.
        if 'df_final' in locals():
            df_to_analyze = df_final
        elif 'df_procesado' in locals():
            df_to_analyze = df_procesado
        else:
            df_to_analyze = df

        # Filtrar solo columnas categóricas/texto (no numéricas)
        available_columns = []
        for col in df_to_analyze.columns:
            # Saltar columnas numéricas
            try:
                if pd.api.types.is_numeric_dtype(df_to_analyze[col]):
                    continue
            except Exception:
                # Fallback: check dtype name
                if str(df_to_analyze[col].dtype).lower() in ('int64', 'float64'):
                    continue
            # Saltar columnas con demasiados valores únicos (>50)
            try:
                if df_to_analyze[col].nunique() > 50:
                    continue
            except Exception:
                pass
            available_columns.append(col)

        if available_columns:
            slicer_columns = st.multiselect(
                "Columnas para filtrar:",
                options=available_columns,
                default=available_columns[:3] if len(available_columns) >= 3 else available_columns,
                help="Selecciona las columnas que quieres poder filtrar. Máximo recomendado: 5-6 columnas"
            )

            if not slicer_columns:
                st.warning("⚠️ Selecciona al menos una columna para crear slicers")
        else:
            st.warning("⚠️ No hay columnas categóricas disponibles para slicers")
            preserve_slicers = False
    # Avisa si el equipo es Windows (esta variable puede usarse en bloques posteriores);
    # se define aquí para evitar NameError cuando el branch anterior no la declaró.
    is_windows = platform.system().lower().startswith('win')

    # Validación visual: si el usuario eligió filtros dinámicos pero no existe plantilla, mostrar aviso
    if habilitar_filtros_dinamicos:
        if not os.path.exists(plantilla_path):
            st.warning(
                "Has seleccionado 'CON FILTROS DINÁMICOS' pero no se encontró una plantilla para esta oficina.\n"
                "Para preservar pivots/slicers necesitas: 1) una plantilla con una tabla llamada 'TB' en la hoja 'Digitación' y 2) configurar los PivotTables/Segmentaciones en la hoja 'T+G'.\n"
                "Puedes crear una plantilla base con el botón 'Crear plantilla final automáticamente' y luego abrirla en Excel para añadir los pivots/slicers, o subir una plantilla ya preparada usando 'Subir plantilla .xlsx'."
            )
    # Ayuda integrada sobre plantillas y preservación de pivots/slicers
    with st.expander("❓ Ayuda: plantillas y preservación de pivots/slicers (cómo hacerlo desde Excel)", expanded=False):
        st.markdown(
            """
            **Resumen rápido (pasos para que la plantilla preserve pivots/slicers):**

            1. Abre la plantilla `plantillas/mi_template.xlsx` en Microsoft Excel (no LibreOffice).
            2. Ve a la hoja `Digitación`. Verifica que existe una tabla llamada `TB` (clic en cualquier celda de la tabla y revisa 'Diseño de tabla').
            3. Inserta un PivotTable (Insertar → Tabla dinámica) usando la tabla `TB` como origen y colócalo en la hoja `T+G`.
            4. Inserta Segmentaciones (Slicers) desde la cinta: Insertar → Segmentación de datos. Selecciona las columnas que quieras (ej.: 'Usted es:', 'Servicio accedido', 'Forma de financiación').
            5. Ajusta la posición/tamaño de los slicers en la hoja `T+G` y guarda el archivo como `plantillas/{oficina}.xlsx`.

            También puedes generar una plantilla base automáticamente y luego abrirla en Excel para agregar pivots/slicers.
            """
        )
        # Mostrar advertencia prominente si el usuario pidió preservación pero algo falta
        try:
            plantilla_exists = os.path.exists(plantilla_path)
        except Exception:
            plantilla_exists = False

        if plantilla_exists:
            try:
                ok_template, msg_template = validar_plantilla_minima(plantilla_path)
            except Exception:
                ok_template, msg_template = False, "Error al validar la plantilla."
        else:
            ok_template, msg_template = False, "No se encontró la plantilla asociada."

        if preserve_slicers:
            # Mostrar un error prominente (no bloqueante) para evitar confusión
            if not is_windows:
                st.error("🚫 Preservación solicitada pero no estás en Windows. La preservación de pivots/slicers requiere Microsoft Excel en Windows. Si quieres conservar slicers, ejecuta la app en un equipo Windows con Excel y una plantilla preparada.")
            elif not plantilla_exists:
                st.error("🚫 Preservación solicitada pero no se encontró la plantilla asociada para esta oficina. Sube una plantilla o crea una plantilla desde la sección correspondiente antes de marcar esta casilla.")
            elif not ok_template:
                st.error(f"🚫 La plantilla existe pero no cumple la validación mínima: {msg_template}. Abre la plantilla en Excel y asegúrate de que contiene la tabla 'TB' en 'Digitación' y los PivotTables/Slicers en 'T+G'.")

        if st.button("🧩 Crear plantilla final automáticamente (después abre Excel para añadir pivots/slicers)"):
            try:
                import subprocess
                script = os.path.join(os.getcwd(), 'scripts', 'create_final_template.py')
                res = subprocess.run([sys.executable, script], check=True)
                st.success("Plantilla base creada: plantillas/mi_template.xlsx")
                # Copiar a plantilla por oficina si no existe
                oficina_plantilla = os.path.join(os.getcwd(), 'plantillas', f"{oficina_seleccionada}.xlsx")
                src = os.path.join(os.getcwd(), 'plantillas', 'mi_template.xlsx')
                if not os.path.exists(oficina_plantilla):
                    try:
                        shutil.copyfile(src, oficina_plantilla)
                        st.info(f"Plantilla copiada a: {oficina_plantilla}")
                        st.session_state['plantilla_path'] = oficina_plantilla
                    except Exception as e:
                        st.warning(f"No se pudo copiar plantilla para la oficina: {e}")
            except Exception as e:
                st.error(f"No se pudo crear la plantilla automáticamente: {e}")
    # Botón para crear una plantilla automáticamente usando las columnas seleccionadas como filtros
    if st.button("🧩 Crear plantilla basada en las columnas seleccionadas (requiere Excel local)"):
        try:
            filtros_para_builder = st.session_state.get("columnas_para_filtros", [])
            headers_builder = list(df.columns.tolist())
            plantillas_dir = os.path.join(os.getcwd(), "plantillas")
            os.makedirs(plantillas_dir, exist_ok=True)
            plantilla_nueva = os.path.join(plantillas_dir, f"{oficina_seleccionada}.xlsx")
            from tools.template_builder import build_template
            build_template(plantilla_nueva, headers_builder, filtros_para_builder)
            st.success(f"Plantilla creada: {plantilla_nueva}")
        except Exception as e:
            st.error(f"No se pudo crear la plantilla localmente: {e}")

# Guardar en session_state para que otras páginas puedan acceder
    st.session_state["oficina_seleccionada"] = oficina_seleccionada
    st.session_state["proceso_seleccionado"]=proceso_seleccionado
    st.session_state["df_encuesta"] = df
    st.session_state["columnas_seleccionadas"] = columnas_seleccionadas
    st.session_state["nombre_columna_general"] = nombre_columna_general
    st.session_state["columnas_para_filtros"] = columnas_para_filtros
    st.session_state["plantilla_path"] = plantilla_path

#---Sección de selcionar graficas---------------------------
st.markdown('<div class="section-title">📊 Seleccionar gráficas (opcional)</div>', unsafe_allow_html=True)
seleccionadas = st.multiselect("Selecciona las métricas que deseas visualizar:", options=df.columns.tolist())
# Paso 2: Para cada opción seleccionada, elegir entre 'bar' o 'column'
tipos_grafica = {}

for item in seleccionadas:
    tipo = st.selectbox(
        f"Selecciona el tipo de gráfica para '{item}':",
        ['pie', 'column'],
        key=item  # Importante: usar key único para evitar conflictos en el renderizado
    )
    tipos_grafica[item] = tipo
# (La casilla de preservación se muestra junto a la sección de plantillas más arriba.)

# --- Sección: Ejecutar proceso ---

st.markdown('<div class="section-title">3️⃣ Ejecutar proceso</div>', unsafe_allow_html=True)
if st.button("🚀 Ejecutar función excel_exportar"):
    if not archivo_excel:
        st.warning("⚠️ Por favor sube el archivo Excel.")
    else:
        # Bloqueo seguro: si el usuario solicitó preservar slicers pero no se cumplen los requisitos,
        # evitamos ejecutar la generación y mostramos un error claro.
        try:
            preserve_requested = bool(st.session_state.get('preserve_slicers', False))
        except Exception:
            preserve_requested = False

        if preserve_requested:
            # Determinar ruta de plantilla asociada (misma lógica que más abajo)
            plantillas_dir_probe = os.path.join(os.getcwd(), "plantillas")
            plantilla_asociada_probe = st.session_state.get("plantilla_path") if st.session_state.get("plantilla_path") else os.path.join(plantillas_dir_probe, f"{oficina_seleccionada}.xlsx")
            plantilla_exists_probe = os.path.exists(plantilla_asociada_probe)
            is_windows_probe = platform.system().lower().startswith('win')
            ok_template_probe = False
            try:
                if plantilla_exists_probe:
                    ok_template_probe, _ = validar_plantilla_minima(plantilla_asociada_probe)
            except Exception:
                ok_template_probe = False

            if not (is_windows_probe and plantilla_exists_probe and ok_template_probe):
                # Mostrar mensaje de bloqueo y evitar generación accidental
                if not is_windows_probe:
                    st.error("🚫 No se puede preservar slicers: la preservación requiere ejecutar la app en Windows con Microsoft Excel instalado.")
                elif not plantilla_exists_probe:
                    st.error("🚫 No se puede preservar slicers: no se encontró la plantilla asociada para esta oficina. Sube la plantilla o crea una desde la sección de plantillas.")
                else:
                    st.error("🚫 No se puede preservar slicers: la plantilla no cumple la validación mínima (p.ej. falta la tabla 'TB'). Abre la plantilla en Excel y verifica la configuración.")
                st.stop()
        
        # Preparar payload de log básico
        log_payload = {
            'timestamp': datetime.datetime.now().isoformat(),
            'oficina': oficina_seleccionada,
            'proceso': proceso_seleccionado,
            'nombre_salida_solicitado': nombre_archivo,
            'preserve_requested': bool(globals().get('preserve_slicers', False)),
            'template_path': st.session_state.get('plantilla_path'),
            'os': platform.system(),
        }
        try:
            preguntas = columnas_seleccionadas
            comentarios = columnas_observaciones
            general = nombre_columna_general

            # --- Sanitizar columnas esperadas: asegurar que el DataFrame contiene las columnas que usaremos ---
            expected_cols = set()
            # preguntas y comentarios vienen de la UI
            expected_cols.update(preguntas if preguntas else [])
            expected_cols.update(comentarios if comentarios else [])
            if general:
                expected_cols.add(general)
            # columnas que el usuario marcó para slicers/filtros
            expected_cols.update(st.session_state.get('columnas_para_filtros', []))
            # Añadir columnas que se mostrarán en la vista previa (seguridad adicional)
            try:
                expected_cols.update(list(df.columns))
            except Exception:
                pass

            # Asegurar que df contiene las columnas esperadas (rellenando con valores por defecto si faltan)
            try:
                df = ensure_columns(df, expected_cols)
                st.session_state['df_encuesta'] = df
            except Exception as e:
                st.warning(f"No se pudo sanitizar columnas del DataFrame: {e}")

            # Validaciones básicas antes de generar
            if not preguntas or len(preguntas) == 0:
                st.warning("⚠️ Debes seleccionar al menos una columna que actúe como pregunta antes de generar el informe.")
                st.stop()

            if not general:
                # Si no hay columna general seleccionada, usar la primera pregunta como fallback
                general = preguntas[0]
                st.info(f"No se seleccionó columna 'general'. Se usará '{general}' como columna general de forma automática.")

            # Mostrar resumen de generación
            oficina = oficina_seleccionada
            proceso = proceso_seleccionado
            st.markdown('**Resumen antes de generar**')
            st.write(f"Oficina: {oficina}  —  Proceso: {proceso}")
            st.write(f"Preguntas seleccionadas ({len(preguntas)}): {', '.join(preguntas[:10])}{'...' if len(preguntas)>10 else ''}")
            st.write(f"Columna general: {general}")
            st.write(f"Columnas que se usarán como filtros/slicers: {st.session_state.get('columnas_para_filtros', [])}")
            st.write(df[preguntas + ([general] if general not in preguntas else [])].head(5))
            script_name = diccionario_oficinas[oficina]["script"]
            ruta_script = f"Script de los formatos/{script_name}.py"

            if not os.path.isfile(ruta_script):
                st.error(f"❌ El script '{ruta_script}' no existe.")
            else:
                spec = importlib.util.spec_from_file_location("modulo_dinamico", ruta_script)
                modulo = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(modulo)

                if hasattr(modulo, "excel_exportar"):
                    # Prefer using adapter that conforms to ExportParams contract
                    adapter = None
                    try:
                        adapter = wrap_legacy_generator(ruta_script, func_name='excel_exportar')
                    except Exception:
                        adapter = None
                    # Verificar si está habilitada la segmentación
                    if habilitar_segmentacion and columnas_segmentacion:
                        # MODO SEGMENTADO: Generar múltiples archivos
                        import zipfile
                        
                        # Obtener todas las combinaciones únicas
                        combinaciones_unicas = df[columnas_segmentacion].drop_duplicates()
                        archivos_generados = []
                        
                        progress_bar = st.progress(0)
                        status_text = st.empty()
                        
                        for idx, (_, row) in enumerate(combinaciones_unicas.iterrows()):
                            # Filtrar datos por esta combinación
                            filtro = pd.Series([True] * len(df))
                            for col in columnas_segmentacion:
                                filtro &= (df[col] == row[col])
                            df_segmento = df[filtro].copy()
                            
                            # Construir nombre de archivo con los valores de la combinación
                            valores_limpios = []
                            for col in columnas_segmentacion:
                                valor = str(row[col])
                                # Reemplazar "nan" por cadena vacía y limpiar caracteres inválidos
                                if valor.lower() == "nan" or pd.isna(row[col]):
                                    continue  # Saltar valores nan
                                valor = valor.replace("/", "-").replace("\\", "-").replace(":", "-").replace("*", "-").replace("?", "-").replace('"', "").replace("<", "").replace(">", "").replace("|", "")
                                # Limitar longitud de cada valor a 30 caracteres
                                if len(valor) > 30:
                                    valor = valor[:27] + "..."
                                valores_limpios.append(valor)
                            
                            # Si no hay valores limpios, usar un índice
                            if not valores_limpios:
                                nombre_segmento = f"{nombre_archivo}_segmento_{idx+1}"
                            else:
                                nombre_sufijo = '_'.join(valores_limpios)
                                # Limitar el nombre total del archivo a 150 caracteres
                                max_length = 150 - len(nombre_archivo) - 1  # -1 por el guión bajo
                                if len(nombre_sufijo) > max_length:
                                    nombre_sufijo = nombre_sufijo[:max_length-3] + "..."
                                nombre_segmento = f"{nombre_archivo}_{nombre_sufijo}"
                            
                            status_text.text(f"⏳ Generando archivo {idx+1}/{len(combinaciones_unicas)}: {' × '.join(valores_limpios)}...")
                            
                            # Generar el archivo para este segmento
                            # Sanitizar columnas del segmento antes de pasar al generador
                            try:
                                df_segmento = ensure_columns(df_segmento, expected_cols)
                            except Exception:
                                pass
                            if adapter:
                                params = ExportParams(
                                    data=df_segmento,
                                    output_path=nombre_segmento,
                                    template_path=st.session_state.get('plantilla_path'),
                                    meta={
                                        'numerodepoblacion': numerodepoblacion,
                                        'preguntas': preguntas,
                                        'comentarios': comentarios,
                                        'general': general,
                                        'oficina': oficina,
                                        'proceso': proceso,
                                        'periodo': periodo_unico,
                                        'tipos_grafica': tipos_grafica,
                                    },
                                    options={
                                        'habilitar_filtros_dinamicos': habilitar_filtros_dinamicos,
                                        'columnas_para_filtros': st.session_state.get('columnas_para_filtros', [])
                                    }
                                )
                                adapter(params)
                            else:
                                modulo.excel_exportar(df_segmento, nombre_segmento, numerodepoblacion, preguntas, comentarios, general, oficina, proceso, periodo_unico, tipos_grafica)

                                # Después del script legacy: intentar inyectar slicers si el usuario lo solicitó
                                try:
                                    if preserve_slicers and slicer_columns:
                                        try:
                                            from tools.slicer_injector import inject_slicers_into_existing_file
                                            import glob

                                            # El archivo generado para este segmento debería llamarse nombre_segmento + '.xlsx'
                                            archivo_reciente = f"{nombre_segmento}.xlsx"
                                            if os.path.exists(archivo_reciente):
                                                st.info(f"🎛️ Agregando slicers a {archivo_reciente}...")
                                                success, message = inject_slicers_into_existing_file(
                                                    file_path=archivo_reciente,
                                                    slicer_columns=slicer_columns,
                                                    table_name="TB",
                                                    target_sheet="T+G"
                                                )
                                                if success:
                                                    st.success(f"✅ Slicers agregados: {message}")
                                                else:
                                                    st.warning(f"⚠️ No se pudieron agregar slicers: {message}")
                                            else:
                                                # Fallback: buscar el archivo más reciente que coincida con la oficina
                                                archivos_generados = glob.glob(f"*{oficina}*.xlsx")
                                                if archivos_generados:
                                                    archivo_reciente = max(archivos_generados, key=os.path.getctime)
                                                    st.info(f"🎛️ Agregando slicers a {archivo_reciente}...")
                                                    success, message = inject_slicers_into_existing_file(
                                                        file_path=archivo_reciente,
                                                        slicer_columns=slicer_columns,
                                                        table_name="TB",
                                                        target_sheet="T+G"
                                                    )
                                                    if success:
                                                        st.success(f"✅ Slicers agregados: {message}")
                                                    else:
                                                        st.warning(f"⚠️ No se pudieron agregar slicers: {message}")
                                                else:
                                                    st.warning("⚠️ No se encontró el archivo generado para agregar slicers")
                                        except Exception as e:
                                            st.warning(f"⚠️ Error agregando slicers: {e}")
                                            st.info("El informe se generó correctamente pero sin slicers")
                                except Exception:
                                    # No queremos que un fallo aquí detenga la generación de múltiples archivos
                                    pass
                            archivos_generados.append(f"{nombre_segmento}.xlsx")
                            
                            # Actualizar barra de progreso
                            progress_bar.progress((idx + 1) / len(combinaciones_unicas))
                        
                        status_text.text("📦 Empaquetando archivos en ZIP...")
                        
                        # Crear archivo ZIP con todos los archivos generados
                        nombre_zip = f"{nombre_archivo}_segmentado.zip"
                        with zipfile.ZipFile(nombre_zip, 'w') as zipf:
                            for archivo in archivos_generados:
                                if os.path.exists(archivo):
                                    zipf.write(archivo, os.path.basename(archivo))
                                    os.remove(archivo)  # Eliminar archivo individual después de agregar al ZIP
                        
                        ruta_archivo_generado = nombre_zip
                        status_text.empty()
                        progress_bar.empty()
                        st.success(f"✅ Se generaron {len(combinaciones_unicas)} archivos segmentados y se empaquetaron en '{nombre_zip}'")
                    else:
                        # MODO NORMAL: Generar un solo archivo
                        ruta_salida = f"{nombre_archivo}.xlsx"
                        
                        # Intentar generación con plantilla y xlwings si el usuario solicitó 'Con filtros'
                        plantillas_dir = os.path.join(os.getcwd(), "plantillas")
                        plantilla_asociada = st.session_state.get("plantilla_path") if st.session_state.get("plantilla_path") else os.path.join(plantillas_dir, f"{oficina_seleccionada}.xlsx")

                        # Decide si podemos usar la ruta de preservación con plantilla + Excel
                        plantilla_exists_for_assoc = os.path.exists(plantilla_asociada)
                        if plantilla_exists_for_assoc:
                            ok_template, msg_template = validar_plantilla_minima(plantilla_asociada)
                        else:
                            ok_template, msg_template = (False, "No existe la plantilla asociada.")
                        is_windows_now = platform.system().lower().startswith('win')
                        can_use_preserve = preserve_slicers and plantilla_exists_for_assoc and ok_template and is_windows_now
                        if preserve_slicers and not plantilla_exists_for_assoc:
                            st.warning("Has pedido preservar pivots/slicers pero no se encontró la plantilla asociada. Se generará un informe estándar sin slicers.")
                        if preserve_slicers and plantilla_exists_for_assoc and not ok_template:
                            st.warning(f"La plantilla existe pero no cumple la validación mínima: {msg_template}. Se generará un informe estándar sin slicers.")
                        if preserve_slicers and not is_windows_now:
                            st.warning("La preservación de pivots/slicers requiere Excel en Windows; la app está en otro SO. Se generará un informe estándar sin slicers.")

                        if can_use_preserve:
                            try:
                                from tools.template_helpers import update_template_with_df
                                # Prefer a macro-enabled template if available (one-time prepared .xlsm)
                                plantilla_xlsm = os.path.join(os.getcwd(), 'plantillas', 'mi_template.xlsm')
                                use_xlsm = os.path.exists(plantilla_xlsm)

                                # If we're on Windows and user wants preserve but no .xlsm exists,
                                # attempt one-time creation using the PowerShell helper (best-effort).
                                if not use_xlsm and is_windows_now:
                                    try:
                                        ps_script = os.path.join(os.getcwd(), 'scripts', 'create_mi_template.ps1')
                                        if os.path.exists(ps_script):
                                            st.info("Intentando crear plantilla macro-enabled automáticamente (one-time) usando PowerShell...")
                                            import subprocess
                                            # Run PowerShell script to inject the macro and save .xlsm
                                            try:
                                                res = subprocess.run([
                                                    'powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps_script
                                                ], check=False, capture_output=True, text=True, timeout=120)
                                                if res.returncode == 0:
                                                    st.success("Se intentó crear la plantilla .xlsm. Comprobando existencia...")
                                                else:
                                                    st.warning(f"La creación automática de la plantilla devolvió código {res.returncode}. stdout: {res.stdout[:300]} stderr: {res.stderr[:300]}")
                                            except Exception as ps_exc:
                                                st.warning(f"No se pudo ejecutar PowerShell para crear la plantilla: {ps_exc}")
                                            # Re-check existence after attempt
                                            use_xlsm = os.path.exists(plantilla_xlsm)
                                            if use_xlsm:
                                                st.success("Plantilla macro-enabled creada: plantillas/mi_template.xlsm")
                                            else:
                                                st.info("No se pudo generar automáticamente la plantilla .xlsm. Puedes crearla manualmente siguiendo 'Ayuda' o ejecutar scripts/create_mi_template.ps1 en una máquina Windows con Excel.")
                                        else:
                                            st.info("No se encontró el script scripts/create_mi_template.ps1 para crear la plantilla automáticamente.")
                                    except Exception:
                                        # Non-fatal: proceed with fallback behavior later
                                        use_xlsm = False

                                salida_final = f"{nombre_archivo}_with_slicers.xlsx"
                                if use_xlsm:
                                    # copy the macro-enabled template and write data into it
                                    shutil.copyfile(plantilla_xlsm, salida_final)
                                else:
                                    shutil.copyfile(plantilla_asociada, salida_final)

                                # write data into table TB using xlwings-backed updater (raises on missing xlwings)
                                update_template_with_df(salida_final, df, table_name='TB')

                                # If we used an .xlsm that already contains the macro AddSlicersFromTable,
                                # try to open and run that macro so slicers are created inside T+G.
                                slicer_creation_ok = False
                                slicer_message = "No se intentó crear slicers automáticamente."
                                if use_xlsm:
                                    try:
                                        import xlwings as xw
                                        app_x = xw.App(visible=False)
                                        wb_x = app_x.books.open(salida_final)
                                        try:
                                            # Try to run macro by name; prefer qualified module name if present
                                            try:
                                                app_x.api.Run('AddSlicersFromTable')
                                            except Exception:
                                                try:
                                                    # workbook macro call
                                                    wb_x.macro('AddSlicersFromTable')()
                                                except Exception:
                                                    raise
                                            # Refresh and save
                                            try:
                                                wb_x.api.RefreshAll()
                                            except Exception:
                                                pass
                                            wb_x.save()
                                            slicer_creation_ok = True
                                            slicer_message = 'Macro ejecutada y slicers creados (si no hubo bloqueo de macros).'
                                            st.success(f"✅ Informe generado y macro ejecutada: {salida_final}")
                                        finally:
                                            try:
                                                wb_x.close()
                                            except Exception:
                                                pass
                                            try:
                                                app_x.quit()
                                            except Exception:
                                                pass
                                    except Exception as macro_exc:
                                        slicer_creation_ok = False
                                        slicer_message = f"No se pudo ejecutar la macro en el archivo: {macro_exc}"
                                        st.warning(f"⚠️ Informe generado, pero no se pudieron crear slicers automáticamente: {macro_exc}. El archivo está en {salida_final}")
                                else:
                                    st.info("Plantilla actualizada pero no existe 'mi_template.xlsm' con macro preinstalada. Para crear slicers automáticos, crea una plantilla .xlsm con la macro y guárdala como plantillas/mi_template.xlsm")

                                ruta_archivo_generado = salida_final
                                # Logging
                                log_payload['used_preserve'] = True
                                log_payload['ruta_generada'] = ruta_archivo_generado
                                log_payload['slicers_created'] = slicer_creation_ok
                                log_payload['slicers_message'] = slicer_message
                            except RuntimeError as e:
                                st.warning(f"No se pudo actualizar la plantilla con xlwings: {e}. Se generará el informe estándar sin slicers.")
                                can_use_preserve = False

                        if not can_use_preserve:
                            # Reemplazo: usar generate_excel_with_slicers para la generación principal
                            from excel_slicer_generator import generate_excel_with_slicers

                            ruta_salida = f"{nombre_archivo}.xlsx"
                            try:
                                # df es el DataFrame procesado en este flujo
                                result = generate_excel_with_slicers(
                                    df=df,
                                    output_path=ruta_salida,
                                    enable_slicers=preserve_slicers,
                                    slicer_columns=slicer_columns if preserve_slicers else []
                                )

                                if result.success:
                                    st.success(result.message)
                                    ruta_archivo_generado = result.file_path

                                    # Si el usuario pidió preserve_slicers y seleccionó columnas,
                                    # intentar inyectar slicers en el archivo ya generado.
                                    if preserve_slicers and slicer_columns:
                                        try:
                                            from tools.slicer_injector import inject_slicers_into_existing_file
                                            st.info("🎛️ Agregando slicers interactivos al informe...")
                                            success_inject, msg_inject = inject_slicers_into_existing_file(
                                                file_path=ruta_archivo_generado,
                                                slicer_columns=slicer_columns,
                                                table_name="TB",
                                                target_sheet="T+G"
                                            )
                                            if success_inject:
                                                st.success(f"✅ Slicers agregados exitosamente: {msg_inject}")
                                            else:
                                                st.warning(f"⚠️ No se pudieron agregar slicers: {msg_inject}")
                                                st.info("El informe se generó correctamente pero sin slicers interactivos")
                                        except Exception as e:
                                            st.warning(f"⚠️ Error agregando slicers: {e}")
                                            st.info("El informe se generó correctamente pero sin slicers interactivos")
                                else:
                                    st.error(result.message)
                            except Exception as e:
                                st.error(f"Error al generar el archivo: {e}")
                else:
                    st.error("❌ El script no contiene una función llamada 'excel_exportar'.")
        except Exception as e:
            # Registrar error en payload y mostrar al usuario
            log_payload['status'] = 'error'
            log_payload['error'] = str(e)
            st.error(f"🚨 Error al ejecutar: {e}")
        finally:
            # Si no se registró un status de error, inferir éxito si hay un archivo generado
            try:
                if 'status' not in log_payload:
                    if ruta_archivo_generado and os.path.exists(ruta_archivo_generado):
                        log_payload['status'] = 'success'
                    else:
                        log_payload['status'] = 'finished_no_file'
            except Exception:
                log_payload.setdefault('status', 'unknown')
            try:
                escribir_log_ejecucion(log_payload)
            except Exception:
                pass

# --- Botón de descarga si se ha generado el archivo ---
if ruta_archivo_generado and os.path.exists(ruta_archivo_generado):
    with open(ruta_archivo_generado, "rb") as f:
        # Determinar el tipo MIME según la extensión
        mime_type = "application/zip" if ruta_archivo_generado.endswith(".zip") else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        
        st.download_button(
            label="📥 Descargar archivo generado" if not ruta_archivo_generado.endswith(".zip") else "📥 Descargar archivos segmentados (ZIP)",
            data=f,
            file_name=os.path.basename(ruta_archivo_generado),
            mime=mime_type
        )

# --- Pie de página ---
st.markdown('<div class="footer">Desarrollado con ❤️ usando Streamlit · Universidad del Norte · 2025</div>', unsafe_allow_html=True)

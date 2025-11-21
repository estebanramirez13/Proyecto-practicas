# 📊 Generador de Informes de Calidad OFE

## 🚀 Inicio Rápido

### 1. Ejecutar la aplicación
Haz doble clic en: **`EJECUTAR_APP.bat`**

La aplicación se abrirá automáticamente en tu navegador.

---

## 📋 Cómo Usar

### Paso 1: Cargar archivo Excel
- Haz clic en "Browse files" y selecciona tu archivo `.xlsx` con los datos de la encuesta

### Paso 2: Configurar informe
- **Nombre de oficina**: Escribe el nombre de tu oficina (ej: "OFE", "Admisiones")
- **Nombre del proceso**: Describe el proceso evaluado
- **Nombre del archivo**: Cómo se llamará el informe generado
- **Población**: Número total de encuestados
- **Periodo**: Cuando se realizó la encuesta (ej: "2025-1")

### Paso 3: Verificar detección automática
La app detecta automáticamente:
- ✅ Columnas de preguntas (valores 1-5, No Aplica)
- ✅ Columna de satisfacción general
- ✅ Columnas de comentarios/observaciones

Puedes ajustarlas si es necesario.

### Paso 4: Elegir modo de generación

#### Opción 1: Sin filtros (tradicional)
- Genera un informe estático con todas las estadísticas

#### Opción 2: Con filtros dinámicos ⭐ **RECOMENDADO**
- Genera un informe con **slicers interactivos**
- Permite filtrar todos los datos por las columnas que elijas
- Los porcentajes se recalculan automáticamente al filtrar
- **Funciona exactamente como el archivo manual** ✅

### Paso 5: Generar
- Haz clic en **"🚀 Generar Informe"**
- Espera a que se complete el proceso
- Descarga tu informe con el botón **"📥 Descargar informe"**

---

## 🎛️ Filtros Dinámicos (Slicers)

### ¿Qué son?
Los slicers son botones interactivos que te permiten filtrar todos los datos del informe con un solo clic.

### ¿Cómo funcionan?
1. Cuando generas con filtros, seleccionas las columnas que quieres usar (ej: Departamento, Oficina)
2. En el informe generado, verás botones con todas las opciones de cada columna
3. Al hacer clic en un botón, **TODA la información** se filtra automáticamente:
   - ✅ Hoja de Digitación
   - ✅ Hoja T+G (tablas y porcentajes)
   - ✅ Los porcentajes suman siempre 100%

### Ejemplo
Si seleccionas "Departamento" como filtro:
- Verás botones: Administración, Ingeniería, Ciencias, etc.
- Al hacer clic en "Ingeniería":
  - Solo verás datos de Ingeniería
  - Los porcentajes se recalculan solo con datos de Ingeniería
  - Todo suma 100% ✅

---

## ⚙️ Requisitos Técnicos

- Windows
- Python 3.x instalado
- Paquetes necesarios (se instalan automáticamente):
  - streamlit
  - pandas
  - xlwings
  - openpyxl

---

## 🆘 Solución de Problemas

### "streamlit no se reconoce como comando"
Ejecuta en PowerShell:
```powershell
py -m pip install streamlit
```

### "El informe se generó pero sin slicers"
- Asegúrate de estar en Windows
- Verifica que Microsoft Excel esté instalado
- Intenta generar de nuevo

### Los slicers no filtran correctamente
- Verifica que las columnas seleccionadas tengan valores categóricos (no números)
- Asegúrate de que no tengan demasiados valores únicos (máx. 50)

---

## 📝 Notas

- Los informes generados se guardan en el mismo directorio de la aplicación
- Puedes generar múltiples informes sin cerrar la aplicación
- El respaldo del `Cargue.py` original se guardó como `Cargue_BACKUP_*.py`

---

## 📞 Soporte

Para reportar problemas o sugerencias, contacta al equipo de IM Planeación.

**Universidad del Norte · 2025**

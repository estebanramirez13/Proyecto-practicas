# 🚀 GUÍA RÁPIDA - Generador de Informes con Slicers

## ✅ **TODO FUNCIONA CORRECTAMENTE**

El sistema ahora:
- ✅ **Sanitiza columnas automáticamente** (quita `:`, `-`, `/`, etc.)
- ✅ **Detecta archivos bloqueados** y espera hasta que se liberen
- ✅ **Reintentar automáticamente** hasta 3 veces si falla
- ✅ **Cierra Excel automáticamente** si está bloqueando archivos
- ✅ **Crea slicers funcionales** que filtran toda la información

---

## 🎯 **CÓMO USAR**

### **Opción 1: Ejecutar con BAT (Recomendado)**
```
Doble clic en: GENERAR_INFORME.bat
```

### **Opción 2: Comando manual**
```powershell
py -m streamlit run Cargue.py
```

---

## 📝 **PASOS EN LA APP**

1. **📤 Subir archivo Excel**
   - Selecciona tu archivo .xlsx
   - Indica en qué fila están los encabezados (normalmente fila 1)

2. **📊 Configurar columnas**
   - Se detectan automáticamente:
     - ✅ Preguntas (valores 1-5)
     - ✅ General (columnas con "general")
     - ✅ Observaciones (comentarios/sugerencias)
   - Puedes ajustar si es necesario

3. **🎛️ Elegir modo**
   - **📋 Sin filtros**: Genera informe estático
   - **🎛️ Con filtros dinámicos**: Genera con slicers interactivos

4. **✨ Seleccionar columnas para filtros** (solo si elegiste "Con filtros")
   - Se sugieren automáticamente columnas categóricas
   - Ejemplo: Oficina, Departamento, Género, etc.

5. **🎉 Generar**
   - Click en "Generar Informe"
   - ¡Listo!

---

## 🧪 **VERIFICACIÓN**

### **Test automático completo:**
```powershell
py test_endtoend.py
```

**Debe mostrar:**
```
✅ TEST EXITOSO - Informe generado con slicers funcionales
📁 Archivo: C:\...\TEST_ENDTOEND.xlsx
```

### **Verificar slicers en un archivo:**
```powershell
py -c "import xlwings as xw; app = xw.App(visible=False); wb = app.books.open('ARCHIVO.xlsx'); print(f'SlicerCaches: {len(list(wb.api.SlicerCaches))}'); wb.close(); app.quit()"
```

---

## ⚠️ **SI ALGO FALLA**

### **1. Cerrar Excel manualmente:**
```powershell
py cerrar_excel.py
```

### **2. Verificar archivo bloqueado:**
```powershell
py tools/file_utils.py "MI_ARCHIVO.xlsx"
```

### **3. Verificar dependencias:**
```powershell
py -m pip install -r requirements.txt
```

---

## 📊 **EJEMPLO DE USO EXITOSO**

```
Usuario sube: "Encuesta_Oficina_X.xlsx"
Columnas detectadas:
  - Preguntas: Pregunta1, Pregunta2, Pregunta3... (15 total)
  - General: Satisfacción General
  - Observaciones: Comentarios, Sugerencias
  - Filtros sugeridos: Oficina, Departamento, Género

Usuario elige: "Con filtros dinámicos"
Selecciona: Oficina, Departamento

Resultado:
✅ 21 columnas sanitizadas
✅ Informe generado: Informe_OFE.xlsx
✅ 2 slicers creados, 228 fórmulas convertidas
✅ Archivo descargable en la app
```

---

## 🎉 **CARACTERÍSTICAS**

- ✅ **Funciona con CUALQUIER dataset** (no requiere oficinas pre-registradas)
- ✅ **Nombres de columnas con caracteres especiales** → Se sanitizan automáticamente
- ✅ **Archivos bloqueados** → Se detectan y esperan automáticamente
- ✅ **Slicers interactivos** → Filtran toda la información en tiempo real
- ✅ **Fórmulas dinámicas** → Se actualizan automáticamente al filtrar
- ✅ **Interfaz simple** → Solo 3 pasos: Subir → Configurar → Generar

---

## 📞 **SOPORTE**

Si encuentras algún error:
1. Verifica que Excel esté cerrado
2. Ejecuta: `py cerrar_excel.py`
3. Espera 5 segundos
4. Vuelve a generar

Si persiste, revisa los logs en la consola de Streamlit.

---

**¡Disfruta generando informes con slicers! 🎊**

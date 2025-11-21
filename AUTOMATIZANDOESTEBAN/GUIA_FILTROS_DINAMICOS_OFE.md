# 🎛️ Guía: Filtros Dinámicos para Informes OFE

## ✅ Estado Actual

El sistema de generación de informes OFE con **filtros dinámicos** está **completamente funcional** y genera archivos Excel válidos sin errores de corrupción.

### ¿Qué incluye?

- ✅ **Hoja "T+G"**: Preservada del template con todas sus tablas y gráficas originales
- ✅ **Hoja "Digitación"**: Datos completos de la encuesta
- ✅ **Hoja "Segmentación"**: Tabla normalizada lista para slicers
- ✅ **Sin diálogos de reparación**: Archivo Excel 100% válido

---

## 📋 Cómo usar desde la aplicación Streamlit

### Paso 1: Cargar datos
1. Ejecutar: `streamlit run Cargue.py`
2. Subir archivo Excel con datos de OFE (o usar dataset local)

### Paso 2: Configurar
1. **Oficina**: Seleccionar **OFE**
2. **Proceso**: Seleccionar **Servicio OFE**
3. **Modo de generación**: Seleccionar **🎛️ Informe único CON FILTROS DINÁMICOS (recomendado)**

### Paso 3: Generar
1. Clic en **🚀 Ejecutar función excel_exportar**
2. Esperar (puede tomar 30-60 segundos con datasets grandes)
3. Descargar el archivo generado

---

## 🎯 Cómo agregar slicers manualmente en Excel

El archivo generado incluye una hoja **"Segmentación"** con una tabla preparada para slicers. Para activar los filtros dinámicos:

### Opción 1: Slicers automáticos (recomendado)

1. **Abrir el archivo** en Excel
2. **Ir a la hoja "Segmentación"**
3. **Seleccionar cualquier celda** de la tabla
4. En la cinta de opciones: **Diseño de tabla** → **Insertar Segmentación de Datos**
5. **Seleccionar las columnas** que deseas usar como filtros:
   - ✅ `Usted es:` (Estudiante/Docente)
   - ✅ `Servicio accedido` (servicios específicos)
   - ✅ `Forma de financiación` (tipos de pago)
6. **Clic en Aceptar**

### Opción 2: Tabla dinámica

Si prefieres tablas dinámicas en lugar de slicers:

1. **Seleccionar la tabla** en "Segmentación"
2. **Insertar** → **Tabla dinámica**
3. **Configurar campos**:
   - Filas: Agregar dimensiones de segmentación
   - Valores: Contar ID o métricas deseadas

---

## 📊 Estructura de datos de segmentación

La hoja **"Segmentación"** tiene la siguiente estructura:

| Columna | Descripción | Valores ejemplo |
|---------|-------------|-----------------|
| `ID` | Identificador único de respuesta | 1, 2, 3, ... |
| `Usted es:` | Tipo de encuestado | Estudiante, Docente |
| `Servicio accedido` | Servicio utilizado (normalizado) | Asesoría alternativas de financiación, Legalización de alternativas... |
| `Forma de financiación` | Método de pago (normalizado) | Becas de Uninorte, Créditos directos, Recursos propios... |

### ¿Por qué está normalizada?

Las preguntas de selección múltiple (donde el usuario puede marcar varias opciones) se **desagregan** en filas individuales. Por ejemplo:

**Datos originales (1 fila)**:
- Usuario 1 marcó: "Beca" = ✓ y "Recursos propios" = ✓

**Datos normalizados (2 filas)**:
- Fila 1: ID=1, Usted es: Estudiante, Servicio: X, **Forma financiación: Beca**
- Fila 2: ID=1, Usted es: Estudiante, Servicio: X, **Forma financiación: Recursos propios**

Esto permite que los slicers funcionen correctamente con selección múltiple.

---

## 🔧 Solución de problemas

### Problema: Excel muestra diálogo de reparación

**Causa**: Proceso interrumpido o Excel abierto durante la generación

**Solución**:
1. Cerrar **todos** los Excel abiertos
2. Regenerar el informe
3. No abrir el archivo mientras se está generando

### Problema: Los slicers no filtran correctamente

**Causa**: Los slicers están conectados a la tabla incorrecta

**Solución**:
1. **Eliminar todos los slicers** existentes
2. **Seleccionar la tabla "TB_SEG"** en Segmentación
3. **Recrear los slicers** desde "Diseño de tabla"

### Problema: La hoja "T+G" no tiene gráficas

**Causa**: Template no encontrado o incorrecto

**Solución**:
1. Verificar que existe: `Informe de Calidad OFE 202530.xlsx` en la raíz del proyecto
2. Si no existe, el sistema usará modo estándar (sin template)

---

## 🎨 Personalización

### Cambiar columnas de segmentación por defecto

Editar en `generar_excel_ofe_xlwings.py`, función `construir_segmentacion_ofe()`:

```python
# Familias multi-select a normalizar
familias = {
    'Servicio accedido': prefijo_servicios,
    'Forma de financiación': prefijo_financiacion,
    # AGREGAR MÁS AQUÍ:
    # 'Nueva dimensión': ['Prefijo1 - ', 'Prefijo2 - '],
}
```

### Agregar más slicers

En la hoja "Segmentación", puedes agregar columnas adicionales del dataset original que quieras usar como filtros:

1. Copiar columnas de "Digitación" a "Segmentación"
2. Insertar slicers para esas nuevas columnas

---

## 📝 Notas técnicas

### ¿Por qué los slicers no se crean automáticamente?

La creación automática de slicers via COM (xlwings) es **inestable** y puede causar:
- Archivos corruptos
- Diálogos de reparación de Excel
- Errores de permisos

Por eso, el archivo se genera **limpio y válido**, y los slicers se agregan **manualmente** en 30 segundos.

### Alternativas futuras

- **VBA embebido**: Agregar macro que cree slicers al abrir el archivo
- **Power Query**: Pre-configurar transformaciones de datos
- **Add-in de Excel**: Botón personalizado para generar slicers

---

## ✅ Checklist de generación exitosa

Al generar un informe OFE con filtros dinámicos, verifica:

- [ ] No aparece diálogo "Hemos encontrado un problema con contenido de..."
- [ ] Hoja **"T+G"** tiene gráficas y tablas del template
- [ ] Hoja **"Digitación"** tiene todos los datos (243 filas en el ejemplo real)
- [ ] Hoja **"Segmentación"** tiene tabla normalizada (>200 filas típicamente)
- [ ] Las columnas de "Segmentación" son: `ID`, `Usted es:`, `Servicio accedido`, `Forma de financiación`
- [ ] El archivo pesa entre 5-10 MB (dependiendo del tamaño del dataset)

---

## 📞 Soporte

Si encuentras problemas:

1. **Verificar logs** en la terminal donde corre Streamlit
2. **Cerrar Excel** completamente antes de regenerar
3. **Revisar que el template existe**: `Informe de Calidad OFE 202530.xlsx`
4. **Probar con dataset pequeño** primero (10-20 filas) para debugging

---

## 🚀 Próximos pasos

- [ ] Integrar creación de slicers automática más robusta
- [ ] Agregar configuración JSON para personalizar dimensiones de segmentación por usuario
- [ ] Implementar preview de slicers en Streamlit antes de generar
- [ ] Agregar exportación a PowerBI con modelo de datos incluido

---

**Última actualización**: Octubre 23, 2025  
**Versión del generador**: 2.0 (modo plantilla con segmentación)

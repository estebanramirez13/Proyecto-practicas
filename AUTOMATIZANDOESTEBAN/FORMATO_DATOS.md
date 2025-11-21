# ⚠️ **IMPORTANTE: Formato de Columna "General"**

## 📋 **Requisito:**

La columna de **Satisfacción General** (o columna "general") debe tener **VALORES NUMÉRICOS de 1 a 5**:

```
✅ CORRECTO:
Satisfacción General
5
4
3
2
1

❌ INCORRECTO:
Satisfacción General
"Muy Satisfecho"
"Satisfecho"
"Neutral"
"Insatisfecho"
"Muy Insatisfecho"
```

---

## 🔍 **¿Por qué?**

El script genera fórmulas como:
```excel
=COUNTIF(TB[Satisfacción_General],5)
=COUNTIF(TB[Satisfacción_General],4)
...
```

Estas fórm ulas buscan valores **numéricos** (1-5), no texto.

---

## ✅ **Cómo verificar tus datos:**

```python
import pandas as pd
df = pd.read_excel('tu_archivo.xlsx')

# Verificar tipo de datos
print(df['Satisfacción General'].dtype)
# Debe ser: int64 o float64

# Ver valores únicos
print(df['Satisfacción General'].value_counts())
# Debe mostrar: 1, 2, 3, 4, 5
```

---

## 🔧 **Si tus datos tienen texto:**

### **Opción 1: Convertir en Excel antes de subir**
1. Reemplazar:
   - "Muy Satisfecho" → 5
   - "Satisfecho" → 4
   - "Neutral" → 3
   - "Insatisfecho" → 2
   - "Muy Insatisfecho" → 1

### **Opción 2: Convertir en Python**
```python
import pandas as pd
df = pd.read_excel('tu_archivo.xlsx')

# Mapeo texto → número
mapeo = {
    'Muy Satisfecho': 5,
    'Satisfecho': 4,
    'Neutral': 3,
    'Insatisfecho': 2,
    'Muy Insatisfecho': 1
}

df['Satisfacción General'] = df['Satisfacción General'].map(mapeo)
df.to_excel('tu_archivo_corregido.xlsx', index=False)
```

---

## 📊 **Formato esperado de las columnas:**

| Tipo de Columna | Valores Esperados |
|----------------|------------------|
| **Preguntas** | Números 1-5, o "No Aplica" |
| **General** | Números 1-5 |
| **Observaciones** | Texto libre |
| **Filtros (slicers)** | Texto (ej: "Oficina A", "Departamento X") |

---

## ✅ **Resumen:**

- **Preguntas**: 1, 2, 3, 4, 5, "No Aplica"
- **General**: 1, 2, 3, 4, 5
- **Observaciones**: Cualquier texto
- **Filtros**: Cualquier texto categórico

---

**¡Asegúrate de que tu dataset cumple este formato antes de generar el informe!**

"""
Script para actualizar automáticamente las referencias de filas en Generararchivoexcel_OFE.py
Añade OFFSET_FILTROS a todas las referencias numéricas de filas que aparezcan después de la línea de OFFSET
"""
import re

archivo = r'C:\Users\ecpereira\Desktop\AUTOMATIZANDOESTEBAN\Script de los formatos\Generararchivoexcel_OFE.py'

with open(archivo, 'r', encoding='utf-8') as f:
    contenido = f.read()

# Encontrar la línea donde se define OFFSET_FILTROS
lineas = contenido.split('\n')
idx_offset = None
for idx, linea in enumerate(lineas):
    if 'OFFSET_FILTROS = 27' in linea:
        idx_offset = idx
        break

if idx_offset is None:
    print("❌ No se encontró la definición de OFFSET_FILTROS")
    exit(1)

print(f"✅ OFFSET_FILTROS encontrado en línea {idx_offset + 1}")

# Procesar solo las líneas después del offset
lineas_antes = lineas[:idx_offset + 1]
lineas_despues = lineas[idx_offset + 1:]

# Patrones a buscar y reemplazar
def reemplazar_referencias(texto):
    # No tocar las líneas que ya tienen OFFSET_FILTROS
    if 'OFFSET_FILTROS' in texto:
        return texto
    
    # No tocar las líneas del panel de filtros (filas 0-26)
    if any(x in texto for x in ['Servicios:', 'Financiación:', 'Tipo de encuestado:', 'Menú', 'formato_titulo_filtro', 'formato_caja_filtro']):
        return texto
    
    # Patrón: TG.merge_range(fila, col, fila, col, ...)
    texto = re.sub(
        r'TG\.merge_range\((\d+),\s*(\d+),\s*(\d+),\s*(\d+)',
        lambda m: f'TG.merge_range(OFFSET_FILTROS+{m.group(1)}, {m.group(2)}, OFFSET_FILTROS+{m.group(3)}, {m.group(4)}',
        texto
    )
    
    # Patrón: TG.write(fila, col, ...)
    texto = re.sub(
        r'TG\.write\((\d+),\s*(\d+),',
        lambda m: f'TG.write(OFFSET_FILTROS+{m.group(1)}, {m.group(2)},',
        texto
    )
    
    # Patrón: TG.write_formula(fila, col, ...)
    texto = re.sub(
        r'TG\.write_formula\((\d+),\s*(\d+),',
        lambda m: f'TG.write_formula(OFFSET_FILTROS+{m.group(1)}, {m.group(2)},',
        texto
    )
    
    # Patrón: TG.insert_chart(fila, col, ...)
    texto = re.sub(
        r'TG\.insert_chart\((\d+),\s*(\d+),',
        lambda m: f'TG.insert_chart(OFFSET_FILTROS+{m.group(1)}, {m.group(2)},',
        texto
    )
    
    # Patrón: ['T+G', fila, col, fila, col] en referencias de gráficos
    texto = re.sub(
        r"\['T\+G',\s*(\d+),\s*(\d+),\s*(\d+),\s*(\d+)\]",
        lambda m: f"['T+G', OFFSET_FILTROS+{m.group(1)}, {m.group(2)}, OFFSET_FILTROS+{m.group(3)}, {m.group(4)}]",
        texto
    )
    
    return texto

# Aplicar reemplazos
lineas_actualizadas = [reemplazar_referencias(linea) for linea in lineas_despues]

# Reconstruir el archivo
nuevo_contenido = '\n'.join(lineas_antes + lineas_actualizadas)

# Guardar
with open(archivo, 'w', encoding='utf-8') as f:
    f.write(nuevo_contenido)

print(f"✅ Archivo actualizado: {archivo}")
print("📝 Se actualizaron las referencias de filas para usar OFFSET_FILTROS")

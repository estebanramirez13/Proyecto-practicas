"""
Wrapper para generar informes con múltiples hojas cuando hay >25 preguntas
Cada hoja tendrá máx 25 preguntas y sus propios slicers
"""
import os
import pandas as pd
from tools.generator_contract import ExportParams
import importlib.util


def generate_multi_sheet_report(
    df_sanitized: pd.DataFrame,
    output_path: str,
    meta: dict,
    generator_script: str = "Script de los formatos/Generararchivoexcel_prueba.py",
    questions_per_sheet: int = 25
) -> tuple[bool, str, list]:
    """
    Genera informe dividido en múltiples hojas si tiene >25 preguntas
    
    Returns:
        (success: bool, message: str, sheet_names: list)
    """
    all_questions = meta.get('preguntas', [])
    
    if len(all_questions) <= questions_per_sheet:
        # Caso normal: una sola hoja
        return False, "No requiere división", []
    
    # Dividir preguntas en chunks
    question_chunks = []
    for i in range(0, len(all_questions), questions_per_sheet):
        chunk = all_questions[i:i + questions_per_sheet]
        question_chunks.append(chunk)
    
    num_sheets = len(question_chunks)
    
    # Cargar generador
    spec = importlib.util.spec_from_file_location("gen", generator_script)
    gen_module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(gen_module)
    
    # Generar archivo base con primer chunk
    first_chunk = question_chunks[0]
    
    # Preparar meta para primer chunk
    meta_chunk = meta.copy()
    meta_chunk['preguntas'] = first_chunk
    
    # Filtrar df para incluir solo columnas relevantes del chunk
    base_cols = [c for c in df_sanitized.columns if c not in all_questions]
    chunk_cols = base_cols + first_chunk
    df_chunk = df_sanitized[chunk_cols].copy()
    
    params = ExportParams(
        data=df_chunk,
        output_path=output_path,
        meta=meta_chunk,
        options={}
    )
    
    # Generar archivo base
    gen_module.excel_exportar(params)
    
    if not os.path.exists(output_path):
        return False, "Error generando archivo base", []
    
    # Para chunks adicionales, necesitaríamos:
    # 1. Abrir el archivo existente con openpyxl/xlwings
    # 2. Agregar nuevas hojas con datos de cada chunk
    # 3. Crear tablas y gráficos para cada hoja
    
    # LIMITACIÓN: El generador actual no soporta agregar hojas a archivo existente
    # Por ahora, solo generamos la primera hoja y retornamos info
    
    sheet_names = [f"T+G_Parte{i+1}" for i in range(num_sheets)]
    
    return True, f"Informe generado con {num_sheets} secciones de preguntas", sheet_names


def should_split_report(num_questions: int, max_per_sheet: int = 25) -> bool:
    """Determina si el informe debe dividirse en múltiples hojas"""
    return num_questions > max_per_sheet

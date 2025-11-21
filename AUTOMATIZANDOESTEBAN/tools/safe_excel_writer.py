import pandas as pd
import xlsxwriter

def safe_write_countif_ratio(ws, row, col, pregunta, respuesta, n_estimado, formato, df_columns):
    # Escribe una fórmula COUNTIF/COUNTIFS en una celda segura
    # ws: worksheet, row: fila, col: columna, pregunta: columna de pregunta, respuesta: valor, n_estimado: divisor, formato: formato de celda, df_columns: columnas del DataFrame
    if pregunta in df_columns:
        if isinstance(respuesta, str) and respuesta.strip().lower() == 'no aplica':
            formula = f'=COUNTIF(TB[{pregunta}],"No Aplica")/COUNTA(TB[{pregunta}])'
        else:
            if isinstance(respuesta, str):
                respuesta_repr = f'"{respuesta}"'
            else:
                respuesta_repr = str(respuesta)
            formula = f'=COUNTIF(TB[{pregunta}],{respuesta_repr})/COUNTA(TB[{pregunta}])'
        ws.write_formula(row, col, formula, formato)
    else:
        ws.write(row, col, None, formato)

def safe_write_countif_count(ws, row, col, pregunta, respuesta, formato, df_columns):
    # ws: worksheet, row: fila, col: columna, pregunta: columna de pregunta, respuesta: valor, formato: formato de celda, df_columns: columnas del DataFrame
    if pregunta in df_columns:
        if isinstance(respuesta, str):
            respuesta_repr = f'"{respuesta}"'
        else:
            respuesta_repr = str(respuesta)
        formula = f'=COUNTIF(TB[{pregunta}],{respuesta_repr})'
        ws.write_formula(row, col, formula, formato)
    else:
        ws.write(row, col, None, formato)

def safe_write_correl(ws, row, col, pregunta1, pregunta2, formato, df_columns):
    # ws: worksheet, row: fila, col: columna, pregunta1/pregunta2: columnas, formato: formato de celda, df_columns: columnas del DataFrame
    if pregunta1 in df_columns and pregunta2 in df_columns:
        formula = f'=CORREL(TB[{pregunta1}],TB[{pregunta2}])'
        ws.write_formula(row, col, formula, formato)
    else:
        ws.write(row, col, None, formato)

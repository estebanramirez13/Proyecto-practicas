import xlwings as xw

app = xw.App(visible=False)
wb = app.books.open('TEST_ENDTOEND.xlsx')
wb.api.Application.CalculateFull()
ws = wb.sheets['T+G']

print('Verificando cálculos en T+G:')
print('=' * 60)

print('\n1. Nivel de Satisfacción General (Fila 17):')
print(f'   Fórmula I17: {ws.range("I17").formula}')
print(f'   Valor I17: {ws.range("I17").value}')

print('\n2. Nivel Escala 0:5 (Fila 18):')
print(f'   Fórmula I18: {ws.range("I18").formula}')
print(f'   Valor I18: {ws.range("I18").value}')

print('\n3. Verificando referencias (Fila 17 depende de):')
print(f'   R7: {ws.range("R7").value}')
print(f'   S7: {ws.range("S7").value}')
print(f'   T7: {ws.range("T7").value}')
print(f'   U7: {ws.range("U7").value}')
print(f'   V7: {ws.range("V7").value}')

print('\n4. Verificando tabla de Satisfacción General:')
for row in range(7, 12):
    values = ws.range(f'R{row}:V{row}').value
    print(f'   Fila {row}: {values}')

wb.close()
app.quit()

print('\n' + '=' * 60)
print('Análisis completo')

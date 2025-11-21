@echo off
echo ========================================
echo   GENERADOR DE INFORMES CON SLICERS
echo ========================================
echo.
echo 1. Cerrando Excel...
py cerrar_excel.py
echo.
echo 2. Esperando 3 segundos...
timeout /t 3 /nobreak > nul
echo.
echo 3. Iniciando aplicacion...
echo.
py -m streamlit run Cargue.py
pause

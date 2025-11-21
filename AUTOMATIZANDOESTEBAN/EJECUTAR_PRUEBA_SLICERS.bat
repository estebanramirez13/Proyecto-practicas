@echo off
cd /d "c:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN"

echo.
echo ================================================================================
echo GENERANDO ARCHIVO CON PIVOTTABLE + GETPIVOTDATA
echo ================================================================================
echo.

py scripts\generate_prueba_with_slicers.py

echo.
echo ================================================================================
echo PROCESO COMPLETADO
echo ================================================================================
echo.
pause

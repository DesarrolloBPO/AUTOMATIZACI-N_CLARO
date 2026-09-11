@echo off
REM Doble clic aqui para dejar el vigilante corriendo en este equipo.
REM El robot se pasa como argumento: cambia RPA1 por RPA2 o RPA3 segun el equipo.
cd /d "%~dp0"
title Vigilante RPA1
python vigilante.py RPA1
echo.
echo El vigilante se detuvo. Revisa el mensaje de arriba.
pause

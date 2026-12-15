@echo off
REM ====================================================================
REM  chequear.bat  -  Solo comprueba la licencia (no instala nada).
REM ====================================================================
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Instalar.ps1" -Chequear

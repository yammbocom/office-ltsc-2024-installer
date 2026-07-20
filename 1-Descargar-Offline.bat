@echo off
REM ====================================================================
REM  1-Descargar-Offline.bat
REM  Ejecuta ESTO UNA SOLA VEZ en una PC con internet para descargar
REM  los binarios de Office a la subcarpeta  .\Office\Data
REM  Despues copia TODA esta carpeta al USB. En las demas PCs, usa
REM  Install-Office.bat y se instalara SIN volver a descargar nada.
REM ====================================================================
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-Office.ps1" -Download

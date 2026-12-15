@echo off
REM ====================================================================
REM  1-Descargar-Offline.bat
REM  Ejecuta ESTO UNA SOLA VEZ en una PC con internet para descargar
REM  los binarios de Office a la subcarpeta  .\Office\Data
REM  Despues copia TODA esta carpeta al USB y ahi usa Instalar-Office.bat
REM  (ya no descargara nada y activara automaticamente).
REM ====================================================================
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Instalar.ps1" -Download

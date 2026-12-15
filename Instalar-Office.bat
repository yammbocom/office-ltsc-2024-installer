@echo off
REM ====================================================================
REM  Instalar-Office.bat  -  Doble clic y listo (todo automatico).
REM  Instala Office LTSC 2024 y lo activa. No hay nada que elegir.
REM  Opcional: arrastra/edita argumentos abajo si quieres otra cosa.
REM ====================================================================
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Instalar.ps1"

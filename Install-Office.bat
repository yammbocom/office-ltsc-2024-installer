@echo off
REM ====================================================================
REM  Install-Office.bat  -  Doble clic para instalar Office desatendido.
REM  Instala ProPlus + Visio + Project 2024 (es-es, 64-bit) via ODT.
REM  Se auto-eleva a administrador. Para activar, edita la linea de abajo
REM  y agrega  -Mak "TU-CLAVE"  o  -KmsHost tu.servidor.kms
REM ====================================================================
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-Office.ps1"

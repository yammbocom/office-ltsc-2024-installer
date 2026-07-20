@echo off
REM ====================================================================
REM  install.bat  -  Instala Y activa Office desde CMD (un solo comando).
REM
REM  FORMAS DE USAR (desde CMD, en esta carpeta):
REM    install.bat                          Instala. Activa si existe licencia.txt
REM    install.bat -Mak "TU-CLAVE-MAK"       Instala y activa con esa clave
REM    install.bat -KmsHost kms.dominio.local  Instala y activa por KMS
REM
REM  El script de PowerShell se auto-eleva a administrador.
REM ====================================================================
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-Office.ps1" %*

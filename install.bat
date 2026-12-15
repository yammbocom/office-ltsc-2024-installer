@echo off
REM ====================================================================
REM  install.bat  -  Uso desde CMD. Instala, activa y verifica.
REM
REM    install.bat                        Todo automatico (Ohook)
REM    install.bat -Activar Mak -Mak "CLAVE"   Activar con tu clave MAK
REM    install.bat -Activar Kms -KmsHost host  Activar por KMS
REM    install.bat -Activar Ninguna       Solo instalar
REM    install.bat -Download              Solo pre-descargar para USB
REM ====================================================================
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Instalar.ps1" %*

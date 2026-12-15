@echo off
setlocal
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Imprimir-PDF.ps1" %*
endlocal

@echo off
setlocal
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Imprimir-DOCX.ps1" %*
endlocal

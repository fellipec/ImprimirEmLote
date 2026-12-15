@echo off
setlocal
set "DEST=%APPDATA%\Microsoft\Windows\SendTo"
del "%DEST%\Imprimir DOCX.cmd" 2>nul
del "%DEST%\Imprimir-DOCX.ps1" 2>nul
del "%DEST%\Imprimir PDF.cmd" 2>nul
del "%DEST%\Imprimir-PDF.ps1" 2>nul
echo Opcoes removidas do menu Enviar para.
pause

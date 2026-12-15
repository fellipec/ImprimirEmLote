@echo off
setlocal
set "DEST=%APPDATA%\Microsoft\Windows\SendTo"
if not exist "%DEST%" mkdir "%DEST%"
copy /Y "%~dp0Imprimir-DOCX.ps1" "%DEST%\Imprimir-DOCX.ps1" >nul
copy /Y "%~dp0Imprimir DOCX.cmd" "%DEST%\Imprimir DOCX.cmd" >nul
copy /Y "%~dp0Imprimir-PDF.ps1" "%DEST%\Imprimir-PDF.ps1" >nul
copy /Y "%~dp0Imprimir PDF.cmd" "%DEST%\Imprimir PDF.cmd" >nul
if errorlevel 1 (
  echo Ocorreu um erro ao instalar. Verifique as permissoes.
  pause
  exit /b 1
)
echo Instalado!
echo Selecione arquivos DOCX ou PDF, clique com o botao direito e escolha:
echo Mostrar mais opcoes ^> Enviar para ^> Imprimir DOCX ou Imprimir PDF.
pause

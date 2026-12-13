@echo off
setlocal
cd /d "%~dp0"
if not exist "%~dp0organizar_fotos.ps1" (
  echo Nao foi encontrado o ficheiro organizar_fotos.ps1 junto a este .bat.
  pause
  exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0organizar_fotos.ps1"
if errorlevel 1 (
  echo.
  echo Ocorreu um erro ao executar o programa.
  pause
)
endlocal

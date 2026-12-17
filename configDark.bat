@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title configDark - Modo oscuro Snipe-IT
cd /d "%~dp0"

set "DEFAULT_URL=http://192.168.0.10"
echo ==========================================
echo   CONFIG DARK - SNIPE-IT (A MEDIDA)
echo ==========================================
echo.
set "SNIPE_URL="
set /p "SNIPE_URL=Direccion Snipe-IT [Enter = %DEFAULT_URL%]: "
if not defined SNIPE_URL set "SNIPE_URL=%DEFAULT_URL%"
echo %SNIPE_URL%| findstr /I /B "http" >nul || set "SNIPE_URL=http://%SNIPE_URL%"

set "CSSFILE=%~dp0darkmode-snipe.css"
if not exist "%CSSFILE%" (
  echo [ERROR] No se encuentra darkmode-snipe.css en la carpeta.
  pause
  exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-Content -LiteralPath '%CSSFILE%' -Raw -Encoding UTF8 | Set-Clipboard; Write-Host '[OK] CSS dark copiado al portapapeles.' -ForegroundColor Green"

echo.
echo Archivo CSS: %CSSFILE%
echo.
echo PASOS (manual, seguro):
echo   1. Inicia sesion en Snipe-IT como admin.
echo   2. Ve a Admin ^> Branding (Configuracion de marca).
echo   3. Pega el CSS en el campo "Custom CSS" (ya esta en el portapapeles).
echo   4. Guarda cambios y recarga la pagina.
echo.
echo Abriendo pagina de Branding...
start "" "%SNIPE_URL%/admin/branding"
echo.
pause
endlocal

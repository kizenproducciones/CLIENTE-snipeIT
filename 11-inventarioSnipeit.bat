@echo off
setlocal EnableExtensions
cd /d "%~dp0"

REM ==========================================================
REM 11-inventarioSnipeit.bat
REM Recolecta inventario COMPLETO del equipo y lo sube a Snipe-IT.
REM - Sin token: solo genera reporte local (no toca Snipe-IT)
REM - Con token: crea/actualiza el activo en Snipe-IT via API (sin borrar nada)
REM
REM Uso:
REM   11-inventarioSnipeit.bat                 -> solo reporte (o usa token configurado)
REM   11-inventarioSnipeit.bat TOKEN_API       -> sube/actualiza en Snipe-IT
REM
REM Requiere: PowerShell 5.1+ (incluido en Windows 10/11)
REM Copiar este .bat y 11-inventarioSnipeit.ps1 juntos al equipo y ejecutarlo.
REM ==========================================================

REM ---- CONFIGURACION (editar antes de distribuir) ----
set "SNIPE_URL=http://192.168.0.10"
set "SNIPE_TOKEN="
set "CRED_TOKEN_SRC="
REM Si existen credenciales descomprimidas en credenciales\, se usan automaticamente
if exist "%~dp0credenciales\snipe_url.txt" (
  for /f "usebackq tokens=* delims=" %%A in ("%~dp0credenciales\snipe_url.txt") do if not defined _URLSET ( set "SNIPE_URL=%%A" & set "_URLSET=1" )
)
if exist "%~dp0credenciales\snipe_token.txt" (
  for /f "usebackq tokens=* delims=" %%A in ("%~dp0credenciales\snipe_token.txt") do if not defined _TOKSET ( set "SNIPE_TOKEN=%%A" & set "_TOKSET=1" & set "CRED_TOKEN_SRC=credenciales\snipe_token.txt" )
)
REM ----------------------------------------------------

REM Permite pasar el token como 1er argumento (sobrescribe lo anterior)
if not "%~1"=="" (
  set "SNIPE_TOKEN=%~1"
  set "CRED_TOKEN_SRC="
)

set "PS1=%~dp011-inventarioSnipeit.ps1"
if not exist "%PS1%" (
  echo [ERROR] No se encuentra: %PS1%
  echo Copie 11-inventarioSnipeit.bat y 11-inventarioSnipeit.ps1 juntos.
  pause
  exit /b 1
)

echo.
echo === INVENTARIO DE EQUIPO -^> SNIPE-IT ===
echo Equipo: %COMPUTERNAME%
echo Snipe : %SNIPE_URL%
if not "%CRED_TOKEN_SRC%"=="" echo Token : cargado desde %CRED_TOKEN_SRC%
if "%SNIPE_TOKEN%"=="" (
  echo.
  echo Ingrese el token API de Snipe-IT para subir el inventario.
  echo ^(Enter = solo generar reporte local, sin subir a Snipe-IT^)
  for /f "usebackq delims=" %%T in (`powershell -NoProfile -Command "[Console]::Out.Write((Read-Host 'Token API').Trim())"`) do set "SNIPE_TOKEN=%%T"
)
echo.
if "%SNIPE_TOKEN%"=="" (
  echo Modo  : SOLO REPORTE LOCAL ^(sin token^)
) else (
  echo Modo  : SUBIR/ACTUALIZAR en Snipe-IT via API
)
echo.

set "SNIPE_URL=%SNIPE_URL%"
set "SNIPE_TOKEN=%SNIPE_TOKEN%"
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%" -SnipeUrl "%SNIPE_URL%"
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
  echo [OK] Proceso finalizado.
) else (
  echo [ERROR] El proceso termino con errores. Codigo: %RC%
)
echo Los reportes locales quedan en: %~dp0reportes_inventario\
echo.
echo Abriendo %SNIPE_URL% ...
start "" "%SNIPE_URL%"
echo.
pause
exit /b %RC%
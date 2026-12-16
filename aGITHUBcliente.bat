@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"

REM ============================================================
REM  CONFIGURACION DEL REPOSITORIO
REM ============================================================
set "REPO_URL=https://github.com/kizenproducciones/CLIENTE-snipeIT.git"
set "WEB_URL=https://github.com/kizenproducciones/CLIENTE-snipeIT"
set "BRANCH=main"
set "COMMIT_MSG=Actualiza cliente SNIPE (recolector de inventario)"
REM ============================================================

set "BASE=%~dp0"
if "%BASE:~-1%"=="\" set "BASE=%BASE:~0,-1%"
set "CRYPTO=%BASE%\credenciales-crypto.ps1"

if /i "%~1"=="descomprimir" goto :DESCIFRAR
if /i "%~1"=="-d" goto :DESCIFRAR

title aGITHUBcliente - SNIPE-CLIENTE
echo ======================================================================
echo  aGITHUBcliente - Subir SNIPE-CLIENTE a GitHub
echo ======================================================================
echo  Carpeta local : %BASE%
echo  Repositorio   : %REPO_URL%
echo  Rama          : %BRANCH%
echo ======================================================================
echo.

if not exist "%CRYPTO%" (
  echo [ERROR] Falta credenciales-crypto.ps1 junto a este .bat.
  pause
  exit /b 1
)
where git >nul 2>&1
if errorlevel 1 (
  echo [ERROR] Git no esta instalado o no esta en PATH.
  pause
  exit /b 1
)

echo [1/4] Revisando carpeta credenciales...
if not exist "%BASE%\credenciales" mkdir "%BASE%\credenciales"
powershell -NoProfile -ExecutionPolicy Bypass -File "%CRYPTO%" -Mode protect -Dir "%BASE%\credenciales"
set "RC=!ERRORLEVEL!"
if "!RC!"=="3" (
  echo.
  echo [ERROR] No se pudo preparar el cifrado de credenciales. Subida cancelada.
  pause
  exit /b 1
)
if "!RC!"=="2" (
  echo [INFO] Sin credenciales para cifrar; se subira el cliente sin credenciales.
) else (
  if exist "%BASE%\credenciales\credenciales.enc" (
    echo [OK] Credenciales protegidas: credenciales\credenciales.enc
  ) else (
    echo [ERROR] No se genero credenciales\credenciales.enc. Subida cancelada.
    pause
    exit /b 1
  )
)

echo.
echo [2/4] Clonando repositorio en carpeta temporal...
set "WORK=%TEMP%\snipe_cliente_github_push"
if exist "%WORK%" rmdir /s /q "%WORK%"
git clone --branch "%BRANCH%" --single-branch "%REPO_URL%" "%WORK%" >nul 2>&1
if errorlevel 1 (
  echo [ERROR] No se pudo clonar %REPO_URL% ^(rama %BRANCH%^).
  echo Verifica conexion y permisos: gh auth status / gh auth login
  pause
  exit /b 1
)

echo.
echo [3/4] Sincronizando carpeta completa...
robocopy "%BASE%" "%WORK%" /MIR /XD ".git" "credenciales" "reportes_inventario" /NFL /NDL /NJH /NJS /NP >nul
set "RRC=!ERRORLEVEL!"
if !RRC! GEQ 8 (
  echo [ERROR] Error copiando archivos ^(robocopy codigo !RRC!^).
  rmdir /s /q "%WORK%"
  pause
  exit /b 1
)

REM --- Solo se copian los archivos permitidos de credenciales y reportes ---
if exist "%WORK%\credenciales" rmdir /s /q "%WORK%\credenciales"
mkdir "%WORK%\credenciales" >nul
if exist "%BASE%\credenciales\LEEME.txt" copy /Y "%BASE%\credenciales\LEEME.txt" "%WORK%\credenciales\LEEME.txt" >nul
if exist "%BASE%\credenciales\credenciales.enc" copy /Y "%BASE%\credenciales\credenciales.enc" "%WORK%\credenciales\credenciales.enc" >nul

if exist "%WORK%\reportes_inventario" rmdir /s /q "%WORK%\reportes_inventario"
mkdir "%WORK%\reportes_inventario" >nul
if exist "%BASE%\reportes_inventario\.gitkeep" copy /Y "%BASE%\reportes_inventario\.gitkeep" "%WORK%\reportes_inventario\.gitkeep" >nul

if exist "%BASE%\README-CLIENTE.md" copy /Y "%BASE%\README-CLIENTE.md" "%WORK%\README.md" >nul

pushd "%WORK%"
git add -A

REM --- Seguridad: ningun archivo en claro dentro de credenciales/ en staging ---
set "BADCRED="
for /f "usebackq delims=" %%F in (`git diff --cached --name-only -- credenciales`) do (
  if /i not "%%F"=="credenciales/LEEME.txt" if /i not "%%F"=="credenciales/credenciales.enc" set "BADCRED=%%F"
)
if defined BADCRED (
  echo.
  echo [ERROR] Credencial en claro detectada en staging: !BADCRED!
  echo Subida cancelada. Revise credenciales\ y .gitignore.
  popd
  rmdir /s /q "%WORK%"
  pause
  exit /b 1
)

REM --- Seguridad: bloquear secretos/archivos sensibles fuera de lo permitido ---
set "BADFILE="
for /f "usebackq delims=" %%F in (`git diff --cached --name-only`) do (
  set "_F=%%F"
  echo(!_F!| findstr /I /B /C:"credenciales/" >nul
  if errorlevel 1 (
    for /f "usebackq delims=" %%X in (`powershell -NoProfile -Command "$n='%%~nxF'; $p='%%F'; if($n -match '^(^\.env$|\.env\..+|.*\.env)$' -or $n -match 'token.*\.txt$|secret|\.key$|\.pem$|\.pfx$|\.p12$|\.cer$|\.crt$|\.der$|\.jks$|\.keystore$'){Write-Output $p}"`) do set "BADFILE=%%X"
  )
)
if defined BADFILE (
  echo.
  echo [ERROR] Archivo sensible detectado en staging: !BADFILE!
  echo Subida cancelada. Revise el contenido y el .gitignore.
  popd
  rmdir /s /q "%WORK%"
  pause
  exit /b 1
)

REM --- Seguridad: bloquear archivos grandes (>50 MB) ---
set "BIGFILE="
for /f "usebackq delims=" %%F in (`git diff --cached --name-only`) do (
  if exist "%%F" (
    for %%S in ("%%F") do (
      if %%~zS GTR 52428800 set "BIGFILE=%%F (%%~zS bytes)"
    )
  )
)
if defined BIGFILE (
  echo.
  echo [ERROR] Archivo demasiado grande en staging ^(^>50 MB^): !BIGFILE!
  echo Subida cancelada.
  popd
  rmdir /s /q "%WORK%"
  pause
  exit /b 1
)

REM --- Identidad para el commit ---
git config user.name >nul 2>&1
if errorlevel 1 git config user.name "kizenproducciones"
git config user.email >nul 2>&1
if errorlevel 1 git config user.email "kizenproducciones@gmail.com"

git diff --cached --quiet
if not errorlevel 1 (
  echo.
  echo [INFO] No hay cambios para subir; GitHub ya esta actualizado.
  popd
  rmdir /s /q "%WORK%"
  echo Repositorio: %WEB_URL%
  echo Abriendo repositorio...
  start "" "%WEB_URL%"
  pause
  exit /b 0
)

echo.
echo Archivos que se subiran:
git diff --cached --name-status
echo.
set "RESP="
set /p "RESP=Subir a GitHub ahora? (S/N) [S]: "
if /i "!RESP!"=="N" (
  echo [INFO] Cancelado por el usuario. No se subio nada.
  popd
  rmdir /s /q "%WORK%"
  pause
  exit /b 0
)

echo.
set "MSG_IN="
set /p "MSG_IN=Texto del commit [Enter = %COMMIT_MSG%]: "
if not "!MSG_IN!"=="" set "COMMIT_MSG=!MSG_IN!"

git commit -m "!COMMIT_MSG!" >nul
if errorlevel 1 (
  echo [ERROR] Fallo git commit.
  popd
  rmdir /s /q "%WORK%"
  pause
  exit /b 1
)

echo.
echo [4/4] Subiendo a GitHub...
git push origin "%BRANCH%"
if errorlevel 1 (
  echo.
  echo [ERROR] Fallo git push. Verifica credenciales de GitHub ^(gh auth status^).
  popd
  echo Se conserva la copia temporal: %WORK%
  pause
  exit /b 1
)
for /f %%H in ('git rev-parse --short HEAD') do set "HASH=%%H"
popd
rmdir /s /q "%WORK%"

echo.
echo ======================================================================
echo  [OK] Repositorio actualizado.
echo  Commit : !HASH!
echo  URL    : %WEB_URL%
echo ======================================================================
echo.
echo Abriendo repositorio...
start "" "%WEB_URL%"
pause
exit /b 0

:DESCIFRAR
title aGITHUBcliente - Descifrar credenciales
echo ======================================================================
echo  Descifrar credenciales - SNIPE-CLIENTE
echo ======================================================================
echo  Carpeta : %BASE%
echo ======================================================================
echo.
if not exist "%CRYPTO%" (
  echo [ERROR] Falta credenciales-crypto.ps1 junto a este .bat.
  pause
  exit /b 1
)
if not exist "%BASE%\credenciales\credenciales.enc" (
  echo [INFO] No existe credenciales\credenciales.enc en esta carpeta.
  echo        Descargue/clone el repositorio completo para obtenerlo.
  pause
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%CRYPTO%" -Mode unprotect -Dir "%BASE%\credenciales"
set "RC=!ERRORLEVEL!"
echo.
if "!RC!"=="0" (
  echo [OK] Credenciales descomprimidas en: %BASE%\credenciales\
  echo      Si existe credenciales\snipe_token.txt, 11-inventarioSnipeit.bat lo usara automaticamente.
) else (
  echo [ERROR] No se pudieron descifrar las credenciales.
)
pause
exit /b !RC!

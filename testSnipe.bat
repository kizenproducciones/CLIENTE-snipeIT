@echo off
setlocal
cd /d "%~dp0"

set "DEFAULT_URL=http://192.168.0.10"
echo ==========================================
echo   TEST SNIPE CLIENTE
echo ==========================================
echo.
set "SNIPE_URL="
set /p "SNIPE_URL=Direccion Snipe-IT [Enter = %DEFAULT_URL%]: "
if not defined SNIPE_URL set "SNIPE_URL=%DEFAULT_URL%"

echo %SNIPE_URL%| findstr /I /B "http" >nul || set "SNIPE_URL=http://%SNIPE_URL%"

echo.
echo [1/3] Probando conectividad...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$u=[uri]'%SNIPE_URL%'; $port=if($u.IsDefaultPort){80}else{$u.Port}; $h=$u.Host; $r=Test-NetConnection -ComputerName $h -Port $port -WarningAction SilentlyContinue; if($r.TcpTestSucceeded){Write-Host ('[OK] ' + $h + ':' + $port + ' accesible') -ForegroundColor Green}else{Write-Host ('[WARN] ' + $h + ':' + $port + ' no accesible') -ForegroundColor Yellow}"

echo.
echo [2/3] Prueba de inventario local (sin token = solo reporte)
set "RUNINV="
set /p "RUNINV=Ejecutar 11-inventarioSnipeit.bat ahora? (S/N) [N]: "
if /I "%RUNINV%"=="S" (
  echo.
  echo Cuando pida token, presiona Enter para modo solo reporte local.
  call "%~dp011-inventarioSnipeit.bat"
)

echo.
echo [3/3] Abriendo %SNIPE_URL% ...
start "" "%SNIPE_URL%"
echo.
echo Listo.
pause
endlocal

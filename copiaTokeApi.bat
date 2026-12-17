@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title copiaTokeApi - Copiar token API a memoria

REM Busca el token en rutas portables (cliente/servidor)
set "TOKENFILE="
if exist "%~dp0credenciales\snipe_token.txt" set "TOKENFILE=%~dp0credenciales\snipe_token.txt"
if not defined TOKENFILE if exist "%~dp0reportes_red\apitoken.txt" set "TOKENFILE=%~dp0reportes_red\apitoken.txt"
if not defined TOKENFILE if exist "C:\DESARROLLO\APPS\SNIPE\reportes_red\apitoken.txt" set "TOKENFILE=C:\DESARROLLO\APPS\SNIPE\reportes_red\apitoken.txt"

if not defined TOKENFILE (
  echo [ERROR] No se encontro el archivo de token.
  echo Buscado en:
  echo   - %~dp0credenciales\snipe_token.txt
  echo   - %~dp0reportes_red\apitoken.txt
  echo   - C:\DESARROLLO\APPS\SNIPE\reportes_red\apitoken.txt
  pause
  exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass -Command "$t = (Get-Content -LiteralPath '%TOKENFILE%' -Raw -Encoding UTF8).Trim(); if([string]::IsNullOrWhiteSpace($t)){ exit 2 }; Set-Clipboard -Value $t; exit 0"
if errorlevel 2 (
  echo [ERROR] El archivo de token esta vacio: %TOKENFILE%
  pause
  exit /b 1
)
if errorlevel 1 (
  echo [ERROR] No se pudo copiar el token desde: %TOKENFILE%
  pause
  exit /b 1
)

echo token en memoria (desde %TOKENFILE%)
exit /b 0

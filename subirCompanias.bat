@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title subirCompanias - Cargar companias en Snipe-IT
echo.
echo  Cargando asistente para subir companias a Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:SUBIRCOMPANIAS_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# subirCompanias.bat (bloque PowerShell embebido)
# Crea/actualiza companias en Snipe-IT.
# No sube nada sin confirmacion.
# ============================================================

$ErrorActionPreference = 'Stop'
try { $raw = $Host.UI.RawUI; $raw.BackgroundColor = 'Black'; $raw.ForegroundColor = 'White'; Clear-Host } catch {}

function Write-Title($text) { Write-Host ''; Write-Host ('=' * 78) -ForegroundColor Cyan; Write-Host ("  {0}" -f $text) -ForegroundColor Cyan; Write-Host ('=' * 78) -ForegroundColor Cyan }
function Write-Section($text) { Write-Host ''; Write-Host ("--- {0} ---" -f $text) -ForegroundColor Yellow }
function Write-Ok($text) { Write-Host ("  [OK] {0}" -f $text) -ForegroundColor Green }
function Write-Warn($text) { Write-Host ("  [AVISO] {0}" -f $text) -ForegroundColor Red -BackgroundColor White }
function Write-Err($text) { Write-Host ("  [ERROR] {0}" -f $text) -ForegroundColor Red -BackgroundColor White }
function Write-Info($text) { Write-Host ("  {0}" -f $text) -ForegroundColor Gray }

function Read-TextFile($path) { if (-not $path -or -not (Test-Path -LiteralPath $path)) { return $null }; $v = Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction SilentlyContinue; if ($null -eq $v) { return $null }; return $v.Trim() }
function Get-ScriptDir { if ($global:SUBIRCOMPANIAS_BAT) { return (Split-Path -Parent $global:SUBIRCOMPANIAS_BAT) }; if ($PSScriptRoot) { return $PSScriptRoot }; return (Get-Location).Path }
function Normalize-Url($url) { if (-not $url) { return $null }; $u = $url.Trim(); if (-not $u) { return $null }; if ($u -notmatch '^https?://') { $u = 'http://' + $u }; return $u.TrimEnd('/') }
function Invoke-Snipe { param([string]$Method,[string]$Uri,[hashtable]$Headers,$Body=$null) $params=@{Method=$Method;Uri=$Uri;Headers=$Headers;ContentType='application/json; charset=utf-8';UseBasicParsing=$true}; if($null -ne $Body){$params.Body=($Body|ConvertTo-Json -Depth 8 -Compress)}; return Invoke-RestMethod @params }
function Get-SnipeAll($baseUrl,$headers,$endpoint,$search){ $rows=@(); $url = ($baseUrl.TrimEnd('/') + $endpoint + '?limit=500&offset=0'); if($search){$url=$url + '&search=' + [uri]::EscapeDataString($search)}; $res=Invoke-Snipe -Method GET -Uri $url -Headers $headers; if($res -and $res.rows){$rows+=@($res.rows)} elseif($res -is [System.Array]){$rows+=@($res)}; return $rows }
function Get-SnipeErrorMessage($res){ if(-not $res){return 'respuesta vacia'}; if($res.messages){ if($res.messages -is [string]){return $res.messages}; try { return ($res.messages | ConvertTo-Json -Compress -Depth 6) } catch { return [string]$res.messages } }; return 'error desconocido' }
function Read-Required($prompt){ while($true){ $v=Read-Host $prompt; if($v -and $v.Trim()){return $v.Trim()}; Write-Warn "Este campo es obligatorio." } }
function Read-Optional($prompt){ $v=Read-Host $prompt; if($v -and $v.Trim()){return $v.Trim()}; return $null }

function Find-CompanyByName($baseUrl,$headers,$name){
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/companies' $name
    $n = $name.Trim().ToLowerInvariant()
    foreach($c in @($all)){ if($c.name -and $c.name.ToString().Trim().ToLowerInvariant() -eq $n){ return $c } }
    return $null
}

# MAIN
$ErrorActionPreference = 'SilentlyContinue'
Write-Title "SUBIR COMPANIAS A SNIPE-IT"
$scriptDir = Get-ScriptDir
Write-Host ("  Equipo : {0}" -f $env:COMPUTERNAME)
Write-Host ("  Usuario: {0}" -f $env:USERNAME)
Write-Host ("  Fecha  : {0}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))

$cfgUrl = Normalize-Url $env:SNIPEIT_URL
$cfgToken = $env:SNIPEIT_TOKEN
if (-not $cfgUrl)  { $cfgUrl = Normalize-Url (Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_url.txt')) }
if (-not $cfgToken) { $cfgToken = Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_token.txt') }
if (-not $cfgUrl)  { $cfgUrl = Normalize-Url (Read-TextFile (Join-Path $scriptDir 'config\snipe_url.txt')) }
if (-not $cfgToken) { $cfgToken = Read-TextFile (Join-Path $scriptDir 'config\snipe_token.txt') }

Write-Section "CONFIGURACION SNIPE-IT"
if (-not $cfgUrl) {
    $inputUrl = Read-Host "  Ingrese URL de Snipe-IT [Enter = http://192.168.0.10]"
    if (-not $inputUrl -or -not $inputUrl.Trim()) { $inputUrl = 'http://192.168.0.10' }
    $cfgUrl = Normalize-Url $inputUrl
}
if (-not $cfgToken) {
    $sec = Read-Host "  Ingrese token API de Snipe-IT (se mostrara en pantalla)"
    $cfgToken = if ($sec) { $sec.Trim() } else { $null }
}
if (-not $cfgUrl -or -not $cfgToken) { Write-Err "Falta URL o token. No se puede continuar."; exit 1 }

$baseUrl = $cfgUrl.TrimEnd('/')
$headers = @{ 'Authorization' = "Bearer $cfgToken"; 'Accept' = 'application/json'; 'Content-Type' = 'application/json' }

Write-Section "PRUEBA DE CONEXION"
try {
    $me = Invoke-Snipe -Method 'GET' -Uri "$baseUrl/api/v1/users/me" -Headers $headers
    $meName = $null
    if ($me) { $meName = $me.username; if (-not $meName) { $meName = $me.name } }
    if ($meName) { Write-Ok "Conectado a Snipe-IT como: $meName" } else { Write-Ok "Conexion API OK." }
} catch {
    Write-Err ("No se pudo conectar a Snipe-IT: {0}" -f $_.Exception.Message); exit 1
}

Write-Section "COMPANIAS EXISTENTES"
try {
    $existing = @(Get-SnipeAll $baseUrl $headers '/api/v1/companies' $null)
    if ($existing.Count -eq 0) { Write-Info "No hay companias registradas." }
    else { foreach($c in $existing){ Write-Host ("  [{0}] {1}" -f $c.id, $c.name) } }
} catch { Write-Warn "No se pudo listar companias existentes." }

$results = @()
while ($true) {
    Write-Section "DATOS DE LA COMPANIA"
    Write-Info "Campos marcados con * son obligatorios."
    $name  = Read-Required "  * Nombre de la compania"
    $email = Read-Optional "    Email (opcional)"
    $phone = Read-Optional "    Telefono (opcional)"
    $fax   = Read-Optional "    Fax (opcional)"
    $notes = Read-Optional "    Notas (opcional)"

    Write-Section "RESUMEN COMPANIA"
    Write-Host ("  Nombre  : {0}" -f $name)
    Write-Host ("  Email   : {0}" -f $(if($email){$email}else{'(vacio)'}))
    Write-Host ("  Telefono: {0}" -f $(if($phone){$phone}else{'(vacio)'}))
    Write-Host ("  Fax     : {0}" -f $(if($fax){$fax}else{'(vacio)'}))
    Write-Host ("  Notas   : {0}" -f $(if($notes){$notes}else{'(vacio)'}))

    $confirm = Read-Host "  Subir esta compania a Snipe-IT? [S/N] (default: N)"
    if (-not $confirm) { $confirm = 'N' }
    if ($confirm.Trim().ToUpperInvariant() -notin @('S','SI','Y','YES')) {
        Write-Info "Compania omitida (no confirmada)."
        $results += [PSCustomObject]@{ Nombre=$name; Accion='omitida'; SnipeId=''; Detalle='no confirmada' }
    } else {
        try {
            $found = Find-CompanyByName $baseUrl $headers $name
            $body = @{ name = $name }
            if ($email) { $body.email = $email }
            if ($phone) { $body.phone = $phone }
            if ($fax) { $body.fax = $fax }
            if ($notes) { $body.notes = $notes }

            if ($found -and $found.id) {
                $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/companies/{0}" -f $found.id) -Headers $headers -Body $body
                if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
                Write-Ok ("Compania actualizada en Snipe-IT (ID: {0})" -f $found.id)
                $results += [PSCustomObject]@{ Nombre=$name; Accion='actualizada'; SnipeId=$found.id; Detalle='' }
            } else {
                $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/companies" -Headers $headers -Body $body
                if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
                $id = $null
                if ($res -and $res.payload -and $res.payload.id) { $id = $res.payload.id }
                elseif ($res -and $res.id) { $id = $res.id }
                Write-Ok ("Compania creada en Snipe-IT (ID: {0})" -f $(if($id){$id}else{'(sin id devuelto)'}))
                $results += [PSCustomObject]@{ Nombre=$name; Accion='creada'; SnipeId=$id; Detalle='' }
            }
        } catch {
            $msg = $_.Exception.Message
            if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $msg = $msg + " | " + $_.ErrorDetails.Message }
            Write-Err ("Fallo al subir compania: {0}" -f $msg)
            $results += [PSCustomObject]@{ Nombre=$name; Accion='error'; SnipeId=''; Detalle=$msg }
        }
    }

    $again = Read-Host "  Desea cargar otra compania? [S/N] (default: N)"
    if (-not $again) { $again = 'N' }
    if ($again.Trim().ToUpperInvariant() -notin @('S','SI','Y','YES')) { break }
}

Write-Section "RESUMEN"
if ($results.Count -eq 0) { Write-Info "No se realizaron acciones." }
else {
    $results | Select-Object Nombre, Accion, SnipeId, Detalle | Format-Table -AutoSize -Wrap
    $okCount = @($results | Where-Object { $_.Accion -match 'creada|actualizada' }).Count
    $omitCount = @($results | Where-Object { $_.Accion -eq 'omitida' }).Count
    $errCount = @($results | Where-Object { $_.Accion -eq 'error' }).Count
    Write-Host ("  Creadas/actualizadas: {0}" -f $okCount) -ForegroundColor Green
    Write-Host ("  Omitidas            : {0}" -f $omitCount) -ForegroundColor DarkYellow
    Write-Host ("  Errores             : {0}" -f $errCount) -ForegroundColor Red
}
Write-Host ''
Write-Info "Si la compania ya existe (mismo nombre), el script intentara actualizarla."
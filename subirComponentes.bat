@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title subirComponentes - Cargar componentes en Snipe-IT
echo.
echo  Cargando asistente para subir componentes a Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:SUBIRCOMPONENTES_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

function Write-Title($text) {
    Write-Host ''
    Write-Host ('=' * 78) -ForegroundColor Cyan
    Write-Host ("  {0}" -f $text) -ForegroundColor White
    Write-Host ('=' * 78) -ForegroundColor Cyan
}
function Write-Section($text) { Write-Host ''; Write-Host ("--- {0} ---" -f $text) -ForegroundColor Yellow }
function Write-Ok($text) { Write-Host ("  [OK] {0}" -f $text) -ForegroundColor Green }
function Write-Warn($text) { Write-Host ("  [AVISO] {0}" -f $text) -ForegroundColor Yellow }
function Write-Err($text) { Write-Host ("  [ERROR] {0}" -f $text) -ForegroundColor Red }
function Write-Info($text) { Write-Host ("  {0}" -f $text) -ForegroundColor Gray }

function Read-TextFile($path) { if (-not $path -or -not (Test-Path -LiteralPath $path)) { return $null }; $v = Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction SilentlyContinue; if ($null -eq $v) { return $null }; return $v.Trim() }
function Get-ScriptDir { if ($global:SUBIRCOMPONENTES_BAT) { return (Split-Path -Parent $global:SUBIRCOMPONENTES_BAT) }; if ($PSScriptRoot) { return $PSScriptRoot }; return (Get-Location).Path }
function Normalize-Url($url) { if (-not $url) { return $null }; $u = $url.Trim(); if (-not $u) { return $null }; if ($u -notmatch '^https?://') { $u = 'http://' + $u }; return $u.TrimEnd('/') }
function Invoke-Snipe { param([string]$Method,[string]$Uri,[hashtable]$Headers,$Body=$null) $params=@{Method=$Method;Uri=$Uri;Headers=$Headers;ContentType='application/json; charset=utf-8';UseBasicParsing=$true}; if($null -ne $Body){ $json = $Body|ConvertTo-Json -Depth 8 -Compress; $params.Body = [System.Text.Encoding]::UTF8.GetBytes($json) }; return Invoke-RestMethod @params }
function Get-SnipeAll($baseUrl,$headers,$endpoint,$search){ $rows=@(); $url = ($baseUrl.TrimEnd('/') + $endpoint + '?limit=500&offset=0'); if($search){$url=$url + '&search=' + [uri]::EscapeDataString($search)}; $res=Invoke-Snipe -Method GET -Uri $url -Headers $headers; if($res -and $res.rows){$rows+=@($res.rows)} elseif($res -is [System.Array]){$rows+=@($res)}; return $rows }
function Get-SnipeErrorMessage($res){ if(-not $res){return 'respuesta vacia'}; if($res.messages){ if($res.messages -is [string]){return $res.messages}; try { return ($res.messages | ConvertTo-Json -Compress -Depth 6) } catch { return [string]$res.messages } }; return 'error desconocido' }
function Read-Required($prompt){ while($true){ $v=Read-Host $prompt; if($v -and $v.Trim()){return $v.Trim()}; Write-Warn "Este campo es obligatorio." } }
function Read-Optional($prompt){ $v=Read-Host $prompt; if($v -and $v.Trim()){return $v.Trim()}; return $null }

function Find-ByName($items,$name){ $n=$name.Trim().ToLowerInvariant(); foreach($it in @($items)){ if($it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n){ return $it } } return $null }

function Ensure-Category($baseUrl,$headers,$name){
    $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/categories' $name)
    $found = Find-ByName $all $name
    if($found){
        $ct = ([string]$found.category_type).ToLower()
        if($ct -eq 'component' -or $ct -eq 'componente'){ return $found }
        # existe con otro tipo: crear/usar nombre tal cual no es seguro; avisar y devolver null
        return $null
    }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/categories" -Headers $headers -Body @{ name=$name; category_type='component' }
    if($res.status -eq 'success'){
        $payload = $res.payload
        if($payload -and $payload.id){ return $payload }
    }
    # reintentar busqueda
    $all2 = @(Get-SnipeAll $baseUrl $headers '/api/v1/categories' $name)
    return (Find-ByName $all2 $name)
}

function Show-ExistingComponents($baseUrl,$headers){
    Write-Section "COMPONENTES EXISTENTES (ultimos)"
    try {
        $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/components' $null)
        if(-not $all -or $all.Count -eq 0){ Write-Info "No hay componentes registrados."; return }
        $n = 0
        foreach($c in @($all)){
            $n++; if($n -gt 15){ break }
            $cat=''; if($c.category -and $c.category.name){ $cat = $c.category.name }
            Write-Host ("  - {0} (id={1}) qty={2} categoria={3}" -f $c.name, $c.id, $c.qty, $cat) -ForegroundColor DarkGray
        }
        if($all.Count -gt 15){ Write-Info ("... y {0} mas" -f ($all.Count - 15)) }
    } catch {
        Write-Warn "No se pudo listar componentes existentes."
    }
}

$scriptDir = Get-ScriptDir
$hostName = $env:COMPUTERNAME
$userName = $env:USERNAME

Write-Title "SUBIR COMPONENTES A SNIPE-IT"
Write-Host ("  Equipo : {0}" -f $hostName) -ForegroundColor Gray
Write-Host ("  Usuario: {0}" -f $userName) -ForegroundColor Gray
Write-Host ("  Fecha  : {0}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')) -ForegroundColor Gray

Write-Section "CONFIGURACION SNIPE-IT"
$cfgUrlFile = Join-Path $scriptDir 'credenciales\snipe_url.txt'
$cfgTokenFile = Join-Path $scriptDir 'credenciales\snipe_token.txt'
$defaultUrl = Read-TextFile $cfgUrlFile
if(-not $defaultUrl){ $defaultUrl = 'http://192.168.0.10' }
$urlInput = Read-Host ("  Ingrese URL de Snipe-IT [Enter = {0}]" -f $defaultUrl)
if(-not $urlInput -or -not $urlInput.Trim()){ $urlInput = $defaultUrl }
$baseUrl = Normalize-Url $urlInput

$token = Read-TextFile $cfgTokenFile
if($token){
    Write-Ok "Token cargado desde credenciales\snipe_token.txt"
} else {
    $token = Read-Host "  Ingrese token API de Snipe-IT (se mostrara en pantalla)"
    if($token){ $token = $token.Trim() }
}
if(-not $token){ Write-Err "Token vacio. No se puede continuar."; exit 1 }

$headers = @{ 'Authorization' = "Bearer $token"; 'Accept' = 'application/json' }

Write-Section "PRUEBA DE CONEXION"
try {
    $me = Invoke-Snipe -Method 'GET' -Uri "$baseUrl/api/v1/users/me" -Headers $headers
    $meName = $null
    if($me.name){ $meName=$me.name } elseif($me.username){ $meName=$me.username } else { $meName='usuario API' }
    Write-Ok "Conectado a Snipe-IT como: $meName"
} catch {
    Write-Err "No se pudo conectar a Snipe-IT. Revise URL/token."
    Write-Info ("Detalle: {0}" -f $_.Exception.Message)
    exit 1
}

Show-ExistingComponents $baseUrl $headers

$created = @(); $updated = @(); $skipped = @(); $failed = @()
while($true){
    Write-Section "DATOS DEL COMPONENTE"
    Write-Info "Campos marcados con * son obligatorios."
    $name = Read-Required "  * Nombre del componente"
    $qtyRaw = Read-Required "  * Cantidad (numero)"
    $qty = 0
    if(-not [int]::TryParse($qtyRaw, [ref]$qty) -or $qty -lt 0){ Write-Err "Cantidad invalida."; continue }
    $categoryName = Read-Required "  * Categoria del componente (se crea si no existe)"
    $serial = Read-Optional "    Serial (opcional)"
    $notes = Read-Optional "    Notas (opcional)"

    $category = $null
    try { $category = Ensure-Category $baseUrl $headers $categoryName } catch { Write-Err ("No se pudo resolver categoria: {0}" -f $_.Exception.Message); continue }
    if(-not $category -or -not $category.id){
        Write-Err "No se pudo crear/encontrar una categoria tipo componente con ese nombre."
        continue
    }

    Write-Host ''
    Write-Host "  --- RESUMEN COMPONENTE ---" -ForegroundColor Cyan
    Write-Host ("  Nombre   : {0}" -f $name)
    Write-Host ("  Cantidad : {0}" -f $qty)
    Write-Host ("  Categoria: {0} (id={1})" -f $category.name, $category.id)
    Write-Host ("  Serial   : {0}" -f ($(if($serial){$serial}else{'(vacio)'})))
    Write-Host ("  Notas    : {0}" -f ($(if($notes){$notes}else{'(vacio)'})))

    $confirm = Read-Host "  Subir este componente a Snipe-IT? [S/N] (default: N)"
    if($confirm -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){
        Write-Warn "Componente omitido por el usuario."
        $skipped += $name
    } else {
        try {
            # buscar existente por nombre
            $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/components' $name)
            $found = Find-ByName $all $name
            $body = @{ name=$name; qty=$qty; category_id=$category.id }
            if($serial){ $body.serial = $serial }
            if($notes){ $body.notes = $notes }

            if($found){
                $confirmUpdate = Read-Host ("  Ya existe (id={0}). Actualizar? [S/N] (default: N)" -f $found.id)
                if($confirmUpdate -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){
                    Write-Warn "Actualizacion omitida."
                    $skipped += $name
                } else {
                    $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/components/{0}" -f $found.id) -Headers $headers -Body $body
                    if($res.status -eq 'success'){ Write-Ok "Componente actualizado: $name (id=$($found.id))"; $updated += $name }
                    else { Write-Err ("Fallo al actualizar: {0}" -f (Get-SnipeErrorMessage $res)); $failed += $name }
                }
            } else {
                $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/components" -Headers $headers -Body $body
                if($res.status -eq 'success'){
                    $newId = $null; if($res.payload -and $res.payload.id){ $newId = $res.payload.id }
                    Write-Ok "Componente creado: $name$(if($newId){" (id=$newId)"})"
                    $created += $name
                } else {
                    Write-Err ("Fallo al subir componente: {0}" -f (Get-SnipeErrorMessage $res))
                    $failed += $name
                }
            }
        } catch {
            Write-Err ("Fallo al subir componente: {0}" -f $_.Exception.Message)
            $failed += $name
        }
    }

    $again = Read-Host "  Desea cargar otro componente? [S/N] (default: N)"
    if($again -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ break }
}

Write-Section "RESUMEN FINAL"
Write-Host ("  Creados    : {0}" -f $created.Count) -ForegroundColor Green
foreach($n in $created){ Write-Host ("    + {0}" -f $n) -ForegroundColor Green }
Write-Host ("  Actualizados: {0}" -f $updated.Count) -ForegroundColor Cyan
foreach($n in $updated){ Write-Host ("    ~ {0}" -f $n) -ForegroundColor Cyan }
Write-Host ("  Omitidos   : {0}" -f $skipped.Count) -ForegroundColor Yellow
foreach($n in $skipped){ Write-Host ("    - {0}" -f $n) -ForegroundColor DarkYellow }
Write-Host ("  Fallidos   : {0}" -f $failed.Count) -ForegroundColor Red
foreach($n in $failed){ Write-Host ("    ! {0}" -f $n) -ForegroundColor Red }

Write-Host ''
Write-Ok "Proceso terminado. No se borro ningun dato."
if($failed.Count -gt 0){ exit 1 } else { exit 0 }

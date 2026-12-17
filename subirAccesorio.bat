@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title subirAccesorio - Cargar accesorios en Snipe-IT
echo.
echo  Cargando asistente para subir accesorios a Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:SUBIRACCESORIO_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
function Write-Title($text) { Write-Host ''; Write-Host ('=' * 78) -ForegroundColor Cyan; Write-Host ("  {0}" -f $text) -ForegroundColor White; Write-Host ('=' * 78) -ForegroundColor Cyan }
function Write-Section($text) { Write-Host ''; Write-Host ("--- {0} ---" -f $text) -ForegroundColor Yellow }
function Write-Ok($text) { Write-Host ("  [OK] {0}" -f $text) -ForegroundColor Green }
function Write-Warn($text) { Write-Host ("  [AVISO] {0}" -f $text) -ForegroundColor Yellow }
function Write-Err($text) { Write-Host ("  [ERROR] {0}" -f $text) -ForegroundColor Red }
function Write-Info($text) { Write-Host ("  {0}" -f $text) -ForegroundColor Gray }
function Read-TextFile($path) { if (-not $path -or -not (Test-Path -LiteralPath $path)) { return $null }; $v = Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction SilentlyContinue; if ($null -eq $v) { return $null }; return $v.Trim() }
function Get-ScriptDir { if ($global:SUBIRACCESORIO_BAT) { return (Split-Path -Parent $global:SUBIRACCESORIO_BAT) }; if ($PSScriptRoot) { return $PSScriptRoot }; return (Get-Location).Path }
function Normalize-Url($url) { if (-not $url) { return $null }; $u = $url.Trim(); if (-not $u) { return $null }; if ($u -notmatch '^https?://') { $u = 'http://' + $u }; return $u.TrimEnd('/') }
function Invoke-Snipe { param([string]$Method,[string]$Uri,[hashtable]$Headers,$Body=$null) $params=@{Method=$Method;Uri=$Uri;Headers=$Headers;ContentType='application/json; charset=utf-8';UseBasicParsing=$true}; if($null -ne $Body){ $json = $Body|ConvertTo-Json -Depth 8 -Compress; $params.Body = [System.Text.Encoding]::UTF8.GetBytes($json) }; return Invoke-RestMethod @params }
function Get-SnipeAll($baseUrl,$headers,$endpoint,$search){ $rows=@(); $url = ($baseUrl.TrimEnd('/') + $endpoint + '?limit=500&offset=0'); if($search){$url=$url + '&search=' + [uri]::EscapeDataString($search)}; $res=Invoke-Snipe -Method GET -Uri $url -Headers $headers; if($res -and $res.rows){$rows+=@($res.rows)} elseif($res -is [System.Array]){$rows+=@($res)}; return $rows }
function Get-SnipeErrorMessage($res){ if(-not $res){return 'respuesta vacia'}; if($res.messages){ if($res.messages -is [string]){return $res.messages}; try { return ($res.messages | ConvertTo-Json -Compress -Depth 6) } catch { return [string]$res.messages } }; return 'error desconocido' }
function Read-Required($prompt){ while($true){ $v=Read-Host $prompt; if($v -and $v.Trim()){return $v.Trim()}; Write-Warn "Este campo es obligatorio." } }
function Read-Optional($prompt){ $v=Read-Host $prompt; if($v -and $v.Trim()){return $v.Trim()}; return $null }
function Find-ByName($items,$name){ $n=$name.Trim().ToLowerInvariant(); foreach($it in @($items)){ if($it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n){ return $it } } return $null }
function Ensure-Category($baseUrl,$headers,$name,$type){
    $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/categories' $name)
    $found = Find-ByName $all $name
    if($found){ $ct=([string]$found.category_type).ToLower(); if($ct -eq $type.ToLower()){ return $found } }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/categories" -Headers $headers -Body @{ name=$name; category_type=$type }
    if($res.status -eq 'success' -and $res.payload -and $res.payload.id){ return $res.payload }
    $all2 = @(Get-SnipeAll $baseUrl $headers '/api/v1/categories' $name)
    return (Find-ByName $all2 $name)
}

$scriptDir = Get-ScriptDir
Write-Title "SUBIR ACCESORIOS A SNIPE-IT"
Write-Host ("  Equipo : {0}  Usuario: {1}  Fecha: {2}" -f $env:COMPUTERNAME,$env:USERNAME,(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')) -ForegroundColor Gray
Write-Section "CONFIGURACION SNIPE-IT"
$defaultUrl = Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_url.txt'); if(-not $defaultUrl){ $defaultUrl = 'http://192.168.0.10' }
$urlInput = Read-Host ("  Ingrese URL de Snipe-IT [Enter = {0}]" -f $defaultUrl); if(-not $urlInput -or -not $urlInput.Trim()){ $urlInput=$defaultUrl }; $baseUrl = Normalize-Url $urlInput
$token = Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_token.txt')
if($token){ Write-Ok "Token cargado desde credenciales\snipe_token.txt" } else { $token = (Read-Host "  Ingrese token API de Snipe-IT").Trim() }
if(-not $token){ Write-Err "Token vacio."; exit 1 }
$headers = @{ 'Authorization' = "Bearer $token"; 'Accept' = 'application/json' }
Write-Section "PRUEBA DE CONEXION"
try { $me = Invoke-Snipe -Method 'GET' -Uri "$baseUrl/api/v1/users/me" -Headers $headers; $meName=$(if($me.name){$me.name}elseif($me.username){$me.username}else{'usuario API'}); Write-Ok "Conectado a Snipe-IT como: $meName" } catch { Write-Err "No se pudo conectar: $($_.Exception.Message)"; exit 1 }

$created=@(); $updated=@(); $skipped=@(); $failed=@()
while($true){
    Write-Section "DATOS DEL ACCESORIO"
    Write-Info "Campos marcados con * son obligatorios."
    $name = Read-Required "  * Nombre del accesorio"
    $qtyRaw = Read-Required "  * Cantidad (numero)"
    $qty=0; if(-not [int]::TryParse($qtyRaw,[ref]$qty) -or $qty -lt 0){ Write-Err "Cantidad invalida."; continue }
    $categoryName = Read-Required "  * Categoria del accesorio (se crea si no existe, tipo accessory)"
    $modelNumber = Read-Optional "    Numero de modelo (opcional)"
    $notes = Read-Optional "    Notas (opcional)"
    $category = $null; try { $category = Ensure-Category $baseUrl $headers $categoryName 'accessory' } catch { Write-Err "No se pudo resolver categoria: $($_.Exception.Message)"; continue }
    if(-not $category -or -not $category.id){ Write-Err "No se pudo crear/encontrar categoria tipo accessory."; continue }
    Write-Host ("  Resumen: {0} | qty={1} | categoria={2} (id={3})" -f $name,$qty,$category.name,$category.id) -ForegroundColor Cyan
    $confirm = Read-Host "  Subir este accesorio a Snipe-IT? [S/N] (default: N)"
    if($confirm -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ $skipped += $name } else {
        try {
            $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/accessories' $name)
            $found = Find-ByName $all $name
            $body = @{ name=$name; qty=$qty; category_id=$category.id }
            if($modelNumber){ $body.model_number = $modelNumber }
            if($notes){ $body.notes = $notes }
            if($found){
                $confirmUpdate = Read-Host ("  Ya existe (id={0}). Actualizar? [S/N] (default: N)" -f $found.id)
                if($confirmUpdate -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ $skipped += $name }
                else { $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/accessories/{0}" -f $found.id) -Headers $headers -Body $body; if($res.status -eq 'success'){ Write-Ok "Accesorio actualizado: $name (id=$($found.id))"; $updated += $name } else { Write-Err ("Fallo: {0}" -f (Get-SnipeErrorMessage $res)); $failed += $name } }
            } else {
                $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/accessories" -Headers $headers -Body $body
                if($res.status -eq 'success'){ $newId=$null; if($res.payload -and $res.payload.id){$newId=$res.payload.id}; Write-Ok "Accesorio creado: $name$(if($newId){" (id=$newId)"})"; $created += $name } else { Write-Err ("Fallo: {0}" -f (Get-SnipeErrorMessage $res)); $failed += $name }
            }
        } catch { Write-Err "Fallo al subir accesorio: $($_.Exception.Message)"; $failed += $name }
    }
    $again = Read-Host "  Desea cargar otro accesorio? [S/N] (default: N)"
    if($again -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ break }
}
Write-Section "RESUMEN FINAL"
Write-Host ("  Creados: {0}  Actualizados: {1}  Omitidos: {2}  Fallidos: {3}" -f $created.Count,$updated.Count,$skipped.Count,$failed.Count)
Write-Ok "Proceso terminado. No se borro ningun dato."
if($failed.Count -gt 0){ exit 1 } else { exit 0 }

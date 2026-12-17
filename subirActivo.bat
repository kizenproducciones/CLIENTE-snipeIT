@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title subirActivos - Cargar activos en Snipe-IT
echo.
echo  Cargando asistente para subir activos a Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:SUBIRACTIVOS_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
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
function Get-ScriptDir { if ($global:SUBIRACTIVOS_BAT) { return (Split-Path -Parent $global:SUBIRACTIVOS_BAT) }; if ($PSScriptRoot) { return $PSScriptRoot }; return (Get-Location).Path }
function Normalize-Url($url) { if (-not $url) { return $null }; $u = $url.Trim(); if (-not $u) { return $null }; if ($u -notmatch '^https?://') { $u = 'http://' + $u }; return $u.TrimEnd('/') }
function Invoke-Snipe { param([string]$Method,[string]$Uri,[hashtable]$Headers,$Body=$null) $params=@{Method=$Method;Uri=$Uri;Headers=$Headers;ContentType='application/json; charset=utf-8';UseBasicParsing=$true}; if($null -ne $Body){ $json = $Body|ConvertTo-Json -Depth 8 -Compress; $params.Body = [System.Text.Encoding]::UTF8.GetBytes($json) }; return Invoke-RestMethod @params }
function Get-SnipeAll($baseUrl,$headers,$endpoint,$search){ $rows=@(); $url = ($baseUrl.TrimEnd('/') + $endpoint + '?limit=500&offset=0'); if($search){$url=$url + '&search=' + [uri]::EscapeDataString($search)}; $res=Invoke-Snipe -Method GET -Uri $url -Headers $headers; if($res -and $res.rows){$rows+=@($res.rows)} elseif($res -is [System.Array]){$rows+=@($res)}; return $rows }
function Get-SnipeErrorMessage($res){ if(-not $res){return 'respuesta vacia'}; if($res.messages){ if($res.messages -is [string]){return $res.messages}; try { return ($res.messages | ConvertTo-Json -Compress -Depth 6) } catch { return [string]$res.messages } }; return 'error desconocido' }
function Read-Required($prompt){ while($true){ $v=Read-Host $prompt; if($v -and $v.Trim()){return $v.Trim()}; Write-Warn "Este campo es obligatorio." } }
function Read-Optional($prompt){ $v=Read-Host $prompt; if($v -and $v.Trim()){return $v.Trim()}; return $null }
function Find-ByName($items,$name){ $n=$name.Trim().ToLowerInvariant(); foreach($it in @($items)){ if($it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n){ return $it } } return $null }
function Ensure-Category($baseUrl,$headers,$name){ $all=@(Get-SnipeAll $baseUrl $headers '/api/v1/categories' $name); $found=Find-ByName $all $name; if($found){ $ct=([string]$found.category_type).ToLower(); if($ct -eq 'asset' -or $ct -eq 'activo'){ return $found } }; $res=Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/categories" -Headers $headers -Body @{name=$name;category_type='asset'}; if($res.status -eq 'success' -and $res.payload -and $res.payload.id){ return $res.payload }; $all2=@(Get-SnipeAll $baseUrl $headers '/api/v1/categories' $name); return (Find-ByName $all2 $name) }
function Ensure-Manufacturer($baseUrl,$headers,$name){ $all=@(Get-SnipeAll $baseUrl $headers '/api/v1/manufacturers' $name); $found=Find-ByName $all $name; if($found){ return $found }; $res=Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/manufacturers" -Headers $headers -Body @{name=$name}; if($res.status -eq 'success' -and $res.payload -and $res.payload.id){ return $res.payload }; $all2=@(Get-SnipeAll $baseUrl $headers '/api/v1/manufacturers' $name); return (Find-ByName $all2 $name) }
function Ensure-Model($baseUrl,$headers,$name,$categoryId,$manufacturerId){ $all=@(Get-SnipeAll $baseUrl $headers '/api/v1/models' $name); $found=Find-ByName $all $name; if($found){ return $found }; $body=@{name=$name;category_id=$categoryId}; if($manufacturerId){ $body.manufacturer_id=$manufacturerId }; $res=Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/models" -Headers $headers -Body $body; if($res.status -eq 'success' -and $res.payload -and $res.payload.id){ return $res.payload }; $all2=@(Get-SnipeAll $baseUrl $headers '/api/v1/models' $name); return (Find-ByName $all2 $name) }

$scriptDir = Get-ScriptDir
Write-Title "SUBIR ACTIVOS A SNIPE-IT"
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

# Status label
$statuses = Invoke-Snipe GET "$baseUrl/api/v1/statuslabels?limit=100" $headers $null
$statusId=$null; $statusName=''
foreach($r in @($statuses.rows)){ $meta=([string]$r.type_meta).ToLower(); $nm=[string]$r.name; if($meta -in @('deployable','deployed','pending','undeployable') -or $nm -match 'Ready|Listo|Deploy'){ $statusId=$r.id; $statusName=$r.name; break } }
if(-not $statusId -and $statuses.rows -and @($statuses.rows).Count -gt 0){ $statusId=@($statuses.rows)[0].id; $statusName=@($statuses.rows)[0].name }
if(-not $statusId){ Write-Err "No se encontro Status Label en Snipe-IT."; exit 1 }
Write-Ok "Status por defecto: $statusName (id=$statusId)"

$created=@(); $updated=@(); $skipped=@(); $failed=@()
while($true){
    Write-Section "DATOS DEL ACTIVO"
    Write-Info "Campos marcados con * son obligatorios."
    $name = Read-Required "  * Nombre del activo (hostname/nombre)"
    $assetTag = Read-Optional "    Asset tag (Enter = usar nombre)"
    if(-not $assetTag){ $assetTag = $name }
    $serial = Read-Optional "    Serial (opcional)"
    $manufacturer = Read-Optional "    Fabricante (opcional)"
    $modelName = Read-Required "  * Modelo"
    $categoryName = Read-Required "  * Categoria del activo (ej. Computador)"
    $notes = Read-Optional "    Notas (opcional)"

    $mfgId=$null
    if($manufacturer){ try { $mfg=Ensure-Manufacturer $baseUrl $headers $manufacturer; if($mfg){$mfgId=$mfg.id} } catch { Write-Warn "No se pudo crear/obtener fabricante: $($_.Exception.Message)" } }
    $cat=$null; try { $cat=Ensure-Category $baseUrl $headers $categoryName } catch { Write-Err "No se pudo resolver categoria: $($_.Exception.Message)"; continue }
    if(-not $cat -or -not $cat.id){ Write-Err "Categoria invalida."; continue }
    $mdl=$null; try { $mdl=Ensure-Model $baseUrl $headers $modelName $cat.id $mfgId } catch { Write-Err "No se pudo resolver modelo: $($_.Exception.Message)"; continue }
    if(-not $mdl -or -not $mdl.id){ Write-Err "Modelo invalido."; continue }

    Write-Host ("  Resumen: {0} | tag={1} | serial={2} | modelo={3} | cat={4}" -f $name,$assetTag,$serial,$mdl.name,$cat.name) -ForegroundColor Cyan
    $confirm = Read-Host "  Subir este activo a Snipe-IT? [S/N] (default: N)"
    if($confirm -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ $skipped += $name } else {
        try {
            $existingId=$null; $existingTag=$null
            if($serial){ try { $bySerial = Invoke-Snipe -Method 'GET' -Uri ("$baseUrl/api/v1/hardware/byserial/" + [uri]::EscapeDataString($serial)) -Headers $headers; if($bySerial.rows -and @($bySerial.rows).Count -gt 0){ $existingId=$bySerial.rows[0].id; $existingTag=$bySerial.rows[0].asset_tag } } catch {} }
            if(-not $existingId){ try { $byTag = Invoke-Snipe -Method 'GET' -Uri ("$baseUrl/api/v1/hardware/bytag/" + [uri]::EscapeDataString($assetTag)) -Headers $headers; if($byTag -and $byTag.id){ $existingId=$byTag.id; $existingTag=$byTag.asset_tag } } catch {} }
            $body = @{ name=$name; asset_tag=$assetTag; serial=$serial; model_id=$mdl.id; status_id=$statusId }
            if($notes){ $body.notes = $notes }
            if($existingId){
                $confirmUpdate = Read-Host ("  Ya existe (id={0}, tag={1}). Actualizar? [S/N] (default: N)" -f $existingId,$existingTag)
                if($confirmUpdate -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ $skipped += $name }
                else { $body2=@{}; foreach($k in $body.Keys){ $body2[$k]=$body[$k] }; $body2.Remove('asset_tag'); $res=Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/hardware/{0}" -f $existingId) -Headers $headers -Body $body2; if($res.status -eq 'success'){ Write-Ok "Activo actualizado: $name (id=$existingId)"; $updated += $name } else { Write-Err ("Fallo: {0}" -f (Get-SnipeErrorMessage $res)); $failed += $name } }
            } else {
                $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/hardware" -Headers $headers -Body $body
                if($res.status -eq 'success'){ $newId=$null; if($res.payload -and $res.payload.id){$newId=$res.payload.id}; Write-Ok "Activo creado: $name$(if($newId){" (id=$newId)"})"; $created += $name } else { Write-Err ("Fallo: {0}" -f (Get-SnipeErrorMessage $res)); $failed += $name }
            }
        } catch { Write-Err "Fallo al subir activo: $($_.Exception.Message)"; $failed += $name }
    }
    $again = Read-Host "  Desea cargar otro activo? [S/N] (default: N)"
    if($again -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ break }
}
Write-Section "RESUMEN FINAL"
Write-Host ("  Creados: {0}  Actualizados: {1}  Omitidos: {2}  Fallidos: {3}" -f $created.Count,$updated.Count,$skipped.Count,$failed.Count)
Write-Ok "Proceso terminado. No se borro ningun dato."
if($failed.Count -gt 0){ exit 1 } else { exit 0 }

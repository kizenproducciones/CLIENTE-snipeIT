@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title listarInventario - Listar inventario completo de Snipe-IT
echo.
echo  Consultando el inventario completo en Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:LISTARINVENTARIO_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# listarInventario.bat (bloque PowerShell embebido)
# Lista el inventario completo de Snipe-IT via API, ordenado por
# tipo: Activos, Componentes, Accesorios, Consumibles y Licencias.
# Solo lectura: no crea, modifica ni borra datos en Snipe-IT.
# ============================================================

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
try {
    $raw = $Host.UI.RawUI
    $raw.BackgroundColor = 'Black'
    $raw.ForegroundColor = 'White'
    Clear-Host
} catch {}

function Write-Title($text) {
    Write-Host ''
    Write-Host ('=' * 78) -ForegroundColor Cyan
    Write-Host ("  {0}" -f $text) -ForegroundColor Cyan
    Write-Host ('=' * 78) -ForegroundColor Cyan
}

function Write-Section($text) {
    Write-Host ''
    Write-Host ("--- {0} ---" -f $text) -ForegroundColor Yellow
}

function Write-Ok($text) {
    Write-Host ("  [OK] {0}" -f $text) -ForegroundColor Green
}

function Write-Warn($text) {
    Write-Host ("  [AVISO] {0}" -f $text) -ForegroundColor Yellow
}

function Write-Err($text) {
    Write-Host ("  [ERROR] {0}" -f $text) -ForegroundColor Red -BackgroundColor White
}

function Write-Alert($text) {
    Write-Host ("  [ALERTA] {0}" -f $text) -ForegroundColor Red -BackgroundColor White
}

function Write-Info($text) {
    Write-Host ("  {0}" -f $text) -ForegroundColor Gray
}

function Read-TextFile($path) {
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return $null }
    $v = Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
    if ($null -eq $v) { return $null }
    return $v.Trim()
}

function Get-ScriptDir {
    if ($global:LISTARINVENTARIO_BAT) { return (Split-Path -Parent $global:LISTARINVENTARIO_BAT) }
    if ($PSScriptRoot) { return $PSScriptRoot }
    return (Get-Location).Path
}

function Normalize-Url($url) {
    if (-not $url) { return $null }
    $u = $url.Trim()
    if (-not $u) { return $null }
    if ($u -notmatch '^https?://') { $u = 'http://' + $u }
    return $u.TrimEnd('/')
}

function Invoke-Snipe {
    param([string]$Method, [string]$Uri, [hashtable]$Headers, $Body = $null)
    $params = @{ Method = $Method; Uri = $Uri; Headers = $Headers; ContentType = 'application/json; charset=utf-8'; UseBasicParsing = $true }
    if ($null -ne $Body) {
        $json = $Body | ConvertTo-Json -Depth 8 -Compress
        $params.Body = [System.Text.Encoding]::UTF8.GetBytes($json)
    }
    return Invoke-RestMethod @params
}

function Get-Prop($obj, [string]$name) {
    if ($null -eq $obj) { return $null }
    if ($obj -is [string]) { return $null }
    $p = $obj.PSObject.Properties[$name]
    if ($null -ne $p) { return $p.Value }
    return $null
}

function Get-ObjName($obj) {
    if ($null -eq $obj) { return '' }
    if ($obj -is [string]) { return $obj }
    $n = Get-Prop $obj 'name'
    if ($null -ne $n -and [string]$n -ne '') { return [string]$n }
    $u = Get-Prop $obj 'username'
    if ($null -ne $u -and [string]$u -ne '') { return [string]$u }
    return ''
}

function Get-FirstValue($obj, $names) {
    foreach ($n in $names) {
        $v = Get-Prop $obj $n
        if ($null -ne $v -and [string]$v -ne '') { return $v }
    }
    return $null
}

function Format-Value($v) {
    if ($null -eq $v) { return '' }
    return [string]$v
}

function To-IntOrBlank($v) {
    if ($null -eq $v -or [string]$v -eq '') { return '' }
    try { return [int]$v } catch { return [string]$v }
}

function Get-SnipeAll($baseUrl, $headers, $endpoint) {
    $rows = @()
    $limit = 500
    $offset = 0
    while ($true) {
        $sep = '?'
        if ($endpoint.Contains('?')) { $sep = '&' }
        $url = ("{0}{1}{2}limit={3}&offset={4}" -f $baseUrl, $endpoint, $sep, $limit, $offset)
        $res = Invoke-Snipe -Method 'GET' -Uri $url -Headers $headers
        $batch = @()
        if ($res -and $res.rows) { $batch = @($res.rows) } elseif ($res -is [System.Array]) { $batch = @($res) }
        if ($batch.Count -eq 0) { break }
        $rows += $batch
        $offset += $batch.Count
        if ($res -and $res.PSObject.Properties['total'] -and $null -ne $res.total -and $offset -ge [int]$res.total) { break }
        if ($batch.Count -lt $limit) { break }
        if ($offset -gt 100000) { break }
    }
    return $rows
}

function New-InventoryRow {
    param($Tipo, $Id, $Nombre, $Categoria, $Fabricante, $Modelo, $Serial, $AssetTag, $Cantidad, $Disponible, $Minimo, $Ubicacion, $Estado, $Asignado, $Compania, $Vence, $Notas)
    return [PSCustomObject]@{
        Tipo       = Format-Value $Tipo
        Id         = Format-Value $Id
        Nombre     = Format-Value $Nombre
        Categoria  = Format-Value $Categoria
        Fabricante = Format-Value $Fabricante
        Modelo     = Format-Value $Modelo
        Serial     = Format-Value $Serial
        AssetTag   = Format-Value $AssetTag
        Cantidad   = if ($null -eq $Cantidad -or [string]$Cantidad -eq '') { '' } else { $Cantidad }
        Disponible = if ($null -eq $Disponible -or [string]$Disponible -eq '') { '' } else { $Disponible }
        Minimo     = if ($null -eq $Minimo -or [string]$Minimo -eq '') { '' } else { $Minimo }
        Ubicacion  = Format-Value $Ubicacion
        Estado     = Format-Value $Estado
        Asignado   = Format-Value $Asignado
        Compania   = Format-Value $Compania
        Vence      = Format-Value $Vence
        Notas      = Format-Value $Notas
    }
}

function Convert-Activo($a) {
    $model = Get-Prop $a 'model'
    $modelName = Get-ObjName $model
    $catName = Get-ObjName (Get-Prop $a 'category')
    if (-not $catName) { $catName = Get-ObjName (Get-Prop $model 'category') }
    $mfrName = Get-ObjName (Get-Prop $a 'manufacturer')
    if (-not $mfrName) { $mfrName = Get-ObjName (Get-Prop $model 'manufacturer') }
    $locName = Get-ObjName (Get-Prop $a 'location')
    if (-not $locName) { $locName = Get-ObjName (Get-Prop $a 'rtd_location') }
    $assigned = Get-ObjName (Get-Prop $a 'assigned_to')
    return New-InventoryRow -Tipo 'Activo' -Id (Get-Prop $a 'id') -Nombre (Get-Prop $a 'name') `
        -Categoria $catName -Fabricante $mfrName -Modelo $modelName -Serial (Get-Prop $a 'serial') `
        -AssetTag (Get-Prop $a 'asset_tag') -Cantidad '' -Disponible '' -Minimo '' `
        -Ubicacion $locName -Estado (Get-ObjName (Get-Prop $a 'status_label')) -Asignado $assigned `
        -Compania (Get-ObjName (Get-Prop $a 'company')) -Vence '' -Notas (Get-Prop $a 'notes')
}

function Convert-Componente($c) {
    $qty = Get-FirstValue $c @('qty')
    $rem = Get-FirstValue $c @('remaining_qty', 'remaining')
    $min = Get-FirstValue $c @('min_amt', 'min_qty')
    return New-InventoryRow -Tipo 'Componente' -Id (Get-Prop $c 'id') -Nombre (Get-Prop $c 'name') `
        -Categoria (Get-ObjName (Get-Prop $c 'category')) -Fabricante (Get-ObjName (Get-Prop $c 'manufacturer')) `
        -Modelo (Get-FirstValue $c @('model_number')) -Serial (Get-FirstValue $c @('serial')) -AssetTag '' `
        -Cantidad (To-IntOrBlank $qty) -Disponible (To-IntOrBlank $rem) -Minimo (To-IntOrBlank $min) `
        -Ubicacion (Get-ObjName (Get-Prop $c 'location')) -Estado '' -Asignado '' `
        -Compania (Get-ObjName (Get-Prop $c 'company')) -Vence '' -Notas (Get-Prop $c 'notes')
}

function Convert-Accesorio($x) {
    $qty = Get-FirstValue $x @('qty')
    $rem = Get-FirstValue $x @('remaining_qty', 'remaining')
    $min = Get-FirstValue $x @('min_amt', 'min_qty')
    return New-InventoryRow -Tipo 'Accesorio' -Id (Get-Prop $x 'id') -Nombre (Get-Prop $x 'name') `
        -Categoria (Get-ObjName (Get-Prop $x 'category')) -Fabricante (Get-ObjName (Get-Prop $x 'manufacturer')) `
        -Modelo (Get-FirstValue $x @('model_number')) -Serial '' -AssetTag '' `
        -Cantidad (To-IntOrBlank $qty) -Disponible (To-IntOrBlank $rem) -Minimo (To-IntOrBlank $min) `
        -Ubicacion (Get-ObjName (Get-Prop $x 'location')) -Estado '' -Asignado '' `
        -Compania (Get-ObjName (Get-Prop $x 'company')) -Vence '' -Notas (Get-Prop $x 'notes')
}

function Convert-Consumible($k) {
    $qty = Get-FirstValue $k @('qty')
    $rem = Get-FirstValue $k @('remaining_qty', 'remaining')
    $min = Get-FirstValue $k @('min_amt', 'min_qty')
    return New-InventoryRow -Tipo 'Consumible' -Id (Get-Prop $k 'id') -Nombre (Get-Prop $k 'name') `
        -Categoria (Get-ObjName (Get-Prop $k 'category')) -Fabricante (Get-ObjName (Get-Prop $k 'manufacturer')) `
        -Modelo (Get-FirstValue $k @('item_no', 'model_number')) -Serial '' -AssetTag '' `
        -Cantidad (To-IntOrBlank $qty) -Disponible (To-IntOrBlank $rem) -Minimo (To-IntOrBlank $min) `
        -Ubicacion (Get-ObjName (Get-Prop $k 'location')) -Estado '' -Asignado '' `
        -Compania (Get-ObjName (Get-Prop $k 'company')) -Vence '' -Notas (Get-Prop $k 'notes')
}

function Convert-Licencia($l) {
    $seats = Get-FirstValue $l @('seats')
    $free = Get-FirstValue $l @('free_seats_count', 'remaining', 'remaining_qty')
    $min = Get-FirstValue $l @('min_amt', 'min_qty')
    $exp = Get-FirstValue $l @('expiration_date', 'termination_date')
    return New-InventoryRow -Tipo 'Licencia' -Id (Get-Prop $l 'id') -Nombre (Get-Prop $l 'name') `
        -Categoria (Get-ObjName (Get-Prop $l 'category')) -Fabricante (Get-ObjName (Get-Prop $l 'manufacturer')) `
        -Modelo (Get-FirstValue $l @('license_name', 'product_key')) -Serial '' -AssetTag '' `
        -Cantidad (To-IntOrBlank $seats) -Disponible (To-IntOrBlank $free) -Minimo (To-IntOrBlank $min) `
        -Ubicacion '' -Estado '' -Asignado '' `
        -Compania (Get-ObjName (Get-Prop $l 'company')) -Vence $exp -Notas (Get-Prop $l 'notes')
}

function Get-RowsSafe($baseUrl, $headers, $endpoint, $label) {
    try {
        $rows = @(Get-SnipeAll $baseUrl $headers $endpoint)
        return @{ Rows = $rows; Error = $null }
    } catch {
        return @{ Rows = @(); Error = $_.Exception.Message }
    }
}

function Show-Value($v) {
    if ($null -eq $v -or [string]$v -eq '') { return '(vacio)' }
    return ([string]$v -replace '\r?\n', ' / ').Trim()
}

function Show-Activo($r) {
    Write-Host ("  [{0}] {1}" -f $r.Id, (Show-Value $r.Nombre)) -ForegroundColor White
    Write-Host ("       Tag: {0} | Serial: {1} | Categoria: {2}" -f (Show-Value $r.AssetTag), (Show-Value $r.Serial), (Show-Value $r.Categoria))
    Write-Host ("       Fabricante: {0} | Modelo: {1} | Estado: {2}" -f (Show-Value $r.Fabricante), (Show-Value $r.Modelo), (Show-Value $r.Estado))
    Write-Host ("       Ubicacion: {0} | Asignado: {1} | Compania: {2}" -f (Show-Value $r.Ubicacion), (Show-Value $r.Asignado), (Show-Value $r.Compania))
}

function Show-Componente($r) {
    Write-Host ("  [{0}] {1}" -f $r.Id, (Show-Value $r.Nombre)) -ForegroundColor White
    Write-Host ("       Categoria: {0} | Fabricante: {1} | Modelo: {2} | Serial: {3}" -f (Show-Value $r.Categoria), (Show-Value $r.Fabricante), (Show-Value $r.Modelo), (Show-Value $r.Serial))
    Write-Host ("       Cantidad: {0} | Disponible: {1} | Minimo: {2} | Ubicacion: {3} | Compania: {4}" -f (Show-Value $r.Cantidad), (Show-Value $r.Disponible), (Show-Value $r.Minimo), (Show-Value $r.Ubicacion), (Show-Value $r.Compania))
}

function Show-Accesorio($r) {
    Write-Host ("  [{0}] {1}" -f $r.Id, (Show-Value $r.Nombre)) -ForegroundColor White
    Write-Host ("       Categoria: {0} | Fabricante: {1} | Modelo: {2}" -f (Show-Value $r.Categoria), (Show-Value $r.Fabricante), (Show-Value $r.Modelo))
    Write-Host ("       Cantidad: {0} | Disponible: {1} | Minimo: {2} | Ubicacion: {3} | Compania: {4}" -f (Show-Value $r.Cantidad), (Show-Value $r.Disponible), (Show-Value $r.Minimo), (Show-Value $r.Ubicacion), (Show-Value $r.Compania))
}

function Show-Consumible($r) {
    Write-Host ("  [{0}] {1}" -f $r.Id, (Show-Value $r.Nombre)) -ForegroundColor White
    Write-Host ("       Categoria: {0} | Fabricante: {1} | Modelo/Item: {2}" -f (Show-Value $r.Categoria), (Show-Value $r.Fabricante), (Show-Value $r.Modelo))
    Write-Host ("       Cantidad: {0} | Disponible: {1} | Minimo: {2} | Ubicacion: {3} | Compania: {4}" -f (Show-Value $r.Cantidad), (Show-Value $r.Disponible), (Show-Value $r.Minimo), (Show-Value $r.Ubicacion), (Show-Value $r.Compania))
}

function Show-Licencia($r) {
    Write-Host ("  [{0}] {1}" -f $r.Id, (Show-Value $r.Nombre)) -ForegroundColor White
    Write-Host ("       Categoria: {0} | Fabricante: {1} | Asientos: {2} | Disponibles: {3} | Vence: {4} | Compania: {5}" -f (Show-Value $r.Categoria), (Show-Value $r.Fabricante), (Show-Value $r.Cantidad), (Show-Value $r.Disponible), (Show-Value $r.Vence), (Show-Value $r.Compania))
}

# ------------------- MAIN -------------------
$scriptDir = Get-ScriptDir
Write-Title "INVENTARIO COMPLETO - SNIPE-IT"
Write-Host ("  Equipo : {0}  Usuario: {1}  Fecha: {2}" -f $env:COMPUTERNAME, $env:USERNAME, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')) -ForegroundColor Gray
Write-Info "Solo lectura: este script no modifica ni borra datos en Snipe-IT."
Write-Info "Orden: Activos, Componentes, Accesorios, Consumibles y Licencias."

Write-Section "CONFIGURACION SNIPE-IT"
$defaultUrl = Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_url.txt')
if (-not $defaultUrl) { $defaultUrl = Read-TextFile (Join-Path $scriptDir 'config\snipe_url.txt') }
if (-not $defaultUrl -and $env:SNIPE_URL) { $defaultUrl = $env:SNIPE_URL }
if (-not $defaultUrl -and $env:SNIPEIT_URL) { $defaultUrl = $env:SNIPEIT_URL }
if (-not $defaultUrl) { $defaultUrl = 'http://192.168.0.10' }
$urlInput = Read-Host ("  Ingrese URL de Snipe-IT [Enter = {0}]" -f $defaultUrl)
if (-not $urlInput -or -not $urlInput.Trim()) { $urlInput = $defaultUrl }
$baseUrl = Normalize-Url $urlInput

$token = Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_token.txt')
if (-not $token) { $token = Read-TextFile (Join-Path $scriptDir 'config\snipe_token.txt') }
if (-not $token -and $env:SNIPE_TOKEN) { $token = $env:SNIPE_TOKEN.Trim() }
if (-not $token -and $env:SNIPEIT_TOKEN) { $token = $env:SNIPEIT_TOKEN.Trim() }
if ($token) {
    Write-Ok "Token cargado desde configuracion/credenciales."
} else {
    $token = (Read-Host "  Ingrese token API de Snipe-IT").Trim()
}
if (-not $token) { Write-Err "Token vacio."; exit 1 }
$headers = @{ 'Authorization' = "Bearer $token"; 'Accept' = 'application/json' }

Write-Section "PRUEBA DE CONEXION"
try {
    $me = Invoke-Snipe -Method 'GET' -Uri "$baseUrl/api/v1/users/me" -Headers $headers
    $meName = $(if ($me.name) { $me.name } elseif ($me.username) { $me.username } else { 'usuario API' })
    Write-Ok "Conectado a Snipe-IT como: $meName"
} catch {
    $msg = $_.Exception.Message
    Write-Err "No se pudo conectar: $msg"
    if ($msg -match '401|Unauthorized') { Write-Warn "Token invalido o revocado. Regenerar token o revisar credenciales\snipe_token.txt." }
    if ($msg -match '400') { Write-Warn "Verifique que la URL coincida con APP_URL del servidor." }
    exit 1
}

$apiErrors = 0

# 1) ACTIVOS
Write-Section "1) ACTIVOS"
$res = Get-RowsSafe $baseUrl $headers '/api/v1/hardware' 'Activos'
$activos = @()
if ($res.Error) {
    $apiErrors++
    Write-Warn ("No se pudieron obtener activos: {0}" -f $res.Error)
} else {
    foreach ($a in $res.Rows) { $activos += Convert-Activo $a }
    $activos = @($activos | Sort-Object Nombre, Id)
    if ($activos.Count -eq 0) {
        Write-Info "No hay activos registrados."
    } else {
        foreach ($r in $activos) { Show-Activo $r }
    }
}

# 2) COMPONENTES
Write-Section "2) COMPONENTES"
$res = Get-RowsSafe $baseUrl $headers '/api/v1/components' 'Componentes'
$componentes = @()
if ($res.Error) {
    $apiErrors++
    Write-Warn ("No se pudieron obtener componentes: {0}" -f $res.Error)
} else {
    foreach ($c in $res.Rows) { $componentes += Convert-Componente $c }
    $componentes = @($componentes | Sort-Object Nombre, Id)
    if ($componentes.Count -eq 0) {
        Write-Info "No hay componentes registrados."
    } else {
        foreach ($r in $componentes) { Show-Componente $r }
    }
}

# 3) ACCESORIOS
Write-Section "3) ACCESORIOS"
$res = Get-RowsSafe $baseUrl $headers '/api/v1/accessories' 'Accesorios'
$accesorios = @()
if ($res.Error) {
    $apiErrors++
    Write-Warn ("No se pudieron obtener accesorios: {0}" -f $res.Error)
} else {
    foreach ($x in $res.Rows) { $accesorios += Convert-Accesorio $x }
    $accesorios = @($accesorios | Sort-Object Nombre, Id)
    if ($accesorios.Count -eq 0) {
        Write-Info "No hay accesorios registrados."
    } else {
        foreach ($r in $accesorios) { Show-Accesorio $r }
    }
}

# 4) CONSUMIBLES
Write-Section "4) CONSUMIBLES"
$res = Get-RowsSafe $baseUrl $headers '/api/v1/consumables' 'Consumibles'
$consumibles = @()
if ($res.Error) {
    $apiErrors++
    Write-Warn ("No se pudieron obtener consumibles: {0}" -f $res.Error)
} else {
    foreach ($k in $res.Rows) { $consumibles += Convert-Consumible $k }
    $consumibles = @($consumibles | Sort-Object Nombre, Id)
    if ($consumibles.Count -eq 0) {
        Write-Info "No hay consumibles registrados."
    } else {
        foreach ($r in $consumibles) { Show-Consumible $r }
    }
}

# 5) LICENCIAS
Write-Section "5) LICENCIAS"
$res = Get-RowsSafe $baseUrl $headers '/api/v1/licenses' 'Licencias'
$licencias = @()
if ($res.Error) {
    $apiErrors++
    Write-Warn ("No se pudieron obtener licencias: {0}" -f $res.Error)
} else {
    foreach ($l in $res.Rows) { $licencias += Convert-Licencia $l }
    $licencias = @($licencias | Sort-Object Nombre, Id)
    if ($licencias.Count -eq 0) {
        Write-Info "No hay licencias registradas."
    } else {
        foreach ($r in $licencias) { Show-Licencia $r }
    }
}

$inventario = @()
$inventario += $activos
$inventario += $componentes
$inventario += $accesorios
$inventario += $consumibles
$inventario += $licencias

Write-Section "RESUMEN"
Write-Host ("  Activos      : {0}" -f $activos.Count)
Write-Host ("  Componentes  : {0}" -f $componentes.Count)
Write-Host ("  Accesorios   : {0}" -f $accesorios.Count)
Write-Host ("  Consumibles  : {0}" -f $consumibles.Count)
Write-Host ("  Licencias    : {0}" -f $licencias.Count)
Write-Host ("  TOTAL        : {0}" -f $inventario.Count) -ForegroundColor Cyan
if ($apiErrors -gt 0) {
    Write-Warn ("Hubo {0} consulta(s) con error; el listado puede estar incompleto." -f $apiErrors)
}

if ($inventario.Count -gt 0) {
    Write-Info "El CSV incluye ademas las notas de cada registro."
    $exp = Read-Host "  Exportar inventario completo a CSV en reportes_inventario? [S/N] (default: N)"
    if ($exp -in @('S','s','SI','Si','si','Y','y','YES','Yes','yes')) {
        try {
            $dir = Join-Path $scriptDir 'reportes_inventario'
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            $file = Join-Path $dir ("inventario_completo_{0}.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
            $inventario | Select-Object Tipo, Id, Nombre, Categoria, Fabricante, Modelo, Serial, AssetTag, Cantidad, Disponible, Minimo, Ubicacion, Estado, Asignado, Compania, Vence, Notas | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8
            Write-Ok "CSV guardado: $file"
        } catch {
            Write-Err "No se pudo guardar el CSV: $($_.Exception.Message)"
        }
    }
}

Write-Ok "Consulta terminada. No se modifico ningun dato en Snipe-IT."
if ($apiErrors -gt 0) { exit 1 } else { exit 0 }

@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title listaActivos - Listar activos en Snipe-IT
echo.
echo  Consultando la lista de activos en Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:LISTAACTIVOS_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# listaActivos.bat (bloque PowerShell embebido)
# Lista los activos registrados en Snipe-IT via API.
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
    Write-Host ("  [ERROR] {0}" -f $text) -ForegroundColor Red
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
    if ($global:LISTAACTIVOS_BAT) { return (Split-Path -Parent $global:LISTAACTIVOS_BAT) }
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

function Get-SnipeErrorMessage($res) {
    if (-not $res) { return 'respuesta vacia' }
    if ($res.messages) {
        if ($res.messages -is [string]) { return $res.messages }
        try { return ($res.messages | ConvertTo-Json -Compress -Depth 6) } catch { return [string]$res.messages }
    }
    return 'error desconocido'
}

function Get-NameOf($obj) {
    if (-not $obj) { return '' }
    if ($obj -is [string]) { return $obj }
    if ($obj.PSObject.Properties['name'] -and $obj.name) { return [string]$obj.name }
    if ($obj.PSObject.Properties['username'] -and $obj.username) { return [string]$obj.username }
    return ''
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
        if ($offset -gt 10000) { break }
    }
    return $rows
}

function Select-FilterOption {
    param(
        [string]$Label,
        [string]$Endpoint,
        [scriptblock]$Hint,
        [string]$BaseUrl,
        $Headers
    )
    $options = @()
    try {
        $options = @(Get-SnipeAll -baseUrl $BaseUrl -headers $Headers -endpoint $Endpoint)
    } catch {
        Write-Warn ("No se pudieron obtener opciones de {0}: {1}. Se omite este filtro." -f $Label, $_.Exception.Message)
        return $null
    }
    Write-Host ''
    Write-Host ("  === {0} ===" -f $Label) -ForegroundColor Yellow
    if ($options.Count -eq 0) {
        Write-Warn ("No hay opciones de {0} registradas. Se omite este filtro." -f $Label)
        return $null
    }
    Write-Info ("Opciones disponibles ({0}). Escriba el ID o el nombre; Enter = omitir:" -f $options.Count)
    foreach ($o in $options) {
        $extra = ''
        if ($Hint) { try { $extra = & $Hint $o } catch { $extra = '' } }
        if ($null -eq $extra) { $extra = '' }
        $showName = Get-NameOf $o
        if (-not $showName) { $showName = '(sin nombre)' }
        $line = ("[{0}] {1}" -f $o.id, $showName)
        if ($extra) { $line = $line + ("  -- {0}" -f $extra) }
        Write-Host ("    {0}" -f $line)
    }
    while ($true) {
        $sel = Read-Host ("  Seleccione {0} (ID o nombre; Enter = omitir)" -f $Label)
        if (-not $sel -or -not $sel.Trim()) { return $null }
        $s = $sel.Trim()
        $found = $null
        if ($s -match '^\d+$') {
            foreach ($o in $options) {
                if ([string]$o.id -eq $s) { $found = $o; break }
            }
            if (-not $found) {
                Write-Warn ("No existe el ID {0} en {1}. Intente de nuevo o Enter para omitir." -f $s, $Label)
                continue
            }
        } else {
            $exact = @($options | Where-Object {
                (Get-NameOf $_) -ieq $s -or ($_.PSObject.Properties['username'] -and $_.username -and ([string]$_.username -ieq $s))
            })
            if ($exact.Count -eq 1) {
                $found = $exact[0]
            } elseif ($exact.Count -gt 1) {
                $txt = ($exact | ForEach-Object { "[{0}] {1}" -f $_.id, (Get-NameOf $_) }) -join ' | '
                Write-Warn ("Varias coincidencias: {0}. Escriba el ID." -f $txt)
                continue
            } else {
                $pattern = [regex]::Escape($s)
                $partial = @($options | Where-Object {
                    (Get-NameOf $_) -match $pattern -or ($_.PSObject.Properties['username'] -and $_.username -and ([string]$_.username -match $pattern))
                })
                if ($partial.Count -eq 1) {
                    $found = $partial[0]
                } elseif ($partial.Count -gt 1) {
                    $previewItems = @($partial | Select-Object -First 15)
                    $txt = ($previewItems | ForEach-Object { "[{0}] {1}" -f $_.id, (Get-NameOf $_) }) -join ' | '
                    $more = ''
                    if ($partial.Count -gt 15) { $more = ' ...' }
                    Write-Warn ("Varias coincidencias ({0}): {1}{2}. Escriba el ID o un texto mas preciso." -f $partial.Count, $txt, $more)
                    continue
                } else {
                    Write-Warn ("No se encontro '{0}' en {1}. Intente de nuevo o Enter para omitir." -f $s, $Label)
                    continue
                }
            }
        }
        $display = Get-NameOf $found
        if (-not $display) { $display = [string]$found.id }
        Write-Ok ("{0} seleccionado: [{1}] {2}" -f $Label, $found.id, $display)
        return @{ Id = [string]$found.id; Name = $display }
    }
}

function Get-HardwareAll($baseUrl, $headers, $filters) {
    $rows = @()
    $limit = 500
    $offset = 0
    $total = $null
    while ($true) {
        $query = ("limit={0}&offset={1}&sort=id&order=asc" -f $limit, $offset)
        if ($filters) {
            foreach ($k in $filters.Keys) {
                if ($null -ne $filters[$k] -and [string]$filters[$k] -ne '') {
                    $query = $query + ("&{0}={1}" -f $k, [uri]::EscapeDataString([string]$filters[$k]))
                }
            }
        }
        $url = ("{0}/api/v1/hardware?{1}" -f $baseUrl, $query)
        $res = Invoke-Snipe -Method 'GET' -Uri $url -Headers $headers
        if ($null -eq $total -and $res -and $res.PSObject.Properties['total'] -and $null -ne $res.total) { $total = [int]$res.total }
        $batch = @()
        if ($res -and $res.rows) { $batch = @($res.rows) }
        if ($batch.Count -eq 0) { break }
        $rows += $batch
        $offset += $batch.Count
        if ($null -ne $total -and $offset -ge $total) { break }
        if ($batch.Count -lt $limit) { break }
        if ($offset -gt 100000) { break }
    }
    return @{ Rows = $rows; Total = $total }
}

$scriptDir = Get-ScriptDir
Write-Title "LISTA DE ACTIVOS - SNIPE-IT"
Write-Host ("  Equipo : {0}  Usuario: {1}  Fecha: {2}" -f $env:COMPUTERNAME, $env:USERNAME, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')) -ForegroundColor Gray
Write-Info "Solo lectura: este script no modifica ni borra datos en Snipe-IT."

Write-Section "CONFIGURACION SNIPE-IT"
$defaultUrl = Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_url.txt')
if (-not $defaultUrl -and $env:SNIPE_URL) { $defaultUrl = $env:SNIPE_URL }
if (-not $defaultUrl) { $defaultUrl = 'http://192.168.0.10' }
$urlInput = Read-Host ("  Ingrese URL de Snipe-IT [Enter = {0}]" -f $defaultUrl)
if (-not $urlInput -or -not $urlInput.Trim()) { $urlInput = $defaultUrl }
$baseUrl = Normalize-Url $urlInput

$token = Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_token.txt')
if ($token) {
    Write-Ok "Token cargado desde credenciales\snipe_token.txt"
} elseif ($env:SNIPE_TOKEN) {
    $token = $env:SNIPE_TOKEN.Trim()
    Write-Ok "Token cargado desde variable SNIPE_TOKEN"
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
    if ($msg -match '401|Unauthorized') { Write-Warn "Token invalido o revocado. Regenerar token en Snipe-IT o revisar credenciales\snipe_token.txt." }
    if ($msg -match '400') { Write-Warn "Verifique que la URL coincida con APP_URL del servidor." }
    exit 1
}

Write-Section "FILTROS"
$applyFilters = Read-Host "  Desea aplicar filtros? [S/N] (default: N)"
$filters = @{}
$filterDesc = @()
if ($applyFilters -in @('S','s','SI','Si','si','Y','y','YES','Yes','yes')) {
    Write-Info "En cada filtro puede escribir el ID o el nombre. Enter vacio = omitir ese filtro."

    $sel = Select-FilterOption -Label 'Estado' -Endpoint '/api/v1/statuslabels' -BaseUrl $baseUrl -Headers $headers -Hint {
        param($o)
        $parts = @()
        $t = ''
        if ($o.PSObject.Properties['type'] -and $o.type) { $t = [string]$o.type }
        elseif ($o.PSObject.Properties['type_meta'] -and $o.type_meta) { $t = [string]$o.type_meta }
        if ($t) { $parts += ("tipo: {0}" -f $t) }
        if ($o.PSObject.Properties['assets_count'] -and $null -ne $o.assets_count) { $parts += ("activos: {0}" -f $o.assets_count) }
        return ($parts -join ' | ')
    }
    if ($sel) { $filters['status_id'] = $sel.Id; $filterDesc += ("Estado: {0} (id={1})" -f $sel.Name, $sel.Id) }

    $sel = Select-FilterOption -Label 'Categoria' -Endpoint '/api/v1/categories' -BaseUrl $baseUrl -Headers $headers -Hint {
        param($o)
        $parts = @()
        if ($o.PSObject.Properties['category_type'] -and $o.category_type) { $parts += ("tipo: {0}" -f $o.category_type) }
        if ($o.PSObject.Properties['assets_count'] -and $null -ne $o.assets_count) { $parts += ("activos: {0}" -f $o.assets_count) }
        return ($parts -join ' | ')
    }
    if ($sel) { $filters['category_id'] = $sel.Id; $filterDesc += ("Categoria: {0} (id={1})" -f $sel.Name, $sel.Id) }

    $sel = Select-FilterOption -Label 'Modelo' -Endpoint '/api/v1/models' -BaseUrl $baseUrl -Headers $headers -Hint {
        param($o)
        $parts = @()
        if ($o.PSObject.Properties['category'] -and $o.category) { $c = Get-NameOf $o.category; if ($c) { $parts += ("categoria: {0}" -f $c) } }
        if ($o.PSObject.Properties['manufacturer'] -and $o.manufacturer) { $m = Get-NameOf $o.manufacturer; if ($m) { $parts += ("fabricante: {0}" -f $m) } }
        if ($o.PSObject.Properties['model_number'] -and $o.model_number) { $parts += ("nro: {0}" -f $o.model_number) }
        return ($parts -join ' | ')
    }
    if ($sel) { $filters['model_id'] = $sel.Id; $filterDesc += ("Modelo: {0} (id={1})" -f $sel.Name, $sel.Id) }

    $sel = Select-FilterOption -Label 'Ubicacion' -Endpoint '/api/v1/locations' -BaseUrl $baseUrl -Headers $headers -Hint {
        param($o)
        $parts = @()
        if ($o.PSObject.Properties['city'] -and $o.city) { $parts += [string]$o.city }
        if ($o.PSObject.Properties['address'] -and $o.address) { $parts += [string]$o.address }
        return ($parts -join ', ')
    }
    if ($sel) { $filters['location_id'] = $sel.Id; $filterDesc += ("Ubicacion: {0} (id={1})" -f $sel.Name, $sel.Id) }

    $sel = Select-FilterOption -Label 'Compania' -Endpoint '/api/v1/companies' -BaseUrl $baseUrl -Headers $headers -Hint {
        param($o)
        return ''
    }
    if ($sel) { $filters['company_id'] = $sel.Id; $filterDesc += ("Compania: {0} (id={1})" -f $sel.Name, $sel.Id) }

    $sel = Select-FilterOption -Label 'Asignado a (usuario)' -Endpoint '/api/v1/users' -BaseUrl $baseUrl -Headers $headers -Hint {
        param($o)
        $parts = @()
        if ($o.PSObject.Properties['username'] -and $o.username) { $parts += ("usuario: {0}" -f $o.username) }
        if ($o.PSObject.Properties['activated'] -and $null -ne $o.activated) {
            $act = 'No'
            if ($o.activated -eq $true -or [string]$o.activated -eq '1' -or [string]$o.activated -eq 'True') { $act = 'Si' }
            $parts += ("activado: {0}" -f $act)
        }
        return ($parts -join ' | ')
    }
    if ($sel) {
        $filters['assigned_to'] = $sel.Id
        $filters['assigned_type'] = 'App\Models\User'
        $filterDesc += ("Asignado a: {0} (id={1})" -f $sel.Name, $sel.Id)
    }

    if ($filterDesc.Count -eq 0) {
        Write-Info "No se selecciono ningun filtro. Se listaran todos los activos."
    } else {
        Write-Section "FILTROS SELECCIONADOS"
        foreach ($d in $filterDesc) { Write-Host ("  - {0}" -f $d) }
    }
} else {
    Write-Info "Sin filtros: se listaran todos los activos."
}

Write-Section "CONSULTANDO ACTIVOS"
if ($filterDesc.Count -gt 0) {
    Write-Info "Aplicando filtros seleccionados..."
} else {
    Write-Info "Sin filtro (todos los activos)."
}
$data = $null
try {
    $data = Get-HardwareAll $baseUrl $headers $filters
} catch {
    Write-Err "Fallo al consultar activos: $($_.Exception.Message)"
    if ("$($_.Exception.Message)" -match '401|Unauthorized') { Write-Warn "Token invalido o revocado." }
    exit 1
}

$rows = @($data.Rows)
$total = $data.Total
$lista = @()
foreach ($a in $rows) {
    $modelName = ''
    $catName = ''
    if ($a.model) {
        $modelName = Get-NameOf $a.model
        if ($a.model.category) { $catName = Get-NameOf $a.model.category }
    }
    $lista += [PSCustomObject]@{
        Id        = $a.id
        Tag       = $a.asset_tag
        Nombre    = $a.name
        Serial    = $a.serial
        Modelo    = $modelName
        Categoria = $catName
        Estado    = Get-NameOf $a.status_label
        Ubicacion = Get-NameOf $a.location
        Asignado  = Get-NameOf $a.assigned_to
        Compania  = Get-NameOf $a.company
    }
}

if ($lista.Count -eq 0) {
    Write-Alert "No se encontraron activos con los criterios indicados."
} else {
    $lista | Format-Table -AutoSize -Wrap
}

Write-Section "RESUMEN"
Write-Host ("  Activos listados : {0}" -f $lista.Count)
if ($filterDesc.Count -gt 0) {
    Write-Host "  Filtros aplicados:"
    foreach ($d in $filterDesc) { Write-Host ("    - {0}" -f $d) }
}
if ($null -ne $total) { Write-Host ("  Total reportado  : {0}" -f $total) }
if ($null -ne $total -and $total -gt $lista.Count) { Write-Warn "El servidor reporta mas activos de los recibidos ($($lista.Count) de $total)." }

if ($lista.Count -gt 0) {
    $exp = Read-Host "  Exportar listado a CSV en reportes_inventario? [S/N] (default: N)"
    if ($exp -in @('S','s','SI','Si','si','Y','y','YES','Yes','yes')) {
        try {
            $dir = Join-Path $scriptDir 'reportes_inventario'
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            $file = Join-Path $dir ("listaActivos_{0}.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
            $lista | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8
            Write-Ok "CSV guardado: $file"
        } catch {
            Write-Err "No se pudo guardar el CSV: $($_.Exception.Message)"
        }
    }
}

Write-Ok "Consulta terminada. No se modifico ningun dato en Snipe-IT."
exit 0

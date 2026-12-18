@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title detectaImpresora - Detectar impresoras y subir a Snipe-IT
echo.
echo  Detectando impresoras instaladas...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:DETECTAIMPRESORA_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# detectaImpresora.bat (bloque PowerShell embebido)
# Detecta impresoras instaladas (USB, red o locales), omite las
# virtuales (OneNote/XPS/PDF/Fax) y pregunta si subirlas a Snipe-IT
# como Activo. No sube nada sin confirmacion.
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
    Write-Host ("  [AVISO] {0}" -f $text) -ForegroundColor Red -BackgroundColor White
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
    if ($global:DETECTAIMPRESORA_BAT) { return (Split-Path -Parent $global:DETECTAIMPRESORA_BAT) }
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
    $params = @{
        Method          = $Method
        Uri             = $Uri
        Headers         = $Headers
        ContentType     = 'application/json; charset=utf-8'
        UseBasicParsing = $true
    }
    if ($null -ne $Body) {
        $json = $Body | ConvertTo-Json -Depth 8 -Compress
        $params.Body = [System.Text.Encoding]::UTF8.GetBytes($json)
    }
    return Invoke-RestMethod @params
}

function Get-SnipeAll($baseUrl, $headers, $endpoint, $search) {
    $rows = @()
    $url = "$baseUrl$endpoint" + "?limit=500&offset=0"
    if ($search) { $url += "&search=" + [uri]::EscapeDataString($search) }
    $res = Invoke-Snipe -Method 'GET' -Uri $url -Headers $headers
    if ($res -and $res.rows) { $rows += @($res.rows) }
    elseif ($res -is [System.Array]) { $rows += @($res) }
    return $rows
}

function Get-SnipeErrorMessage($res) {
    if (-not $res) { return 'respuesta vacia' }
    if ($res.messages) {
        if ($res.messages -is [string]) { return $res.messages }
        try { return ($res.messages | ConvertTo-Json -Compress -Depth 4) } catch { return [string]$res.messages }
    }
    return 'error desconocido'
}

function Find-ByName($items, $name) {
    if (-not $name) { return $null }
    $n = $name.Trim().ToLowerInvariant()
    foreach ($it in @($items)) {
        if ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n) { return $it }
    }
    return $null
}

function Normalize-CategoryType($value) {
    if (-not $value) { return '' }
    $v = $value.ToString().Trim().ToLowerInvariant()
    switch ($v) {
        'asset' { return 'asset' }
        'activo' { return 'asset' }
        'activos' { return 'asset' }
        'accessory' { return 'accessory' }
        'accesorio' { return 'accessory' }
        'accesorios' { return 'accessory' }
        default { return $v }
    }
}

function Ensure-Category($baseUrl, $headers, $name, $categoryType) {
    $wantedType = Normalize-CategoryType $categoryType
    $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/categories' $name)
    $n = $name.Trim().ToLowerInvariant()
    foreach ($it in $all) {
        $sameName = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n)
        $itType = Normalize-CategoryType $it.category_type
        $sameType = (-not $itType) -or ($itType -eq $wantedType)
        if ($sameName -and $sameType) { return $it }
    }
    $altName = $name
    $conflict = $null
    foreach ($it in $all) {
        if ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n) { $conflict = $it; break }
    }
    if ($conflict) {
        $suffix = if ($wantedType -eq 'asset') { 'Activos' } elseif ($wantedType -eq 'accessory') { 'Accesorios' } else { $wantedType }
        $altName = "$name ($suffix)"
        $all2 = @(Get-SnipeAll $baseUrl $headers '/api/v1/categories' $altName)
        foreach ($it in $all2) {
            $sameName2 = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $altName.ToLowerInvariant())
            $itType2 = Normalize-CategoryType $it.category_type
            if ($sameName2 -and ((-not $itType2) -or ($itType2 -eq $wantedType))) { return $it }
        }
    }
    $body = @{ name = $altName; category_type = $wantedType }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/categories" -Headers $headers -Body $body
    if ($res -and $res.status -eq 'error') { throw ("Categoria '$altName': " + (Get-SnipeErrorMessage $res)) }
    if ($res -and $res.payload -and $res.payload.id) { return $res.payload }
    if ($res -and $res.id) { return $res }
    $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/categories' $altName)
    foreach ($it in $all) {
        if ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $altName.ToLowerInvariant()) { return $it }
    }
    throw "No se pudo crear/obtener categoria '$altName'."
}

function Ensure-Manufacturer($baseUrl, $headers, $name) {
    if (-not $name -or $name.Trim() -eq '') { $name = 'Generico' }
    $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/manufacturers' $name)
    $found = Find-ByName $all $name
    if ($found) { return $found }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/manufacturers" -Headers $headers -Body @{ name = $name }
    if ($res -and $res.status -eq 'error') { throw ("Fabricante '$name': " + (Get-SnipeErrorMessage $res)) }
    if ($res -and $res.payload -and $res.payload.id) { return $res.payload }
    if ($res -and $res.id) { return $res }
    $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/manufacturers' $name)
    $found = Find-ByName $all $name
    if ($found) { return $found }
    throw "No se pudo crear/obtener fabricante '$name'."
}

function Ensure-Model($baseUrl, $headers, $name, $categoryId, $manufacturerId, $modelNumber) {
    if (-not $name -or $name.Trim() -eq '') { $name = 'Modelo generico' }
    $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/models' $name)
    $n = $name.Trim().ToLowerInvariant()
    $mn = if ($modelNumber) { $modelNumber.Trim().ToLowerInvariant() } else { '' }
    foreach ($it in $all) {
        $sameName = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n)
        $sameCat = ($null -eq $categoryId -or $it.category_id -eq $categoryId -or ($it.category -and $it.category.id -eq $categoryId))
        $sameMfr = ($null -eq $manufacturerId -or $it.manufacturer_id -eq $manufacturerId -or ($it.manufacturer -and $it.manufacturer.id -eq $manufacturerId))
        $itMn = if ($it.model_number) { $it.model_number.ToString().Trim().ToLowerInvariant() } else { '' }
        $sameMn = (-not $mn) -or ($itMn -eq $mn)
        if ($sameName -and $sameCat -and $sameMfr -and $sameMn) { return $it }
    }
    foreach ($it in $all) {
        $sameName = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n)
        $itMn = if ($it.model_number) { $it.model_number.ToString().Trim().ToLowerInvariant() } else { '' }
        if ($sameName -and $itMn -eq $mn) { return $it }
    }
    $body = @{ name = $name; category_id = $categoryId; manufacturer_id = $manufacturerId }
    if ($modelNumber) { $body.model_number = $modelNumber }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/models" -Headers $headers -Body $body
    if ($res -and $res.status -eq 'error') { throw ("Modelo '$name': " + (Get-SnipeErrorMessage $res)) }
    if ($res -and $res.payload -and $res.payload.id) { return $res.payload }
    if ($res -and $res.id) { return $res }
    $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/models' $name)
    foreach ($it in $all) {
        $sameName = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n)
        $itMn = if ($it.model_number) { $it.model_number.ToString().Trim().ToLowerInvariant() } else { '' }
        if ($sameName -and $itMn -eq $mn) { return $it }
    }
    throw "No se pudo crear/obtener modelo '$name'."
}

function Find-AssetBySerial($baseUrl, $headers, $serial) {
    if (-not $serial) { return $null }
    $url = "$baseUrl/api/v1/hardware/byserial/" + [uri]::EscapeDataString($serial)
    try {
        $res = Invoke-Snipe -Method 'GET' -Uri $url -Headers $headers
        if ($res -and $res.rows) {
            $rows = @($res.rows)
            if ($rows.Count -gt 0) { return $rows[0] }
        }
        if ($res -and $res.id) { return $res }
    } catch {}
    try {
        $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/hardware' $serial)
        foreach ($a in $all) {
            if ($a.serial -and $a.serial.ToString().Trim().ToLowerInvariant() -eq $serial.Trim().ToLowerInvariant()) { return $a }
        }
    } catch {}
    return $null
}

function Find-AssetByAssetTag($baseUrl, $headers, $assetTag) {
    if (-not $assetTag) { return $null }
    $url = "$baseUrl/api/v1/hardware/bytag/" + [uri]::EscapeDataString($assetTag)
    try {
        $res = Invoke-Snipe -Method 'GET' -Uri $url -Headers $headers
        if ($res -and $res.id) { return $res }
    } catch {}
    return $null
}

function Find-AssetByName($baseUrl, $headers, $name) {
    if (-not $name) { return $null }
    try {
        $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/hardware' $name)
        foreach ($a in $all) {
            if ($a.name -and $a.name.ToString().Trim().ToLowerInvariant() -eq $name.Trim().ToLowerInvariant()) { return $a }
        }
    } catch {}
    return $null
}

function Get-PrinterAssetTag($name, $port, $hostName) {
    $raw = ("{0}|{1}|{2}" -f $name, $port, $hostName).ToUpperInvariant()
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($raw)
    $hash = ($sha.ComputeHash($bytes) | ForEach-Object { $_.ToString('X2') }) -join ''
    $sha.Dispose()
    $clean = ($name.ToUpperInvariant() -replace '[^A-Z0-9]', '')
    if ($clean.Length -gt 18) { $clean = $clean.Substring(0, 18) }
    if (-not $clean) { $clean = 'IMPRESORA' }
    return ("PRN-{0}-{1}" -f $clean, $hash.Substring(0, 8))
}

function Upsert-Asset($baseUrl, $headers, $item) {
    $category = Ensure-Category $baseUrl $headers $item.CategoryName 'asset'
    $mfr = Ensure-Manufacturer $baseUrl $headers $item.Manufacturer
    $model = Ensure-Model $baseUrl $headers $item.ModelName $category.id $mfr.id $item.ModelNumber

    $existing = $null
    if ($item.Serial) { $existing = Find-AssetBySerial $baseUrl $headers $item.Serial }
    if (-not $existing -and $item.AssetTag) { $existing = Find-AssetByAssetTag $baseUrl $headers $item.AssetTag }
    if (-not $existing -and $item.Name) { $existing = Find-AssetByName $baseUrl $headers $item.Name }

    $statusId = $item.StatusId
    if (-not $statusId) { $statusId = 2 }
    $body = @{ name = $item.Name; model_id = $model.id; status_id = [int]$statusId }
    if ($item.Serial) { $body.serial = $item.Serial }
    if ($item.AssetTag) { $body.asset_tag = $item.AssetTag }
    if ($item.Notes) { $body.notes = $item.Notes }

    if ($existing -and $existing.id) {
        $patchBody = @{}
        foreach ($k in $body.Keys) {
            if ($k -ne 'asset_tag') { $patchBody[$k] = $body[$k] }
        }
        $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/hardware/{0}" -f $existing.id) -Headers $headers -Body $patchBody
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        return @{ action = 'actualizado'; id = $existing.id; result = $res }
    }
    if (-not $body.asset_tag) {
        $body.asset_tag = ("PRN-{0}" -f ([guid]::NewGuid().ToString('N').Substring(0, 12).ToUpperInvariant()))
    }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/hardware" -Headers $headers -Body $body
    if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
    $id = $null
    if ($res -and $res.payload -and $res.payload.id) { $id = $res.payload.id }
    elseif ($res -and $res.id) { $id = $res.id }
    return @{ action = 'creado'; id = $id; result = $res }
}

function Get-DefaultStatusId($baseUrl, $headers) {
    $res = Invoke-Snipe -Method 'GET' -Uri "$baseUrl/api/v1/statuslabels?limit=500" -Headers $headers
    $rows = @()
    if ($res -and $res.rows) { $rows = @($res.rows) } elseif ($res -is [System.Array]) { $rows = @($res) }
    $fallback = $null
    foreach ($r in $rows) {
        if ($null -eq $fallback) { $fallback = $r.id }
        if (([string]$r.type).ToLowerInvariant() -eq 'deployable') { return [int]$r.id }
    }
    return $fallback
}

function Convert-ToBool($value) {
    if ($value -is [bool]) { return $value }
    if ($null -eq $value) { return $false }
    $s = [string]$value
    return ($s -eq 'True' -or $s -eq '1' -or $s -eq 'Yes' -or $s -eq 'Si')
}

function Get-PrinterManufacturer($name, $driver) {
    $s = ("{0} {1}" -f $name, $driver)
    if ($s -match 'HP|Hewlett|LaserJet|DeskJet|OfficeJet') { return 'HP' }
    if ($s -match 'Epson|WorkForce|EcoTank') { return 'Epson' }
    if ($s -match 'Canon|PIXMA|imageCLASS|i-SENSYS') { return 'Canon' }
    if ($s -match 'Brother') { return 'Brother' }
    if ($s -match 'Samsung') { return 'Samsung' }
    if ($s -match 'Xerox') { return 'Xerox' }
    if ($s -match 'Ricoh') { return 'Ricoh' }
    if ($s -match 'Kyocera|ECOSYS') { return 'Kyocera' }
    if ($s -match 'Konica|Minolta') { return 'Konica Minolta' }
    if ($s -match 'Lexmark') { return 'Lexmark' }
    if ($s -match 'Dell') { return 'Dell' }
    if ($s -match 'Sharp') { return 'Sharp' }
    if ($s -match 'Toshiba') { return 'Toshiba' }
    if ($s -match 'OKI|Oki') { return 'OKI' }
    if ($s -match 'Pantum') { return 'Pantum' }
    return 'Generico'
}

function Test-VirtualPrinter($name, $driver, $port) {
    $s = ("{0} {1} {2}" -f $name, $driver, $port)
    if ($s -match 'OneNote|XPS Document Writer|Microsoft Print to PDF|Send to Microsoft OneNote|Shared Fax|SHRFAX|PORTPROMPT|nul:') { return $true }
    if ($port -match '^(PORTPROMPT:|nul:|SHRFAX:)') { return $true }
    return $false
}

function Get-PrinterConnectionType($port, $networkFlag) {
    if ($port -match '^USB\d+') { return 'USB' }
    if ($networkFlag) { return 'Red' }
    if ($port -match '^WSD-') { return 'Red' }
    if ($port -match '^IP_') { return 'Red' }
    if ($port -match '^\d{1,3}(\.\d{1,3}){3}') { return 'Red' }
    if ($port -match '^https?://') { return 'Red' }
    if ($port.StartsWith('\\')) { return 'Red' }
    if ($port -match '^(LPT|COM)\d+') { return 'Local' }
    return 'Local'
}

function New-PrinterItem($gp, $wmi) {
    $name = ''
    $driver = ''
    $port = ''
    $type = ''
    $shared = $false
    $published = $false
    $status = ''
    $default = $false
    $local = $false
    $network = $false
    $server = ''
    $share = ''
    $comment = ''
    $location = ''

    if ($gp) {
        $name = [string]$gp.Name
        $driver = [string]$gp.DriverName
        $port = [string]$gp.PortName
        $type = [string]$gp.Type
        $shared = Convert-ToBool $gp.Shared
        $published = Convert-ToBool $gp.Published
        $status = [string]$gp.PrinterStatus
    }
    if ($wmi) {
        if (-not $name) { $name = [string]$wmi.Name }
        if (-not $driver) { $driver = [string]$wmi.DriverName }
        if (-not $port) { $port = [string]$wmi.PortName }
        $default = Convert-ToBool $wmi.Default
        $local = Convert-ToBool $wmi.Local
        $network = Convert-ToBool $wmi.Network
        $shared = $shared -or (Convert-ToBool $wmi.Shared)
        $server = [string]$wmi.ServerName
        $share = [string]$wmi.ShareName
        $comment = [string]$wmi.Comment
        $location = [string]$wmi.Location
        if (-not $status) { $status = [string]$wmi.Status }
        if ((Convert-ToBool $wmi.WorkOffline) -and $status -notmatch 'Offline') { $status = ($status + ' / Offline').Trim() }
    }

    $virtual = Test-VirtualPrinter $name $driver $port
    $conn = Get-PrinterConnectionType $port $network
    return [PSCustomObject]@{
        Name        = $name
        DriverName  = $driver
        PortName    = $port
        Type        = $type
        Shared      = $shared
        Published   = $published
        Status      = $status
        Default     = $default
        Local       = $local
        Network     = $network
        ServerName  = $server
        ShareName   = $share
        Comment     = $comment
        Location    = $location
        Virtual     = $virtual
        Connection  = $conn
    }
}

function Get-Printers {
    $items = @()
    $wmiMap = @{}
    try {
        foreach ($w in @(Get-CimInstance Win32_Printer -ErrorAction SilentlyContinue)) {
            if ($w.Name) { $wmiMap[[string]$w.Name] = $w }
        }
    } catch {}
    $seen = @{}
    try {
        $printers = @(Get-Printer -ErrorAction Stop)
        foreach ($p in $printers) {
            $name = [string]$p.Name
            if (-not $name) { continue }
            $seen[$name] = $true
            $w = $null
            if ($wmiMap.ContainsKey($name)) { $w = $wmiMap[$name] }
            $items += New-PrinterItem $p $w
        }
    } catch {}
    foreach ($w in @($wmiMap.Values)) {
        if (-not $seen.ContainsKey([string]$w.Name)) { $items += New-PrinterItem $null $w }
    }
    return $items
}

# ------------------- MAIN -------------------
$scriptDir = Get-ScriptDir
$hostName = $env:COMPUTERNAME
$userName = $env:USERNAME

Write-Title "DETECTAR IMPRESORAS Y SUBIR A SNIPE-IT"
Write-Host ("  Equipo : {0}" -f $hostName) -ForegroundColor Gray
Write-Host ("  Usuario: {0}" -f $userName) -ForegroundColor Gray
Write-Host ("  Fecha  : {0}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')) -ForegroundColor Gray
Write-Info "Se detectan impresoras fisicas (USB, red o locales). Las virtuales se omiten."
Write-Info "Solo se sube a Snipe-IT lo que usted confirme."

Write-Section "IMPRESORAS DETECTADAS"
$allPrinters = @(Get-Printers)
if ($allPrinters.Count -eq 0) {
    Write-Alert "No se detectaron impresoras instaladas."
    Write-Info "Instale la impresora (USB o red) y vuelva a ejecutar el script."
    exit 0
}

$virtualPrinters = @($allPrinters | Where-Object { $_.Virtual })
$printers = @($allPrinters | Where-Object { -not $_.Virtual })
if ($virtualPrinters.Count -gt 0) {
    Write-Info ("Se omiten {0} impresora(s) virtual(es): {1}" -f $virtualPrinters.Count, (($virtualPrinters | ForEach-Object { $_.Name }) -join ', '))
}
if ($printers.Count -eq 0) {
    Write-Alert "Solo se detectaron impresoras virtuales (OneNote/XPS/PDF/Fax). No hay impresoras fisicas para subir."
    exit 0
}

$idx = 0
foreach ($p in $printers) {
    $idx++
    $tagColor = 'White'
    if ($p.Connection -eq 'USB') { $tagColor = 'Green' }
    elseif ($p.Connection -eq 'Red') { $tagColor = 'Cyan' }
    Write-Host ("  [{0}] [{1}] {2}" -f $idx, $p.Connection, $p.Name) -ForegroundColor $tagColor
    Write-Host ("       Driver : {0}" -f $p.DriverName)
    Write-Host ("       Puerto : {0}" -f $p.PortName)
    Write-Host ("       Estado : {0}   Predeterminada: {1}   Compartida: {2}" -f $p.Status, $(if ($p.Default) { 'Si' } else { 'No' }), $(if ($p.Shared) { 'Si' } else { 'No' }))
    if ($p.Location) { Write-Host ("       Ubicacion: {0}" -f $p.Location) }
    if ($p.Comment) { Write-Host ("       Comentario: {0}" -f $p.Comment) }
}

Write-Section "SELECCION PARA SNIPE-IT"
Write-Info ("Se detectaron {0} impresora(s) fisica(s)." -f $printers.Count)
Write-Info "Las impresoras se registran como ACTIVO (categoria Impresoras)."

$selected = @()
$idx = 0
foreach ($p in $printers) {
    $idx++
    Write-Host ''
    Write-Host ('-' * 78) -ForegroundColor DarkGray
    Write-Host ("  [{0}/{1}] [{2}] {3}" -f $idx, $printers.Count, $p.Connection, $p.Name) -ForegroundColor White
    Write-Host ("       Driver : {0}" -f $p.DriverName)
    Write-Host ("       Puerto : {0}" -f $p.PortName)
    Write-Host ("       Estado : {0}" -f $p.Status)
    if ($p.Connection -eq 'USB') {
        Write-Host "       Recomendacion: ACTIVO (impresora USB conectada a este equipo)." -ForegroundColor Green
    } elseif ($p.Connection -eq 'Red') {
        Write-Host "       Recomendacion: ACTIVO (impresora de red; verifique si ya existe en Snipe-IT)." -ForegroundColor Cyan
    } else {
        Write-Host "       Recomendacion: ACTIVO (impresora local)." -ForegroundColor Cyan
    }

    $upload = Read-Host "  Desea subir esta impresora a Snipe-IT? [S/N] (default: N)"
    if ($upload -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')) {
        Write-Info "Omitida. No se subira a Snipe-IT."
        continue
    }

    $defaultName = ("Impresora {0} ({1})" -f $p.Name, $hostName)
    $uploadName = $defaultName
    $newName = Read-Host ("  Nombre en Snipe-IT (Enter = '{0}')" -f $defaultName)
    if ($newName -and $newName.Trim()) { $uploadName = $newName.Trim() }

    Write-Host "       Numero de serie: reviselo en la etiqueta de la impresora (parte trasera/inferior)." -ForegroundColor DarkGray
    $serial = Read-Host "  Numero de serie (Enter = sin serial)"
    if ($serial -and $serial.Trim()) {
        $serial = $serial.Trim()
        Write-Ok ("Serial ingresado: {0}" -f $serial)
    } else {
        $serial = $null
        Write-Warn "No se ingreso serial. El activo se identificara por nombre+puerto+equipo (asset tag estable)."
    }

    $selected += [PSCustomObject]@{
        Printer = $p
        Nombre  = $uploadName
        Serial  = $serial
    }
}

if ($selected.Count -eq 0) {
    Write-Section "RESULTADO"
    Write-Info "No se selecciono ninguna impresora para subir. No se modifico Snipe-IT."
    exit 0
}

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
if (-not $token) {
    Write-Err "Token vacio. No se puede subir a Snipe-IT."
    exit 1
}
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

try {
    $assetStatusId = Get-DefaultStatusId $baseUrl $headers
    if (-not $assetStatusId) { throw "No se encontro Status Label desplegable." }
    Write-Ok ("Estado por defecto para activos: id={0}" -f $assetStatusId)
} catch {
    Write-Err ("No se pudo obtener el estado por defecto: {0}" -f $_.Exception.Message)
    exit 1
}

Write-Section "SUBIENDO A SNIPE-IT"
$results = @()
$okCount = 0
$errCount = 0
foreach ($s in $selected) {
    $p = $s.Printer
    $assetTag = Get-PrinterAssetTag $p.Name $p.PortName $hostName
    $serialTxt = if ($s.Serial) { $s.Serial } else { '(sin serial)' }
    $notes = ("Detectada en {0} el {1}. Impresora: {2}. Driver: {3}. Puerto: {4}. Conexion: {5}. Estado: {6}. Predeterminada: {7}. Compartida: {8}. Ubicacion: {9}. Comentario: {10}. Registrada por detectaImpresora.bat." -f $hostName, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $p.Name, $p.DriverName, $p.PortName, $p.Connection, $p.Status, $(if ($p.Default) { 'Si' } else { 'No' }), $(if ($p.Shared) { 'Si' } else { 'No' }), $(if ($p.Location) { $p.Location } else { '(vacia)' }), $(if ($p.Comment) { $p.Comment } else { '(vacio)' }))
    $item = [PSCustomObject]@{
        Name         = $s.Nombre
        Manufacturer = Get-PrinterManufacturer $p.Name $p.DriverName
        ModelName    = $p.Name
        ModelNumber  = ''
        Serial       = $s.Serial
        CategoryName = 'Impresoras'
        TagPrefix    = 'PRN'
        Notes        = $notes
        StatusId     = $assetStatusId
        AssetTag     = $assetTag
    }

    try {
        $r = Upsert-Asset -baseUrl $baseUrl -headers $headers -item $item
        $idTxt = if ($r.id) { $r.id } else { '(sin id devuelto)' }
        Write-Ok ("Activo {0} en Snipe-IT (ID: {1}, tag: {2})" -f $r.action, $idTxt, $assetTag)
        if (-not $r.id) { Write-Warn "La API no devolvio ID; verifique en Snipe-IT si se creo el registro." }
        $results += [PSCustomObject]@{ Nombre = $s.Nombre; Conexion = $p.Connection; Accion = $r.action; SnipeId = $r.id; AssetTag = $assetTag; Serial = $serialTxt }
        $okCount++
    } catch {
        $msg = $_.Exception.Message
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $msg = $msg + " | " + $_.ErrorDetails.Message }
        Write-Err ("Fallo al subir: {0}" -f $msg)
        $results += [PSCustomObject]@{ Nombre = $s.Nombre; Conexion = $p.Connection; Accion = 'error'; SnipeId = ''; AssetTag = $assetTag; Serial = $serialTxt }
        $errCount++
    }
}

Write-Section "RESUMEN"
if ($results.Count -gt 0) {
    $results | Select-Object Nombre, Conexion, Accion, SnipeId, AssetTag, Serial | Format-Table -AutoSize -Wrap
}
Write-Host ("  Subidas/actualizadas: {0}" -f $okCount) -ForegroundColor Green
Write-Host ("  Errores             : {0}" -f $errCount) -ForegroundColor Red
Write-Info "Solo se subieron las impresoras que usted confirmo. No se borro ningun dato."
Write-Info "El asset tag es estable por nombre+puerto+equipo: al repetir la ejecucion se actualiza el mismo activo."

if ($errCount -gt 0) { exit 1 } else { exit 0 }

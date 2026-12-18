@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title detectaNuevoUsb - Detectar USB nuevo y subir a Snipe-IT
echo.
echo  Detectando unidades USB conectadas...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:DETECTANUEVOUSB_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# detectaNuevoUsb.bat (bloque PowerShell embebido)
# Detecta unidades de almacenamiento USB conectadas, marca las
# nuevas (segun historial local) y pregunta si subirlas a Snipe-IT
# como Activo o Accesorio. No sube nada sin confirmacion.
# Historial local: reportes_inventario\usb_historial.json (ignorado por Git)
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
    if ($global:DETECTANUEVOUSB_BAT) { return (Split-Path -Parent $global:DETECTANUEVOUSB_BAT) }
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

function New-AssetTag($prefix, $serial) {
    $base = if ($serial) { $serial } else { [guid]::NewGuid().ToString('N').Substring(0,12) }
    $clean = ($base.ToUpperInvariant() -replace '[^A-Z0-9\-]', '')
    if ($clean.Length -gt 20) { $clean = $clean.Substring(0,20) }
    return "$prefix-$clean"
}

function Upsert-Asset($baseUrl, $headers, $item) {
    $category = Ensure-Category $baseUrl $headers $item.CategoryName 'asset'
    $mfr = Ensure-Manufacturer $baseUrl $headers $item.Manufacturer
    $model = Ensure-Model $baseUrl $headers $item.ModelName $category.id $mfr.id $item.ModelNumber

    $existing = $null
    if ($item.Serial) { $existing = Find-AssetBySerial $baseUrl $headers $item.Serial }
    if (-not $existing -and $item.AssetTag) { $existing = Find-AssetByAssetTag $baseUrl $headers $item.AssetTag }

    $statusId = $item.StatusId
    if (-not $statusId) { $statusId = 2 }
    $body = @{ name = $item.Name; model_id = $model.id; status_id = [int]$statusId }
    if ($item.Serial) { $body.serial = $item.Serial }
    if ($item.AssetTag) { $body.asset_tag = $item.AssetTag }
    if ($item.Notes) { $body.notes = $item.Notes }

    if ($existing -and $existing.id) {
        $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/hardware/{0}" -f $existing.id) -Headers $headers -Body $body
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        return @{ action = 'actualizado'; id = $existing.id; result = $res }
    }
    if (-not $body.asset_tag) { $body.asset_tag = New-AssetTag $item.TagPrefix $item.Serial }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/hardware" -Headers $headers -Body $body
    if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
    $id = $null
    if ($res -and $res.payload -and $res.payload.id) { $id = $res.payload.id }
    elseif ($res -and $res.id) { $id = $res.id }
    return @{ action = 'creado'; id = $id; result = $res }
}

function Upsert-Accessory($baseUrl, $headers, $item) {
    $category = Ensure-Category $baseUrl $headers $item.CategoryName 'accessory'
    $mfr = Ensure-Manufacturer $baseUrl $headers $item.Manufacturer
    $all = @(Get-SnipeAll $baseUrl $headers '/api/v1/accessories' $item.Name)
    $existing = Find-ByName $all $item.Name
    $body = @{ name = $item.Name; category_id = $category.id; qty = 1; manufacturer_id = $mfr.id }
    if ($item.ModelNumber) { $body.model_number = $item.ModelNumber }
    if ($item.Notes) { $body.notes = $item.Notes }

    if ($existing -and $existing.id) {
        $body.Remove('qty') | Out-Null
        $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/accessories/{0}" -f $existing.id) -Headers $headers -Body $body
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        return @{ action = 'actualizado'; id = $existing.id; result = $res }
    }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/accessories" -Headers $headers -Body $body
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

function Get-UsbManufacturer($modelName) {
    $m = [string]$modelName
    if ($m -match 'SanDisk|Cruzer') { return 'SanDisk' }
    if ($m -match 'Kingston|DataTraveler') { return 'Kingston' }
    if ($m -match 'Samsung') { return 'Samsung' }
    if ($m -match 'Toshiba|Kioxia') { return 'Toshiba' }
    if ($m -match 'Seagate') { return 'Seagate' }
    if ($m -match 'Western Digital|WD') { return 'Western Digital' }
    if ($m -match 'Verbatim') { return 'Verbatim' }
    if ($m -match 'Lexar') { return 'Lexar' }
    if ($m -match 'PNY') { return 'PNY' }
    if ($m -match 'Corsair') { return 'Corsair' }
    if ($m -match 'HP|Hewlett') { return 'HP' }
    if ($m -match 'Sony') { return 'Sony' }
    return 'Generico'
}

function Get-UsbVolumeInfo($diskNumber) {
    $letters = @()
    $vols = @()
    try {
        $parts = @(Get-Partition -DiskNumber $diskNumber -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter })
        foreach ($p in $parts) {
            $dl = [string]$p.DriveLetter
            $letters += ("{0}:" -f $dl)
            $v = Get-Volume -DriveLetter $dl -ErrorAction SilentlyContinue
            if ($v) {
                $label = '(sin etiqueta)'
                if ($v.FileSystemLabel) { $label = [string]$v.FileSystemLabel }
                $size = 0
                $free = 0
                if ($null -ne $v.Size) { $size = [double]$v.Size }
                if ($null -ne $v.SizeRemaining) { $free = [double]$v.SizeRemaining }
                $vols += ("{0}: {1} ({2:N1} GB libres / {3:N1} GB)" -f $dl, $label, ($free/1GB), ($size/1GB))
            } else {
                $vols += ("{0}:" -f $dl)
            }
        }
    } catch {}
    return [PSCustomObject]@{ Letters = ($letters -join ','); Details = ($vols -join ' | ') }
}

function Get-UsbFingerprint($item) {
    if ($item.Serial -and $item.Serial.Trim()) { return 'SN:' + $item.Serial.Trim().ToUpperInvariant() }
    $raw = ('{0}|{1}|{2}|{3}' -f $item.ModelName, $item.SizeGB, $item.VolumeLetters, $item.VolumeDetails)
    return 'FP:' + $raw.ToUpperInvariant()
}

function Get-UsbDisks {
    $items = @()
    $usedGetDisk = $false
    try {
        $disks = @(Get-Disk -ErrorAction Stop | Where-Object { $_.BusType -eq 'USB' })
        foreach ($d in $disks) {
            $usedGetDisk = $true
            $vol = Get-UsbVolumeInfo $d.Number
            $wmi = $null
            try {
                $wmi = Get-CimInstance Win32_DiskDrive -ErrorAction SilentlyContinue | Where-Object { $_.InterfaceType -eq 'USB' -and $_.Index -eq $d.Number } | Select-Object -First 1
            } catch {}
            $serial = ''
            if ($d.SerialNumber) { $serial = ([string]$d.SerialNumber -replace '\s+', ' ').Trim() }
            if ((-not $serial -or $serial -match '^(default string|none|0+)$') -and $wmi -and $wmi.SerialNumber) {
                $serial = ([string]$wmi.SerialNumber -replace '\s+', ' ').Trim()
            }
            $modelName = ''
            if ($d.FriendlyName) { $modelName = [string]$d.FriendlyName } elseif ($d.Model) { $modelName = [string]$d.Model }
            $sizeGB = 0
            if ($null -ne $d.Size) { $sizeGB = [math]::Round(([double]$d.Size/1GB), 2) }
            $item = [PSCustomObject]@{
                DiskNumber    = $d.Number
                ModelName     = $modelName
                Serial        = $serial
                SizeGB        = $sizeGB
                VolumeLetters = $vol.Letters
                VolumeDetails = $vol.Details
                Bus           = 'USB'
                Status        = [string]$d.OperationalStatus
                PnpId         = if ($wmi) { [string]$wmi.PNPDeviceID } else { '' }
                Fingerprint   = ''
                Nuevo         = $true
                Visto         = $null
                Name          = ("USB {0} ({1})" -f $modelName, $env:COMPUTERNAME)
            }
            $item.Fingerprint = Get-UsbFingerprint $item
            $items += $item
        }
    } catch {}
    if (-not $usedGetDisk) {
        try {
            $wmiDisks = @(Get-CimInstance Win32_DiskDrive -ErrorAction SilentlyContinue | Where-Object { $_.InterfaceType -eq 'USB' })
            foreach ($w in $wmiDisks) {
                $vol = Get-UsbVolumeInfo ([int]$w.Index)
                $serial = ''
                if ($w.SerialNumber) { $serial = ([string]$w.SerialNumber -replace '\s+', ' ').Trim() }
                $modelName = [string]$w.Model
                $sizeGB = 0
                if ($null -ne $w.Size) { $sizeGB = [math]::Round(([double]$w.Size/1GB), 2) }
                $item = [PSCustomObject]@{
                    DiskNumber    = [int]$w.Index
                    ModelName     = $modelName
                    Serial        = $serial
                    SizeGB        = $sizeGB
                    VolumeLetters = $vol.Letters
                    VolumeDetails = $vol.Details
                    Bus           = 'USB'
                    Status        = [string]$w.Status
                    PnpId         = [string]$w.PNPDeviceID
                    Fingerprint   = ''
                    Nuevo         = $true
                    Visto         = $null
                    Name          = ("USB {0} ({1})" -f $modelName, $env:COMPUTERNAME)
                }
                $item.Fingerprint = Get-UsbFingerprint $item
                $items += $item
            }
        } catch {}
    }
    return $items
}

function Read-UsbHistory($path) {
    if (-not (Test-Path -LiteralPath $path)) { return @() }
    try {
        $raw = Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
        if (-not $raw -or -not $raw.Trim()) { return @() }
        $h = $raw | ConvertFrom-Json
        return @($h)
    } catch {
        return @()
    }
}

function Save-UsbHistory($path, $history) {
    $dir = Split-Path -Parent $path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $arr = @($history)
    $json = '[]'
    if ($arr.Count -gt 0) { $json = ConvertTo-Json -InputObject $arr -Depth 6 }
    Set-Content -LiteralPath $path -Value $json -Encoding UTF8
}

function Add-UsbHistoryEntry($path, $item, $snipeType, $action, $snipeId) {
    $history = @(Read-UsbHistory $path)
    $entry = [PSCustomObject]@{
        Fingerprint = $item.Fingerprint
        Serial      = $item.Serial
        Nombre      = $item.Name
        Modelo      = $item.ModelName
        TamanoGB    = $item.SizeGB
        Volumenes   = $item.VolumeDetails
        TipoSnipe   = $snipeType
        Accion      = $action
        SnipeId     = $snipeId
        Fecha       = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        Equipo      = $env:COMPUTERNAME
    }
    $found = $false
    for ($i = 0; $i -lt $history.Count; $i++) {
        if ($history[$i].Fingerprint -eq $entry.Fingerprint) {
            $history[$i] = $entry
            $found = $true
            break
        }
    }
    if (-not $found) { $history += $entry }
    Save-UsbHistory $path $history
}

# ------------------- MAIN -------------------
$scriptDir = Get-ScriptDir
$historyPath = Join-Path $scriptDir 'reportes_inventario\usb_historial.json'
$hostName = $env:COMPUTERNAME
$userName = $env:USERNAME

Write-Title "DETECTAR USB NUEVO Y SUBIR A SNIPE-IT"
Write-Host ("  Equipo : {0}" -f $hostName) -ForegroundColor Gray
Write-Host ("  Usuario: {0}" -f $userName) -ForegroundColor Gray
Write-Host ("  Fecha  : {0}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')) -ForegroundColor Gray
Write-Info "Este script detecta unidades USB, marca las nuevas y pregunta antes de subir nada."

Write-Section "USB CONECTADOS"
$disks = @(Get-UsbDisks)
if ($disks.Count -eq 0) {
    Write-Alert "No se detectaron unidades USB de almacenamiento conectadas."
    Write-Info "Conecte el pendrive/disco USB y vuelva a ejecutar el script."
    exit 0
}

$history = @(Read-UsbHistory $historyPath)
foreach ($d in $disks) {
    $seen = $null
    foreach ($h in $history) {
        if ($h.Fingerprint -and $h.Fingerprint -eq $d.Fingerprint) { $seen = $h; break }
    }
    $d.Visto = $seen
    $d.Nuevo = ($null -eq $seen)
}

$newDisks = @($disks | Where-Object { $_.Nuevo })
$idx = 0
foreach ($d in $disks) {
    $idx++
    $estado = 'YA VISTO'
    $color = 'DarkGray'
    if ($d.Nuevo) { $estado = 'NUEVO'; $color = 'Green' }
    Write-Host ("  [{0}] {1}" -f $idx, $estado) -ForegroundColor $color
    Write-Host ("       Nombre  : {0}" -f $d.Name)
    Write-Host ("       Modelo  : {0}" -f $d.ModelName)
    Write-Host ("       Serial  : {0}" -f $(if ($d.Serial) { $d.Serial } else { '(sin serial)' }))
    Write-Host ("       Tamano  : {0:N2} GB" -f $d.SizeGB)
    Write-Host ("       Volumen : {0}" -f $(if ($d.VolumeDetails) { $d.VolumeDetails } else { '(sin volumen/letra)' }))
    Write-Host ("       Bus     : {0}   Estado: {1}" -f $d.Bus, $d.Status)
    if ($d.Visto) {
        Write-Host ("       Registrado antes: {0} {1} id={2} el {3}" -f $d.Visto.TipoSnipe, $d.Visto.Accion, $d.Visto.SnipeId, $d.Visto.Fecha) -ForegroundColor DarkGray
    }
}

if ($newDisks.Count -eq 0) {
    Write-Section "RESULTADO"
    Write-Alert "No se detectaron USB nuevos. Todas las unidades conectadas ya estan en el historial local."
    Write-Info ("Historial: {0}" -f $historyPath)
    exit 0
}

Write-Section "SELECCION PARA SNIPE-IT"
Write-Info ("Se detectaron {0} USB nuevo(s)." -f $newDisks.Count)
Write-Info "Si el dispositivo es personal, responda N para no registrarlo."

$selected = @()
$idx = 0
foreach ($d in $newDisks) {
    $idx++
    Write-Host ''
    Write-Host ('-' * 78) -ForegroundColor DarkGray
    Write-Host ("  [{0}/{1}] USB NUEVO" -f $idx, $newDisks.Count) -ForegroundColor Green
    Write-Host ("       Nombre  : {0}" -f $d.Name)
    Write-Host ("       Modelo  : {0}" -f $d.ModelName)
    Write-Host ("       Serial  : {0}" -f $(if ($d.Serial) { $d.Serial } else { '(sin serial)' }))
    Write-Host ("       Tamano  : {0:N2} GB" -f $d.SizeGB)
    Write-Host ("       Volumen : {0}" -f $(if ($d.VolumeDetails) { $d.VolumeDetails } else { '(sin volumen/letra)' }))
    if ($d.Serial) {
        Write-Host "       Recomendacion: ACTIVO (tiene serial; se puede rastrear y evitar duplicados)." -ForegroundColor Green
    } else {
        Write-Host "       Recomendacion: ACCESORIO (sin serial puede duplicarse como activo)." -ForegroundColor Yellow
    }

    $upload = Read-Host "  Desea subir este USB a Snipe-IT? [S/N] (default: N)"
    if ($upload -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')) {
        Write-Info "Omitido. No se subira a Snipe-IT."
        continue
    }

    $defaultMode = 'A'
    if (-not $d.Serial) { $defaultMode = 'X' }
    $mode = Read-Host ("  Subir como [A]ctivo / [X]Accesorio (default: {0})" -f $defaultMode)
    if (-not $mode -or -not $mode.Trim()) { $mode = $defaultMode }
    $mode = $mode.Trim().ToUpperInvariant()
    if ($mode -notin @('A','X')) {
        Write-Warn "Opcion no reconocida. Se omite este USB."
        continue
    }
    $targetType = 'Activo'
    if ($mode -eq 'X') { $targetType = 'Accesorio' }

    $uploadName = $d.Name
    $newName = Read-Host ("  Nombre en Snipe-IT (Enter = '{0}')" -f $d.Name)
    if ($newName -and $newName.Trim()) { $uploadName = $newName.Trim() }

    $uploadSerial = $d.Serial
    if ($targetType -eq 'Activo') {
        $newSerial = Read-Host ("  Serial (Enter = '{0}')" -f $(if ($d.Serial) { $d.Serial } else { 'vacio' }))
        if ($newSerial -and $newSerial.Trim()) { $uploadSerial = $newSerial.Trim() }
        if (-not $uploadSerial) { Write-Warn "Sin serial: como Activo puede duplicarse en proximas ejecuciones." }
    }

    $selected += [PSCustomObject]@{
        Item   = $d
        Nombre = $uploadName
        Serial = $uploadSerial
        Tipo   = $targetType
    }
}

if ($selected.Count -eq 0) {
    Write-Section "RESULTADO"
    Write-Info "No se selecciono ningun USB para subir. No se modifico Snipe-IT."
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

$assetStatusId = $null
$hasAssets = @($selected | Where-Object { $_.Tipo -eq 'Activo' }).Count
if ($hasAssets -gt 0) {
    try {
        $assetStatusId = Get-DefaultStatusId $baseUrl $headers
        if (-not $assetStatusId) { throw "No se encontro Status Label desplegable." }
        Write-Ok ("Estado por defecto para activos: id={0}" -f $assetStatusId)
    } catch {
        Write-Err ("No se pudo obtener el estado por defecto: {0}" -f $_.Exception.Message)
        exit 1
    }
}

Write-Section "SUBIENDO A SNIPE-IT"
$results = @()
$okCount = 0
$errCount = 0
foreach ($s in $selected) {
    $d = $s.Item
    $serialTxt = if ($s.Serial) { $s.Serial } else { '(sin serial)' }
    $volTxt = if ($d.VolumeDetails) { $d.VolumeDetails } else { '(sin volumen)' }
    $notes = ("Detectado como USB nuevo en {0} el {1}. Modelo: {2}. Serial: {3}. Tamano: {4:N2} GB. Volumenes: {5}. Bus: USB. Disco: {6}. PNP: {7}. Registrado como {8} por detectaNuevoUsb.bat." -f $hostName, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $d.ModelName, $serialTxt, $d.SizeGB, $volTxt, $d.DiskNumber, $d.PnpId, $s.Tipo)
    $item = [PSCustomObject]@{
        Name         = $s.Nombre
        Manufacturer = Get-UsbManufacturer $d.ModelName
        ModelName    = $d.ModelName
        ModelNumber  = ''
        Serial       = $s.Serial
        CategoryName = 'Almacenamiento externo'
        TagPrefix    = 'USB'
        Notes        = $notes
        StatusId     = $assetStatusId
        AssetTag     = $null
    }

    try {
        $r = $null
        if ($s.Tipo -eq 'Activo') {
            $r = Upsert-Asset -baseUrl $baseUrl -headers $headers -item $item
            $idTxt = if ($r.id) { $r.id } else { '(sin id devuelto)' }
            Write-Ok ("Activo {0} en Snipe-IT (ID: {1})" -f $r.action, $idTxt)
        } else {
            $r = Upsert-Accessory -baseUrl $baseUrl -headers $headers -item $item
            $idTxt = if ($r.id) { $r.id } else { '(sin id devuelto)' }
            Write-Ok ("Accesorio {0} en Snipe-IT (ID: {1})" -f $r.action, $idTxt)
        }
        if (-not $r.id) { Write-Warn "La API no devolvio ID; verifique en Snipe-IT si se creo el registro." }
        try {
            Add-UsbHistoryEntry $historyPath $d $s.Tipo $r.action $r.id
        } catch {
            Write-Warn ("Se subio a Snipe-IT, pero no se pudo actualizar el historial local: {0}" -f $_.Exception.Message)
        }
        $results += [PSCustomObject]@{ Nombre = $s.Nombre; Tipo = $s.Tipo; Accion = $r.action; SnipeId = $r.id; Serial = $serialTxt }
        $okCount++
    } catch {
        $msg = $_.Exception.Message
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $msg = $msg + " | " + $_.ErrorDetails.Message }
        Write-Err ("Fallo al subir: {0}" -f $msg)
        $results += [PSCustomObject]@{ Nombre = $s.Nombre; Tipo = $s.Tipo; Accion = 'error'; SnipeId = ''; Serial = $serialTxt }
        $errCount++
    }
}

Write-Section "RESUMEN"
if ($results.Count -gt 0) {
    $results | Select-Object Nombre, Tipo, Accion, SnipeId, Serial | Format-Table -AutoSize -Wrap
}
Write-Host ("  Subidos/actualizados: {0}" -f $okCount) -ForegroundColor Green
Write-Host ("  Errores             : {0}" -f $errCount) -ForegroundColor Red
Write-Info ("Historial local: {0}" -f $historyPath)
Write-Info "Solo se subieron los USB que usted confirmo. No se borro ningun dato."

if ($errCount -gt 0) { exit 1 } else { exit 0 }

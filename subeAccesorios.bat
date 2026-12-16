@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title subeAccesorios - Subir dispositivos detectados a Snipe-IT
echo.
echo  Detectando dispositivos y consultando subida a Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:SUBEACCESORIOS_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# subeAccesorios.bat (bloque PowerShell embebido)
# Detecta dispositivos conectados, consulta por cada uno si se
# sube a Snipe-IT y lo crea/actualiza con formato adecuado.
# No sube nada sin confirmacion por item.
# ============================================================

$ErrorActionPreference = 'Stop'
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
function Write-Section($text) { Write-Host ''; Write-Host ("--- {0} ---" -f $text) -ForegroundColor Yellow }
function Write-Ok($text) { Write-Host ("  [OK] {0}" -f $text) -ForegroundColor Green }
function Write-Warn($text) { Write-Host ("  [AVISO] {0}" -f $text) -ForegroundColor Red -BackgroundColor White }
function Write-Err($text) { Write-Host ("  [ERROR] {0}" -f $text) -ForegroundColor Red -BackgroundColor White }
function Write-Info($text) { Write-Host ("  {0}" -f $text) -ForegroundColor Gray }

function Get-RecommendationText($item) {
    switch ($item.DetectedType) {
        'DiscoUSB' {
            if ($item.Serial) {
                return "Recomendado: ACTIVO. Tiene serial; se puede identificar y evitar duplicados. Omita si es personal."
            }
            return "Recomendado: ACTIVO solo si es corporativo y desea rastrearlo. No tiene serial: puede duplicarse. Omita si es personal."
        }
        'Celular/Portatil' {
            return "Recomendado: ACTIVO solo si es celular corporativo. OMITIR si es personal. El serial/ID puede no ser IMEI real; verifique antes de subir."
        }
        'Impresora' {
            return "Recomendado: ACTIVO (impresora inventariable). Revise nombre/puerto; si falta serial, complete luego en Snipe-IT."
        }
        'Mouse' {
            return "Recomendado: ACCESORIO para control por stock, u OMITIR. No conviene como Activo individual porque casi nunca trae serial."
        }
        'Teclado' {
            return "Recomendado: ACCESORIO para control por stock, u OMITIR. No conviene como Activo individual porque casi nunca trae serial."
        }
        default {
            return "Recomendado: OMITIR y revisar manualmente (tipo no clasificado)."
        }
    }
}

function Read-TextFile($path) {
    if (-not $path) { return $null }
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    $v = (Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction SilentlyContinue)
    if ($null -eq $v) { return $null }
    return $v.Trim()
}

function Get-ScriptDir {
    if ($global:SUBEACCESORIOS_BAT) { return (Split-Path -Parent $global:SUBEACCESORIOS_BAT) }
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
    param(
        [string]$Method,
        [string]$Uri,
        [hashtable]$Headers,
        $Body = $null
    )
    $params = @{
        Method      = $Method
        Uri         = $Uri
        Headers     = $Headers
        ContentType = 'application/json; charset=utf-8'
        UseBasicParsing = $true
    }
    if ($null -ne $Body) {
        $params.Body = ($Body | ConvertTo-Json -Depth 8 -Compress)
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
        'consumable' { return 'consumable' }
        'consumible' { return 'consumable' }
        'consumibles' { return 'consumable' }
        'component' { return 'component' }
        'componente' { return 'component' }
        'componentes' { return 'component' }
        'license' { return 'license' }
        'licencia' { return 'license' }
        'licencias' { return 'license' }
        default { return $v }
    }
}

function Ensure-Category($baseUrl, $headers, $name, $categoryType) {
    $wantedType = Normalize-CategoryType $categoryType
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/categories' $name
    $found = $null
    $n = $name.Trim().ToLowerInvariant()
    foreach ($it in @($all)) {
        $sameName = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n)
        $itType = Normalize-CategoryType $it.category_type
        $sameType = (-not $itType) -or ($itType -eq $wantedType)
        if ($sameName -and $sameType) { $found = $it; break }
    }
    if ($found) { return $found }

    # Si existe con mismo nombre pero otro tipo, no reutilizarla: crear una especifica por tipo
    $altName = $name
    $conflict = $null
    foreach ($it in @($all)) {
        if ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n) { $conflict = $it; break }
    }
    if ($conflict) {
        $suffix = if ($wantedType -eq 'asset') { 'Activos' } elseif ($wantedType -eq 'accessory') { 'Accesorios' } else { $wantedType }
        $altName = "$name ($suffix)"
        $all2 = Get-SnipeAll $baseUrl $headers '/api/v1/categories' $altName
        foreach ($it in @($all2)) {
            $sameName2 = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $altName.ToLowerInvariant())
            $itType2 = Normalize-CategoryType $it.category_type
            $sameType2 = (-not $itType2) -or ($itType2 -eq $wantedType)
            if ($sameName2 -and $sameType2) { return $it }
        }
    }

    $body = @{ name = $altName; category_type = $wantedType }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/categories" -Headers $headers -Body $body
    if ($res -and $res.status -eq 'error') { throw ("Categoria '$altName': " + (Get-SnipeErrorMessage $res)) }
    if ($res -and $res.payload -and $res.payload.id) { return $res.payload }
    if ($res -and $res.id) { return $res }
    # reintentar buscar
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/categories' $altName
    foreach ($it in @($all)) {
        if ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $altName.ToLowerInvariant()) { return $it }
    }
    throw "No se pudo crear/obtener categoria '$altName'."
}

function Ensure-Manufacturer($baseUrl, $headers, $name) {
    if (-not $name -or $name.Trim() -eq '') { $name = 'Generico' }
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/manufacturers' $name
    $found = Find-ByName $all $name
    if ($found) { return $found }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/manufacturers" -Headers $headers -Body @{ name = $name }
    if ($res -and $res.status -eq 'error') { throw ("Fabricante '$name': " + (Get-SnipeErrorMessage $res)) }
    if ($res -and $res.payload -and $res.payload.id) { return $res.payload }
    if ($res -and $res.id) { return $res }
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/manufacturers' $name
    $found = Find-ByName $all $name
    if ($found) { return $found }
    throw "No se pudo crear/obtener fabricante '$name'."
}

function Ensure-Model($baseUrl, $headers, $name, $categoryId, $manufacturerId, $modelNumber) {
    if (-not $name -or $name.Trim() -eq '') { $name = 'Modelo generico' }
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/models' $name
    $found = $null
    $n = $name.Trim().ToLowerInvariant()
    $mn = if ($modelNumber) { $modelNumber.Trim().ToLowerInvariant() } else { '' }

    # 1) Match exacto nombre + categoria + fabricante (+ model_number si se dio)
    foreach ($it in @($all)) {
        $sameName = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n)
        $sameCat = ($null -eq $categoryId -or $it.category_id -eq $categoryId -or ($it.category -and $it.category.id -eq $categoryId))
        $sameMfr = ($null -eq $manufacturerId -or $it.manufacturer_id -eq $manufacturerId -or ($it.manufacturer -and $it.manufacturer.id -eq $manufacturerId))
        $itMn = if ($it.model_number) { $it.model_number.ToString().Trim().ToLowerInvariant() } else { '' }
        $sameMn = (-not $mn) -or ($itMn -eq $mn)
        if ($sameName -and $sameCat -and $sameMfr -and $sameMn) { $found = $it; break }
    }
    # 2) Fallback: mismo nombre + model_number (Snipe-IT exige unicidad por nombre+model_number)
    if (-not $found) {
        foreach ($it in @($all)) {
            $sameName = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n)
            $itMn = if ($it.model_number) { $it.model_number.ToString().Trim().ToLowerInvariant() } else { '' }
            $sameMn = ($itMn -eq $mn)
            if ($sameName -and $sameMn) { $found = $it; break }
        }
    }
    if ($found) { return $found }

    $body = @{
        name            = $name
        category_id     = $categoryId
        manufacturer_id = $manufacturerId
    }
    if ($modelNumber) { $body.model_number = $modelNumber }
    $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/models" -Headers $headers -Body $body
    if ($res -and $res.status -eq 'error') { throw ("Modelo '$name': " + (Get-SnipeErrorMessage $res)) }
    if ($res -and $res.payload -and $res.payload.id) { return $res.payload }
    if ($res -and $res.id) { return $res }
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/models' $name
    foreach ($it in @($all)) {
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
    # Fallback search
    try {
        $all = Get-SnipeAll $baseUrl $headers '/api/v1/hardware' $serial
        foreach ($a in @($all)) {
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

function Get-SnipeErrorMessage($res) {
    if (-not $res) { return 'respuesta vacia' }
    if ($res.messages) {
        if ($res.messages -is [string]) { return $res.messages }
        try { return ($res.messages | ConvertTo-Json -Compress -Depth 4) } catch { return [string]$res.messages }
    }
    return 'error desconocido'
}

function Upsert-Asset($baseUrl, $headers, $item) {
    $category = Ensure-Category $baseUrl $headers $item.CategoryName 'asset'
    $mfr = Ensure-Manufacturer $baseUrl $headers $item.Manufacturer
    $model = Ensure-Model $baseUrl $headers $item.ModelName $category.id $mfr.id $item.ModelNumber

    $existing = $null
    if ($item.Serial) { $existing = Find-AssetBySerial $baseUrl $headers $item.Serial }
    if (-not $existing -and $item.AssetTag) { $existing = Find-AssetByAssetTag $baseUrl $headers $item.AssetTag }

    $statusId = $item.StatusId
    if (-not $statusId) { $statusId = 2 } # default: Ready to Deploy
    $body = @{
        name        = $item.Name
        model_id    = $model.id
        status_id   = [int]$statusId
    }
    if ($item.Serial) { $body.serial = $item.Serial }
    if ($item.AssetTag) { $body.asset_tag = $item.AssetTag }
    if ($item.Notes) { $body.notes = $item.Notes }

    if ($existing -and $existing.id) {
        $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/hardware/{0}" -f $existing.id) -Headers $headers -Body $body
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        return @{ action = 'actualizado'; id = $existing.id; result = $res }
    } else {
        if (-not $body.asset_tag) { $body.asset_tag = New-AssetTag $item.TagPrefix $item.Serial }
        $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/hardware" -Headers $headers -Body $body
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        $id = $null
        if ($res -and $res.payload -and $res.payload.id) { $id = $res.payload.id }
        elseif ($res -and $res.id) { $id = $res.id }
        return @{ action = 'creado'; id = $id; result = $res }
    }
}

function Upsert-Accessory($baseUrl, $headers, $item) {
    $category = Ensure-Category $baseUrl $headers $item.CategoryName 'accessory'
    $mfr = Ensure-Manufacturer $baseUrl $headers $item.Manufacturer
    # Modelo para accesorios: Snipe maneja accesorios sin model_id obligatorio; usamos campos directos
    $existing = $null
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/accessories' $item.Name
    $existing = Find-ByName $all $item.Name
    $body = @{
        name            = $item.Name
        category_id     = $category.id
        qty             = 1
        manufacturer_id = $mfr.id
    }
    if ($item.ModelNumber) { $body.model_number = $item.ModelNumber }
    if ($item.Notes) { $body.notes = $item.Notes }

    if ($existing -and $existing.id) {
        # No forzamos cambio de qty para no pisar stock real; solo actualizamos datos
        $body.Remove('qty') | Out-Null
        $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/accessories/{0}" -f $existing.id) -Headers $headers -Body $body
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        return @{ action = 'actualizado'; id = $existing.id; result = $res }
    } else {
        $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/accessories" -Headers $headers -Body $body
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        $id = $null
        if ($res -and $res.payload -and $res.payload.id) { $id = $res.payload.id }
        elseif ($res -and $res.id) { $id = $res.id }
        return @{ action = 'creado'; id = $id; result = $res }
    }
}

function Get-DetectedItems {
    $items = @()
    $hostName = $env:COMPUTERNAME

    # Discos USB
    try {
        $disks = Get-Disk | Where-Object { $_.BusType -eq 'USB' }
        foreach ($d in $disks) {
            $parts = Get-Partition -DiskNumber $d.Number -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter } | Select-Object -ExpandProperty DriveLetter -Unique
            $vols = @()
            foreach ($dl in $parts) {
                $v = Get-Volume -DriveLetter $dl -ErrorAction SilentlyContinue
                if ($v) { $vols += ("{0}: {1} {2:N1}GB" -f $dl, $v.FileSystemLabel, ($v.Size/1GB)) } else { $vols += ("{0}:" -f $dl) }
            }
            $serial = ($d.SerialNumber -replace '\s+', ' ').Trim()
            $name = ("USB {0} ({1})" -f $d.FriendlyName, $hostName)
            $items += [PSCustomObject]@{
                DetectedType   = 'DiscoUSB'
                SuggestedSnipe = 'Activo'
                Name           = $name
                Manufacturer   = 'Generico'
                ModelName      = $d.FriendlyName
                ModelNumber    = ''
                Serial         = $serial
                CategoryName   = 'Almacenamiento externo'
                TagPrefix      = 'USB'
                Notes          = ("Detectado en {0} el {1}. Volumenes: {2}. Tamano: {3:N2} GB. Bus: USB." -f $hostName, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), (($vols -join ', ')), ($d.Size/1GB))
                Extra          = ("Tamano={0:N2}GB; Volumenes={1}" -f ($d.Size/1GB), ($vols -join ', '))
            }
        }
    } catch {}

    # Celulares / portatiles
    try {
        $usbVolumeLabels = @()
        try {
            $usbDisksForFilter = Get-Disk | Where-Object { $_.BusType -eq 'USB' }
            foreach ($ud in $usbDisksForFilter) {
                $parts2 = Get-Partition -DiskNumber $ud.Number -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter } | Select-Object -ExpandProperty DriveLetter -Unique
                foreach ($dl2 in $parts2) {
                    $v2 = Get-Volume -DriveLetter $dl2 -ErrorAction SilentlyContinue
                    if ($v2 -and $v2.FileSystemLabel) { $usbVolumeLabels += $v2.FileSystemLabel.Trim().ToLowerInvariant() }
                }
            }
        } catch {}

        $wpdClasses = @('WPD', 'Image', 'AndroidUsbDeviceClass', 'PortableDevice')
        $wpd = Get-PnpDevice -PresentOnly -ErrorAction SilentlyContinue |
            Where-Object { $_.Class -in $wpdClasses -or $_.FriendlyName -match 'MTP|Portable|Phone|iPhone|Android|Galaxy|Pixel|Xiaomi|HUAWEI|Moto' } |
            Sort-Object InstanceId -Unique
        foreach ($p in $wpd) {
            $iid = [string]$p.InstanceId
            $fname = [string]$p.FriendlyName

            # Excluir falsos positivos comunes
            if ($iid -match '^ROOT\\RDPBUS') { continue }
            if ($iid -match '^ROOT\\IMAGE' -and $fname -match 'esc.ner|scanner') { continue }
            # Escaneres ESCL de impresoras (ya aparecen como impresora)
            if ($iid -match '^SWD\\ESCL\\') { continue }
            # Volumenes WPD de discos USB ya detectados
            if ($p.Class -eq 'WPD' -and $fname) {
                $fnLower = $fname.Trim().ToLowerInvariant()
                if ($usbVolumeLabels -contains $fnLower) { continue }
                if ($fname -match '^[A-Z]:\\?$') { continue } # letra de unidad expuesta como WPD
            }

            $serial = $null
            # A veces el InstanceId trae un serial-like al final (USB\VID_xxxx&PID_xxxx\SERIAL)
            $idParts = ($iid -split '\\')
            if ($idParts.Count -ge 3) {
                $candidate = $idParts[-1]
                if ($candidate -and $candidate -notmatch '&' -and $candidate.Length -ge 6 -and $iid -notmatch '^ROOT\\') { $serial = $candidate }
            }
            $name = ("{0} ({1})" -f $fname, $hostName)
            $items += [PSCustomObject]@{
                DetectedType   = 'Celular/Portatil'
                SuggestedSnipe = 'Activo'
                Name           = $name
                Manufacturer   = if ($p.Manufacturer -and $p.Manufacturer -ne '(Standard MTP Device)' -and $p.Manufacturer -ne 'Microsoft') { $p.Manufacturer } else { 'Generico' }
                ModelName      = $fname
                ModelNumber    = ''
                Serial         = $serial
                CategoryName   = 'Celulares/Portatiles'
                TagPrefix      = 'MOV'
                Notes          = ("Detectado en {0} el {1}. Clase: {2}. InstanceId: {3}" -f $hostName, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $p.Class, $iid)
                Extra          = ("Clase={0}; InstanceId={1}" -f $p.Class, $iid)
            }
        }
    } catch {}

    # Impresoras
    try {
        $prs = Get-CimInstance Win32_Printer -ErrorAction SilentlyContinue
        foreach ($p in $prs) {
            $serial = $null
            $name = ("{0} ({1})" -f $p.Name, $hostName)
            $mfr = 'Generico'
            if ($p.DriverName -match 'HP|Hewlett') { $mfr = 'HP' }
            elseif ($p.DriverName -match 'Epson') { $mfr = 'Epson' }
            elseif ($p.DriverName -match 'Canon') { $mfr = 'Canon' }
            elseif ($p.DriverName -match 'Brother') { $mfr = 'Brother' }
            elseif ($p.DriverName -match 'Samsung') { $mfr = 'Samsung' }
            elseif ($p.DriverName -match 'Xerox') { $mfr = 'Xerox' }
            elseif ($p.DriverName -match 'Ricoh') { $mfr = 'Ricoh' }
            elseif ($p.DriverName -match 'Kyocera') { $mfr = 'Kyocera' }
            $items += [PSCustomObject]@{
                DetectedType   = 'Impresora'
                SuggestedSnipe = 'Activo'
                Name           = $name
                Manufacturer   = $mfr
                ModelName      = if ($p.DriverName) { $p.DriverName } else { $p.Name }
                ModelNumber    = ''
                Serial         = $serial
                CategoryName   = 'Impresoras'
                TagPrefix      = 'PRN'
                Notes          = ("Detectado en {0} el {1}. Puerto: {2}. Driver: {3}. Local: {4}. Red: {5}." -f $hostName, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $p.PortName, $p.DriverName, $p.Local, $p.Network)
                Extra          = ("Puerto={0}; Driver={1}; Default={2}" -f $p.PortName, $p.DriverName, $p.Default)
            }
        }
    } catch {}

    # Mouse
    try {
        $mice = Get-PnpDevice -Class Mouse -PresentOnly -ErrorAction SilentlyContinue
        foreach ($d in $mice) {
            $items += [PSCustomObject]@{
                DetectedType   = 'Mouse'
                SuggestedSnipe = 'Accesorio'
                Name           = $d.FriendlyName
                Manufacturer   = if ($d.Manufacturer -and $d.Manufacturer -ne '(Standard system devices)') { $d.Manufacturer } else { 'Generico' }
                ModelName      = $d.FriendlyName
                ModelNumber    = ''
                Serial         = $null
                CategoryName   = 'Mouse'
                TagPrefix      = 'MOU'
                Notes          = ("Detectado en {0} el {1}. InstanceId: {2}" -f $hostName, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $d.InstanceId)
                Extra          = ("InstanceId={0}" -f $d.InstanceId)
            }
        }
    } catch {}

    # Teclados
    try {
        $kbds = Get-PnpDevice -Class Keyboard -PresentOnly -ErrorAction SilentlyContinue
        foreach ($d in $kbds) {
            $items += [PSCustomObject]@{
                DetectedType   = 'Teclado'
                SuggestedSnipe = 'Accesorio'
                Name           = $d.FriendlyName
                Manufacturer   = if ($d.Manufacturer -and $d.Manufacturer -ne '(Standard keyboards)') { $d.Manufacturer } else { 'Generico' }
                ModelName      = $d.FriendlyName
                ModelNumber    = ''
                Serial         = $null
                CategoryName   = 'Teclados'
                TagPrefix      = 'KBD'
                Notes          = ("Detectado en {0} el {1}. InstanceId: {2}" -f $hostName, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $d.InstanceId)
                Extra          = ("InstanceId={0}" -f $d.InstanceId)
            }
        }
    } catch {}

    return $items
}

# ------------------- MAIN -------------------
$ErrorActionPreference = 'SilentlyContinue'
Write-Title "SUBIR DISPOSITIVOS DETECTADOS A SNIPE-IT"
$scriptDir = Get-ScriptDir
$hostName = $env:COMPUTERNAME
$userName = $env:USERNAME
Write-Host ("  Equipo : {0}" -f $hostName)
Write-Host ("  Usuario: {0}" -f $userName)
Write-Host ("  Fecha  : {0}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
Write-Host ("  Script : {0}" -f $scriptDir)

# Cargar config
$cfgUrl = Normalize-Url $env:SNIPEIT_URL
$cfgToken = $env:SNIPEIT_TOKEN
if (-not $cfgUrl)  { $cfgUrl = Normalize-Url (Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_url.txt')) }
if (-not $cfgToken) { $cfgToken = Read-TextFile (Join-Path $scriptDir 'credenciales\snipe_token.txt') }
# Compatibilidad con config local usada por inventario
if (-not $cfgUrl)  { $cfgUrl = Normalize-Url (Read-TextFile (Join-Path $scriptDir 'config\snipe_url.txt')) }
if (-not $cfgToken) { $cfgToken = Read-TextFile (Join-Path $scriptDir 'config\snipe_token.txt') }

Write-Section "CONFIGURACION SNIPE-IT"
if ($cfgUrl) { Write-Info "URL configurada: $cfgUrl" } else { Write-Warn "No hay URL configurada." }
if ($cfgToken) { Write-Info "Token: configurado (oculto)" } else { Write-Warn "No hay token configurado." }

if (-not $cfgUrl) {
    $inputUrl = Read-Host "  Ingrese URL de Snipe-IT [Enter = http://192.168.0.10]"
    if (-not $inputUrl -or -not $inputUrl.Trim()) { $inputUrl = 'http://192.168.0.10' }
    $cfgUrl = Normalize-Url $inputUrl
}
if (-not $cfgToken) {
    $sec = Read-Host "  Ingrese token API de Snipe-IT (se mostrara en pantalla)" 
    $cfgToken = if ($sec) { $sec.Trim() } else { $null }
}
if (-not $cfgUrl -or -not $cfgToken) {
    Write-Err "Falta URL o token. No se puede continuar."
    exit 1
}

$baseUrl = $cfgUrl.TrimEnd('/')
$headers = @{
    'Authorization' = "Bearer $cfgToken"
    'Accept'        = 'application/json'
    'Content-Type'  = 'application/json'
}

# Probar conexion
Write-Section "PRUEBA DE CONEXION"
try {
    $me = Invoke-Snipe -Method 'GET' -Uri "$baseUrl/api/v1/users/me" -Headers $headers
    $meName = $null
    if ($me) { $meName = $me.username; if (-not $meName) { $meName = $me.name } }
    if ($meName) { Write-Ok "Conectado a Snipe-IT como: $meName" } else { Write-Ok "Conexion API OK." }
} catch {
    Write-Err ("No se pudo conectar a Snipe-IT: {0}" -f $_.Exception.Message)
    Write-Info "Verifique URL, token, red y que Snipe-IT este activo."
    exit 1
}

# Detectar
Write-Section "DETECCION"
$items = @(Get-DetectedItems)
if ($items.Count -eq 0) {
    Write-Warn "No se detectaron dispositivos."
    exit 0
}
Write-Ok ("Se detectaron {0} dispositivo(s)." -f $items.Count)
Write-Info "Por cada uno se le preguntara si desea subirlo."
Write-Info "Opciones: A=Subir como ACTIVO, X=Subir como ACCESORIO, O=Omitir, Q=Salir"
Write-Host ''

$results = @()
$idx = 0
foreach ($item in $items) {
    $idx++
    Write-Host ('-' * 78) -ForegroundColor DarkGray
    $rec = Get-RecommendationText $item
    Write-Host ("  [{0}/{1}] Detectado: {2}" -f $idx, $items.Count, $item.DetectedType) -ForegroundColor White
    Write-Host ("       Nombre      : {0}" -f $item.Name)
    Write-Host ("       Fabricante  : {0}" -f $item.Manufacturer)
    Write-Host ("       Modelo      : {0}" -f $item.ModelName)
    Write-Host ("       Serial      : {0}" -f $(if ($item.Serial) { $item.Serial } else { '(sin serial)' }))
    Write-Host ("       Categoria   : {0}" -f $item.CategoryName)
    Write-Host ("       Extra       : {0}" -f $item.Extra)
    Write-Host ("       Sugerencia  : {0}" -f $item.SuggestedSnipe) -ForegroundColor Cyan
    Write-Host ("       Recomendac. : {0}" -f $rec) -ForegroundColor Green

    $default = 'O'
    if ($item.SuggestedSnipe -eq 'Activo') { $default = 'A' }
    elseif ($item.SuggestedSnipe -eq 'Accesorio') { $default = 'X' }

    $choice = Read-Host ("       Subir? [A]ctivo / [X]Accesorio / [O]mitir / [Q]Salir (default: {0})" -f $default)
    if (-not $choice) { $choice = $default }
    $choice = $choice.Trim().ToUpperInvariant()

    if ($choice -eq 'Q') {
        Write-Warn "Salida solicitada por el usuario."
        break
    }
    if ($choice -eq 'O' -or $choice -eq 'N' -or $choice -eq 'NO') {
        Write-Info "Omitido."
        $results += [PSCustomObject]@{ Nombre=$item.Name; Tipo=$item.DetectedType; Accion='omitido'; SnipeId=''; Detalle='' }
        continue
    }

    $targetType = $null
    if ($choice -eq 'A' -or $choice -eq 'S' -or $choice -eq 'SI') { $targetType = 'Activo' }
    elseif ($choice -eq 'X') { $targetType = 'Accesorio' }
    else {
        Write-Warn "Opcion no reconocida, se omite."
        $results += [PSCustomObject]@{ Nombre=$item.Name; Tipo=$item.DetectedType; Accion='omitido'; SnipeId=''; Detalle='opcion no reconocida' }
        continue
    }

    # Confirmar nombre/serial rapido para activos
    $uploadItem = $item
    if ($targetType -eq 'Activo') {
        $newName = Read-Host ("       Nombre en Snipe-IT (Enter = '{0}')" -f $item.Name)
        if ($newName -and $newName.Trim()) { $uploadItem.Name = $newName.Trim() }
        $newSerial = Read-Host ("       Serial (Enter = '{0}')" -f $(if ($item.Serial) { $item.Serial } else { 'vacio' }))
        if ($newSerial -and $newSerial.Trim()) { $uploadItem.Serial = $newSerial.Trim() }
        if ($uploadItem.PSObject.Properties['StatusId']) { $uploadItem.StatusId = 1 } else { $uploadItem | Add-Member -NotePropertyName StatusId -NotePropertyValue 1 -Force }
        if (-not $uploadItem.PSObject.Properties['AssetTag']) { $uploadItem | Add-Member -NotePropertyName AssetTag -NotePropertyValue $null -Force }
    }

    try {
        if ($targetType -eq 'Activo') {
            $r = Upsert-Asset -baseUrl $baseUrl -headers $headers -item $uploadItem
            $idTxt = if ($r.id) { $r.id } else { '(sin id devuelto)' }
            Write-Ok ("Activo {0} en Snipe-IT (ID: {1})" -f $r.action, $idTxt)
            if (-not $r.id) { Write-Warn "La API no devolvio ID; verifique en Snipe-IT si se creo el registro." }
            $results += [PSCustomObject]@{ Nombre=$uploadItem.Name; Tipo=$uploadItem.DetectedType; Accion=("activo " + $r.action); SnipeId=$r.id; Detalle='' }
        } elseif ($targetType -eq 'Accesorio') {
            $r = Upsert-Accessory -baseUrl $baseUrl -headers $headers -item $uploadItem
            $idTxt = if ($r.id) { $r.id } else { '(sin id devuelto)' }
            Write-Ok ("Accesorio {0} en Snipe-IT (ID: {1})" -f $r.action, $idTxt)
            if (-not $r.id) { Write-Warn "La API no devolvio ID; verifique en Snipe-IT si se creo el registro." }
            $results += [PSCustomObject]@{ Nombre=$uploadItem.Name; Tipo=$uploadItem.DetectedType; Accion=("accesorio " + $r.action); SnipeId=$r.id; Detalle='' }
        }
    } catch {
        $msg = $_.Exception.Message
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $msg = $msg + " | " + $_.ErrorDetails.Message }
        Write-Err ("Fallo al subir: {0}" -f $msg)
        $results += [PSCustomObject]@{ Nombre=$uploadItem.Name; Tipo=$uploadItem.DetectedType; Accion='error'; SnipeId=''; Detalle=$msg }
    }
}

Write-Section "RESUMEN"
if ($results.Count -eq 0) {
    Write-Info "No se realizaron acciones."
} else {
    $results | Select-Object Nombre, Accion, SnipeId, Tipo | Format-Table -AutoSize -Wrap
    $okCount = @($results | Where-Object { $_.Accion -match 'creado|actualizado' }).Count
    $omitCount = @($results | Where-Object { $_.Accion -eq 'omitido' }).Count
    $errCount = @($results | Where-Object { $_.Accion -eq 'error' }).Count
    Write-Host ("  Subidos/actualizados: {0}" -f $okCount) -ForegroundColor Green
    Write-Host ("  Omitidos            : {0}" -f $omitCount) -ForegroundColor DarkYellow
    Write-Host ("  Errores             : {0}" -f $errCount) -ForegroundColor Red
}

Write-Host ''
Write-Info "Nota: solo se suben los items que usted confirma."
Write-Info "Los items sin serial pueden duplicarse si se suben varias veces como Activo."
Write-Info "Mouse/teclado suelen no tener serial: conviene subirlos como Accesorio solo si desea control por stock."
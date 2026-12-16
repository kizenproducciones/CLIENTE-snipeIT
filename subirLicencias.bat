@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title subirLicencias - Subir licencias detectadas a Snipe-IT
echo.
echo  Detectando licencias y consultando subida a Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:SUBIRLICENCIAS_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# subirLicencias.bat (bloque PowerShell embebido)
# Detecta licencias (Windows/Office) y consulta por cada una
# si se sube a Snipe-IT. No sube nada sin confirmacion.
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

function Read-TextFile($path) {
    if (-not $path) { return $null }
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    $v = (Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction SilentlyContinue)
    if ($null -eq $v) { return $null }
    return $v.Trim()
}
function Get-ScriptDir {
    if ($global:SUBIRLICENCIAS_BAT) { return (Split-Path -Parent $global:SUBIRLICENCIAS_BAT) }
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
    param([string]$Method,[string]$Uri,[hashtable]$Headers,$Body = $null)
    $params = @{ Method=$Method; Uri=$Uri; Headers=$Headers; ContentType='application/json; charset=utf-8'; UseBasicParsing=$true }
    if ($null -ne $Body) { $params.Body = ($Body | ConvertTo-Json -Depth 8 -Compress) }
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
        'asset' { 'asset' }; 'activo' { 'asset' }; 'activos' { 'asset' }
        'accessory' { 'accessory' }; 'accesorio' { 'accessory' }; 'accesorios' { 'accessory' }
        'consumable' { 'consumable' }; 'consumible' { 'consumable' }; 'consumibles' { 'consumable' }
        'component' { 'component' }; 'componente' { 'component' }; 'componentes' { 'component' }
        'license' { 'license' }; 'licencia' { 'license' }; 'licencias' { 'license' }
        default { $v }
    }
}
function Get-SnipeErrorMessage($res) {
    if (-not $res) { return 'respuesta vacia' }
    if ($res.messages) {
        if ($res.messages -is [string]) { return $res.messages }
        try { return ($res.messages | ConvertTo-Json -Compress -Depth 4) } catch { return [string]$res.messages }
    }
    return 'error desconocido'
}
function Ensure-Category($baseUrl, $headers, $name, $categoryType) {
    $wantedType = Normalize-CategoryType $categoryType
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/categories' $name
    $n = $name.Trim().ToLowerInvariant()
    foreach ($it in @($all)) {
        $sameName = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n)
        $itType = Normalize-CategoryType $it.category_type
        $sameType = (-not $itType) -or ($itType -eq $wantedType)
        if ($sameName -and $sameType) { return $it }
    }
    $altName = $name
    $conflict = $null
    foreach ($it in @($all)) {
        if ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n) { $conflict = $it; break }
    }
    if ($conflict) {
        $suffix = if ($wantedType -eq 'asset') { 'Activos' } elseif ($wantedType -eq 'accessory') { 'Accesorios' } elseif ($wantedType -eq 'license') { 'Licencias' } else { $wantedType }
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

function Get-WindowsLicense {
    $items = @()
    try {
        $sl = Get-CimInstance -ClassName SoftwareLicensingService -ErrorAction SilentlyContinue | Select-Object -First 1
        $win = Get-CimInstance -ClassName SoftwareLicensingProduct -ErrorAction SilentlyContinue |
            Where-Object { $_.PartialProductKey -and $_.Name -match 'Windows' -and $_.LicenseStatus -ne $null } |
            Sort-Object -Property LicenseStatus -Descending | Select-Object -First 1
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction SilentlyContinue | Select-Object -First 1

        $productName = $null
        if ($win -and $win.Name) { $productName = $win.Name.Trim() }
        elseif ($os -and $os.Caption) { $productName = $os.Caption.Trim() }
        else { $productName = 'Windows' }

        $key = $null
        if ($sl -and $sl.OA3xOriginalProductKey) { $key = $sl.OA3xOriginalProductKey.Trim() }

        $partial = $null
        if ($win -and $win.PartialProductKey) { $partial = $win.PartialProductKey.Trim() }

        $status = 'Desconocido'
        if ($win) {
            switch ([int]$win.LicenseStatus) {
                0 { $status = 'Sin licencia' }
                1 { $status = 'Licenciado/Activado' }
                2 { $status = 'OOBGrace' }
                3 { $status = 'OOTGrace' }
                4 { $status = 'NonGenuineGrace' }
                5 { $status = 'Notificacion' }
                6 { $status = 'Extendido' }
                default { $status = "Estado $($win.LicenseStatus)" }
            }
        }

        $channel = $null
        if ($win -and $win.ProductKeyChannel) { $channel = $win.ProductKeyChannel.Trim() }
        elseif ($win -and $win.Description) { $channel = $win.Description.Trim() }

        $notes = @()
        $notes += "Equipo: $env:COMPUTERNAME"
        $notes += "Usuario: $env:USERNAME"
        $notes += "Fecha deteccion: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
        $notes += "Producto: $productName"
        if ($channel) { $notes += "Canal: $channel" }
        $notes += "Estado: $status"
        if ($partial) { $notes += "Ultimos 5 caracteres: $partial" }
        if ($key) { $notes += "Clave: OEM BIOS (detectada)" } else { $notes += "Clave completa: no disponible (solo parcial/OEM no expuesta)" }
        if ($os -and $os.SerialNumber) { $notes += "Serial SO (sistema): $($os.SerialNumber)" }

        $items += [PSCustomObject]@{
            Tipo          = 'Windows'
            Nombre        = $productName
            Fabricante    = 'Microsoft'
            ProductKey    = $key
            PartialKey    = $partial
            Estado        = $status
            Canal         = $channel
            Categoria     = 'Licencias de Software'
            Seats         = 1
            Notes         = ($notes -join "`n")
        }
    } catch {}
    return $items
}

function Get-OfficeLicenses {
    $items = @()
    $candidates = @(
        "$env:ProgramFiles\Microsoft Office\Office16\OSPP.VBS",
        "${env:ProgramFiles(x86)}\Microsoft Office\Office16\OSPP.VBS",
        "$env:ProgramFiles\Microsoft Office\Office15\OSPP.VBS",
        "${env:ProgramFiles(x86)}\Microsoft Office\Office15\OSPP.VBS"
    ) | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique

    foreach ($ospp in $candidates) {
        try {
            $out = & cscript.exe //nologo $ospp /dstatus 2>$null
            if (-not $out) { continue }
            $text = ($out | Out-String)
            # Separar bloques por "PRODUCT ID" / "LICENSE NAME"
            $blocks = ($text -split "---------------------------------------") | Where-Object { $_ -match 'LICENSE NAME|Nombre de licencia' }
            foreach ($b in $blocks) {
                $name = $null
                $partial = $null
                $status = $null
                $keyType = $null
                foreach ($line in ($b -split "`r?`n")) {
                    if ($line -match 'LICENSE NAME\s*:\s*(.+)$' -or $line -match 'Nombre de licencia\s*:\s*(.+)$') { $name = $Matches[1].Trim() }
                    if ($line -match 'Last 5 characters of installed product key\s*:\s*(.+)$' -or $line -match 'Últimos 5 caracteres.*:\s*(.+)$' -or $line -match 'ultimos 5 caracteres.*:\s*(.+)$') { $partial = $Matches[1].Trim() }
                    if ($line -match 'LICENSE STATUS\s*:\s*(.+)$' -or $line -match 'Estado de la licencia\s*:\s*(.+)$') { $status = $Matches[1].Trim() }
                    if ($line -match 'LICENSE DESCRIPTION\s*:\s*(.+)$' -or $line -match 'Descripci.n de la licencia\s*:\s*(.+)$') { $keyType = $Matches[1].Trim() }
                }
                if (-not $name) { continue }
                $notes = @()
                $notes += "Equipo: $env:COMPUTERNAME"
                $notes += "Usuario: $env:USERNAME"
                $notes += "Fecha deteccion: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
                $notes += "Producto: $name"
                if ($status) { $notes += "Estado: $status" }
                if ($keyType) { $notes += "Tipo/canal: $keyType" }
                if ($partial) { $notes += "Ultimos 5 caracteres: $partial" }
                $notes += "Clave completa: no disponible (Office solo expone ultimos 5 caracteres)"

                $items += [PSCustomObject]@{
                    Tipo       = 'Office'
                    Nombre     = $name
                    Fabricante = 'Microsoft'
                    ProductKey = $null
                    PartialKey = $partial
                    Estado     = $status
                    Canal      = $keyType
                    Categoria  = 'Licencias de Software'
                    Seats      = 1
                    Notes      = ($notes -join "`n")
                }
            }
        } catch {}
    }
    return $items
}

function Find-LicenseByNameAndProductKey($baseUrl, $headers, $name, $productKey) {
    $all = Get-SnipeAll $baseUrl $headers '/api/v1/licenses' $name
    $n = $name.Trim().ToLowerInvariant()
    foreach ($it in @($all)) {
        $sameName = ($null -ne $it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n)
        if (-not $sameName) { continue }
        if ($productKey) {
            $pk = if ($it.product_key) { $it.product_key.ToString().Trim().ToLowerInvariant() } else { '' }
            if ($pk -eq $productKey.Trim().ToLowerInvariant()) { return $it }
        } else {
            return $it
        }
    }
    return $null
}

function Upsert-License($baseUrl, $headers, $item) {
    $category = Ensure-Category $baseUrl $headers $item.Categoria 'license'
    $mfr = Ensure-Manufacturer $baseUrl $headers $item.Fabricante

    $existing = Find-LicenseByNameAndProductKey $baseUrl $headers $item.Nombre $item.ProductKey
    $body = @{
        name        = $item.Nombre
        seats       = [int]$item.Seats
        category_id = $category.id
    }
    if ($mfr -and $mfr.id) { $body.manufacturer_id = $mfr.id }
    if ($item.ProductKey) { $body.product_key = $item.ProductKey }
    if ($item.Notes) { $body.notes = $item.Notes }

    if ($existing -and $existing.id) {
        $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/licenses/{0}" -f $existing.id) -Headers $headers -Body $body
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        return @{ action='actualizada'; id=$existing.id; result=$res }
    } else {
        $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/licenses" -Headers $headers -Body $body
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        $id = $null
        if ($res -and $res.payload -and $res.payload.id) { $id = $res.payload.id }
        elseif ($res -and $res.id) { $id = $res.id }
        return @{ action='creada'; id=$id; result=$res }
    }
}

# ------------------- MAIN -------------------
$ErrorActionPreference = 'SilentlyContinue'
Write-Title "SUBIR LICENCIAS DETECTADAS A SNIPE-IT"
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
$headers = @{ 'Authorization' = "Bearer $cfgToken"; 'Accept' = 'application/json'; 'Content-Type' = 'application/json' }

Write-Section "PRUEBA DE CONEXION"
try {
    $me = Invoke-Snipe -Method 'GET' -Uri "$baseUrl/api/v1/users/me" -Headers $headers
    $meName = $null
    if ($me) { $meName = $me.username; if (-not $meName) { $meName = $me.name } }
    if ($meName) { Write-Ok "Conectado a Snipe-IT como: $meName" } else { Write-Ok "Conexion API OK." }
} catch {
    Write-Err ("No se pudo conectar a Snipe-IT: {0}" -f $_.Exception.Message)
    exit 1
}

Write-Section "DETECCION DE LICENCIAS"
$items = @()
$items += Get-WindowsLicense
$items += Get-OfficeLicenses
$items = @($items | Where-Object { $_ -ne $null })

if ($items.Count -eq 0) {
    Write-Warn "No se detectaron licencias (Windows/Office)."
    exit 0
}

Write-Ok ("Se detectaron {0} licencia(s)." -f $items.Count)
Write-Info "Por cada una se le preguntara si desea subirla a Snipe-IT."
Write-Info "Opciones: S=Subir / N=No subir / Q=Salir"
Write-Host ''

$results = @()
$idx = 0
foreach ($item in $items) {
    $idx++
    Write-Host ('-' * 78) -ForegroundColor DarkGray
    Write-Host ("  [{0}/{1}] Licencia detectada: {2}" -f $idx, $items.Count, $item.Tipo) -ForegroundColor White
    Write-Host ("       Nombre      : {0}" -f $item.Nombre)
    Write-Host ("       Fabricante  : {0}" -f $item.Fabricante)
    Write-Host ("       Estado      : {0}" -f $item.Estado)
    Write-Host ("       Canal/Tipo  : {0}" -f $item.Canal)
    $keyShow = if ($item.ProductKey) { $item.ProductKey } elseif ($item.PartialKey) { "Parcial (ultimos 5): $($item.PartialKey)" } else { '(no disponible)' }
    Write-Host ("       Clave       : {0}" -f $keyShow)
    Write-Host ("       Categoria   : {0}" -f $item.Categoria) -ForegroundColor Cyan
    Write-Host ("       Recomendac. : Subir como LICENCIA en Snipe-IT (no como activo/accesorio). Revise antes de confirmar." -f '') -ForegroundColor Green

    $choice = Read-Host "       Subir al sistema Snipe-IT? [S/N/Q] (default: N)"
    if (-not $choice) { $choice = 'N' }
    $choice = $choice.Trim().ToUpperInvariant()

    if ($choice -eq 'Q') { Write-Warn "Salida solicitada por el usuario."; break }
    if ($choice -ne 'S' -and $choice -ne 'SI') {
        Write-Info "Omitida."
        $results += [PSCustomObject]@{ Nombre=$item.Nombre; Tipo=$item.Tipo; Accion='omitida'; SnipeId=''; Detalle='' }
        continue
    }

    $newName = Read-Host ("       Nombre en Snipe-IT (Enter = '{0}')" -f $item.Nombre)
    if ($newName -and $newName.Trim()) { $item.Nombre = $newName.Trim() }

    try {
        $r = Upsert-License -baseUrl $baseUrl -headers $headers -item $item
        $idTxt = if ($r.id) { $r.id } else { '(sin id devuelto)' }
        Write-Ok ("Licencia {0} en Snipe-IT (ID: {1})" -f $r.action, $idTxt)
        $results += [PSCustomObject]@{ Nombre=$item.Nombre; Tipo=$item.Tipo; Accion=("licencia " + $r.action); SnipeId=$r.id; Detalle='' }
    } catch {
        $msg = $_.Exception.Message
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $msg = $msg + " | " + $_.ErrorDetails.Message }
        Write-Err ("Fallo al subir: {0}" -f $msg)
        $results += [PSCustomObject]@{ Nombre=$item.Nombre; Tipo=$item.Tipo; Accion='error'; SnipeId=''; Detalle=$msg }
    }
}

Write-Section "RESUMEN"
if ($results.Count -eq 0) {
    Write-Info "No se realizaron acciones."
} else {
    $results | Select-Object Nombre, Accion, SnipeId, Tipo | Format-Table -AutoSize -Wrap
    $okCount = @($results | Where-Object { $_.Accion -match 'creada|actualizada' }).Count
    $omitCount = @($results | Where-Object { $_.Accion -eq 'omitida' }).Count
    $errCount = @($results | Where-Object { $_.Accion -eq 'error' }).Count
    Write-Host ("  Subidas/actualizadas: {0}" -f $okCount) -ForegroundColor Green
    Write-Host ("  Omitidas            : {0}" -f $omitCount) -ForegroundColor DarkYellow
    Write-Host ("  Errores             : {0}" -f $errCount) -ForegroundColor Red
}

Write-Host ''
Write-Info "Nota: Windows puede exponer clave OEM (BIOS). Office normalmente solo expone los ultimos 5 caracteres."
Write-Info "Las licencias se suben al modulo LICENCIAS de Snipe-IT, no como activos."

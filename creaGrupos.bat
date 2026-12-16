@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title creaGrupos - Crear grupos/privilegios en Snipe-IT
echo.
echo  Cargando asistente para crear grupos en Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:CREAGRUPOS_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# creaGrupos.bat (bloque PowerShell embebido)
# Crea grupos de permisos en Snipe-IT (Normal/Admin/Superusuario).
# No crea nada sin confirmacion.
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
    if ($global:CREAGRUPOS_BAT) { return (Split-Path -Parent $global:CREAGRUPOS_BAT) }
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
    if ($null -ne $Body) { $params.Body = ($Body | ConvertTo-Json -Depth 10 -Compress) }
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
        try { return ($res.messages | ConvertTo-Json -Compress -Depth 6) } catch { return [string]$res.messages }
    }
    return 'error desconocido'
}
function Find-GroupByName($groups, $name) {
    $n = $name.Trim().ToLowerInvariant()
    foreach ($g in @($groups)) {
        if ($g.name -and $g.name.ToString().Trim().ToLowerInvariant() -eq $n) { return $g }
    }
    return $null
}

# ------------------- MAIN -------------------
$ErrorActionPreference = 'SilentlyContinue'
Write-Title "CREAR GRUPOS / PRIVILEGIOS EN SNIPE-IT"
$scriptDir = Get-ScriptDir
Write-Host ("  Equipo : {0}" -f $env:COMPUTERNAME)
Write-Host ("  Usuario: {0}" -f $env:USERNAME)
Write-Host ("  Fecha  : {0}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))

# Cargar config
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
    Write-Err ("No se pudo conectar a Snipe-IT: {0}" -f $_.Exception.Message)
    exit 1
}

Write-Section "GRUPOS EXISTENTES"
$groups = @()
try { $groups = @(Get-SnipeAll $baseUrl $headers '/api/v1/groups' $null) } catch {}
if ($groups.Count -eq 0) {
    Write-Warn "No hay grupos creados en Snipe-IT."
} else {
    foreach ($g in $groups) {
        $permTxt = ''
        try {
            if ($g.permissions) {
                $p = @()
                if ($g.permissions.superuser -eq '1' -or $g.permissions.superuser -eq 1 -or $g.permissions.superuser -eq $true) { $p += 'superuser' }
                if ($g.permissions.admin -eq '1' -or $g.permissions.admin -eq 1 -or $g.permissions.admin -eq $true) { $p += 'admin' }
                if ($p.Count -gt 0) { $permTxt = " [permisos: $($p -join ', ')]" }
            }
        } catch {}
        Write-Host ("  [{0}] {1}{2}" -f $g.id, $g.name, $permTxt)
    }
}

Write-Section "GRUPOS SUGERIDOS"
Write-Info "Se pueden crear estos grupos base:"
Write-Host "  [1] Usuarios Superusuarios  -> permiso superuser (acceso total)"
Write-Host "  [2] Usuarios Admin          -> permiso admin"
Write-Host "  [3] Usuarios                -> sin permisos admin/superuser (grupo base)"
Write-Host "  [4] Crear grupo personalizado"
Write-Host "  [0] Salir"
Write-Host ''

$choice = Read-Host "  Seleccione opcion (ej: 1,2,3 o 1)"
if (-not $choice) { $choice = '0' }
$parts = @($choice -split '[,; ]+' | Where-Object { $_ -and $_.Trim() } | ForEach-Object { $_.Trim() })

$toCreate = @()
foreach ($p in $parts) {
    switch ($p) {
        '1' {
            $toCreate += [PSCustomObject]@{
                Name = 'Usuarios Superusuarios'
                Notes = 'Grupo con acceso total (superuser) creado por creaGrupos.bat'
                Permissions = @{ superuser = '1' }
            }
        }
        '2' {
            $toCreate += [PSCustomObject]@{
                Name = 'Usuarios Admin'
                Notes = 'Grupo administrativo creado por creaGrupos.bat'
                Permissions = @{ admin = '1' }
            }
        }
        '3' {
            $toCreate += [PSCustomObject]@{
                Name = 'Usuarios'
                Notes = 'Grupo base de usuarios sin privilegios administrativos'
                Permissions = @{}
            }
        }
        '4' {
            $name = Read-Host "    Nombre del grupo personalizado"
            if (-not $name -or -not $name.Trim()) { Write-Warn "Nombre vacio, se omite."; continue }
            $notes = Read-Host "    Notas (opcional)"
            Write-Info "    Permisos rapidos: [S] superuser, [A] admin, [N] ninguno"
            $permChoice = Read-Host "    Permiso (default: N)"
            if (-not $permChoice) { $permChoice = 'N' }
            $permChoice = $permChoice.Trim().ToUpperInvariant()
            $perms = @{}
            if ($permChoice -eq 'S') { $perms.superuser = '1' }
            elseif ($permChoice -eq 'A') { $perms.admin = '1' }
            $toCreate += [PSCustomObject]@{ Name = $name.Trim(); Notes = $notes; Permissions = $perms }
        }
        '0' { }
        default { Write-Warn "Opcion no reconocida: $p" }
    }
}

if ($toCreate.Count -eq 0) {
    Write-Info "No hay grupos para crear."
    exit 0
}

$results = @()
foreach ($g in $toCreate) {
    $existing = Find-GroupByName $groups $g.Name
    if ($existing) {
        Write-Warn ("El grupo '{0}' ya existe (ID: {1}). Se omite." -f $g.Name, $existing.id)
        $results += [PSCustomObject]@{ Grupo=$g.Name; Accion='ya existia'; SnipeId=$existing.id; Detalle='' }
        continue
    }

    Write-Host ''
    Write-Host ("  Grupo a crear: {0}" -f $g.Name) -ForegroundColor White
    $permText = if ($g.Permissions -and $g.Permissions.Count -gt 0) { ($g.Permissions | ConvertTo-Json -Compress) } else { '(sin permisos admin/superuser)' }
    Write-Host ("  Permisos     : {0}" -f $permText)
    $confirm = Read-Host "  Confirmar creacion? [S/N] (default: S)"
    if (-not $confirm) { $confirm = 'S' }
    if ($confirm.Trim().ToUpperInvariant() -notin @('S','SI','Y','YES')) {
        Write-Info "Omitido."
        $results += [PSCustomObject]@{ Grupo=$g.Name; Accion='omitido'; SnipeId=''; Detalle='no confirmado' }
        continue
    }

    try {
        $body = @{ name = $g.Name }
        if ($g.Notes) { $body.notes = $g.Notes }
        # Snipe-IT espera permissions como JSON string u objeto segun version; enviamos objeto
        $body.permissions = $g.Permissions
        $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/groups" -Headers $headers -Body $body
        if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
        $id = $null
        if ($res -and $res.payload -and $res.payload.id) { $id = $res.payload.id }
        elseif ($res -and $res.id) { $id = $res.id }
        Write-Ok ("Grupo creado: {0} (ID: {1})" -f $g.Name, $(if ($id) { $id } else { '(sin id devuelto)' }))
        $results += [PSCustomObject]@{ Grupo=$g.Name; Accion='creado'; SnipeId=$id; Detalle='' }
    } catch {
        $msg = $_.Exception.Message
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $msg = $msg + " | " + $_.ErrorDetails.Message }
        Write-Err ("Fallo al crear grupo '{0}': {1}" -f $g.Name, $msg)
        $results += [PSCustomObject]@{ Grupo=$g.Name; Accion='error'; SnipeId=''; Detalle=$msg }
    }
}

Write-Section "RESUMEN"
if ($results.Count -eq 0) {
    Write-Info "No se realizaron acciones."
} else {
    $results | Select-Object Grupo, Accion, SnipeId, Detalle | Format-Table -AutoSize -Wrap
}

Write-Host ''
Write-Info "Luego ejecute subePersonas.bat y asigne el grupo por perfil (A/S/N/G)."
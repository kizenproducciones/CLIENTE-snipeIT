@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title subePersonas - Cargar personas/usuarios en Snipe-IT
echo.
echo  Cargando asistente para subir personas a Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:SUBEPERSONAS_BAT=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# subePersonas.bat (bloque PowerShell embebido)
# Crea/actualiza usuarios en Snipe-IT consultando datos y
# privilegios (grupos). No sube nada sin confirmacion.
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
    if ($global:SUBEPERSONAS_BAT) { return (Split-Path -Parent $global:SUBEPERSONAS_BAT) }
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
function Get-SnipeErrorMessage($res) {
    if (-not $res) { return 'respuesta vacia' }
    if ($res.messages) {
        if ($res.messages -is [string]) { return $res.messages }
        try { return ($res.messages | ConvertTo-Json -Compress -Depth 6) } catch { return [string]$res.messages }
    }
    return 'error desconocido'
}
function Read-Required($prompt) {
    while ($true) {
        $v = Read-Host $prompt
        if ($v -and $v.Trim()) { return $v.Trim() }
        Write-Warn "Este campo es obligatorio."
    }
}
function Read-Optional($prompt) {
    $v = Read-Host $prompt
    if ($v -and $v.Trim()) { return $v.Trim() }
    return $null
}
function Read-SecretPlain($prompt) {
    # Read-Host -AsSecureString oculta pero complica; para script cliente usamos entrada visible con aviso.
    $v = Read-Host $prompt
    if ($v -and $v.Trim()) { return $v.Trim() }
    return $null
}

function Find-User($baseUrl, $headers, $username, $email) {
    if ($username) {
        $all = Get-SnipeAll $baseUrl $headers '/api/v1/users' $username
        foreach ($u in @($all)) {
            if ($u.username -and $u.username.ToString().Trim().ToLowerInvariant() -eq $username.Trim().ToLowerInvariant()) { return $u }
        }
    }
    if ($email) {
        $all = Get-SnipeAll $baseUrl $headers '/api/v1/users' $email
        foreach ($u in @($all)) {
            if ($u.email -and $u.email.ToString().Trim().ToLowerInvariant() -eq $email.Trim().ToLowerInvariant()) { return $u }
        }
    }
    return $null
}

# ------------------- MAIN -------------------
$ErrorActionPreference = 'SilentlyContinue'
Write-Title "SUBIR PERSONAS / USUARIOS A SNIPE-IT"
$scriptDir = Get-ScriptDir
Write-Host ("  Equipo : {0}" -f $env:COMPUTERNAME)
Write-Host ("  Usuario: {0}" -f $env:USERNAME)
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

# Cargar grupos (privilegios)
Write-Section "GRUPOS / PRIVILEGIOS DISPONIBLES EN SNIPE-IT"
$groups = @()
try {
    $groups = @(Get-SnipeAll $baseUrl $headers '/api/v1/groups' $null)
    if ($groups.Count -eq 0) {
        Write-Warn "No se encontraron grupos en Snipe-IT. Puede crear el usuario sin grupo."
    } else {
        foreach ($g in $groups) {
            $gid = $g.id
            $gname = $g.name
            $perms = $null
            $permTxt = ''
            try {
                if ($g.permissions) {
                    $perms = $g.permissions
                    $p = @()
                    if ($perms.superuser -eq '1' -or $perms.superuser -eq 1 -or $perms.superuser -eq $true) { $p += 'superuser' }
                    if ($perms.admin -eq '1' -or $perms.admin -eq 1 -or $perms.admin -eq $true) { $p += 'admin' }
                    if ($p.Count -gt 0) { $permTxt = " [permisos: $($p -join ', ')]" }
                }
            } catch {}
            $gnotes = if ($g.notes) { " - $($g.notes)" } else { '' }
            Write-Host ("  [{0}] {1}{2}{3}" -f $gid, $gname, $permTxt, $gnotes)
        }
    }
} catch {
    Write-Warn "No se pudieron cargar grupos. Puede continuar sin asignar grupo."
}

# Cargar ubicaciones/departamentos (opcionales, para mostrar)
$locations = @()
try { $locations = @(Get-SnipeAll $baseUrl $headers '/api/v1/locations' $null) } catch {}
$departments = @()
try { $departments = @(Get-SnipeAll $baseUrl $headers '/api/v1/departments' $null) } catch {}

$results = @()
while ($true) {
    Write-Section "DATOS DE LA PERSONA"
    Write-Info "Ingrese los datos. Los campos marcados con * son obligatorios."

    $firstName = Read-Required "  * Nombre"
    $lastName  = Read-Required "  * Apellido"
    $username  = Read-Required "  * Usuario (username)"
    $email     = Read-Optional "    Email (opcional)"
    $employee  = Read-Optional "    Numero de empleado (opcional)"
    $jobtitle  = Read-Optional "    Cargo (opcional)"
    $phone     = Read-Optional "    Telefono (opcional)"

    # Ubicacion
    $locationId = $null
    if ($locations.Count -gt 0) {
        Write-Info "  Ubicaciones disponibles:"
        foreach ($l in $locations) { Write-Host ("    [{0}] {1}" -f $l.id, $l.name) }
        $locIn = Read-Optional "    ID de ubicacion (Enter = ninguna)"
        if ($locIn -and $locIn -match '^\d+$') { $locationId = [int]$locIn }
    }

    # Departamento
    $departmentId = $null
    if ($departments.Count -gt 0) {
        Write-Info "  Departamentos disponibles:"
        foreach ($d in $departments) { Write-Host ("    [{0}] {1}" -f $d.id, $d.name) }
        $depIn = Read-Optional "    ID de departamento (Enter = ninguno)"
        if ($depIn -and $depIn -match '^\d+$') { $departmentId = [int]$depIn }
    }

    $activatedIn = Read-Host "    Usuario activado? [S/N] (default: S)"
    if (-not $activatedIn) { $activatedIn = 'S' }
    $activated = $activatedIn.Trim().ToUpperInvariant() -in @('S','SI','Y','YES','1')

    $notes = Read-Optional "    Notas (opcional)"

    # Privilegios / grupos
    $selectedGroupIds = @()
    Write-Info "  Asigne privilegios/perfil:"
    Write-Info "    [N] Normal (sin grupo admin/superuser)"
    Write-Info "    [A] Admin (busca grupo admin / 'Usuarios Admin')"
    Write-Info "    [S] Superusuario (busca grupo superuser / 'Usuarios Superusuarios')"
    Write-Info "    [G] Elegir IDs de grupo manualmente"
    $perfil = Read-Host "    Perfil [N/A/S/G] (default: N)"
    if (-not $perfil) { $perfil = 'N' }
    $perfil = $perfil.Trim().ToUpperInvariant()

    $superGroups = @($groups | Where-Object {
        $n = $_.name.ToString().ToLowerInvariant()
        $isSuper = $n -match 'super'
        try { if ($_.permissions -and ($_.permissions.superuser -eq '1' -or $_.permissions.superuser -eq 1 -or $_.permissions.superuser -eq $true)) { $isSuper = $true } } catch {}
        $isSuper
    })
    $adminGroups = @($groups | Where-Object {
        $n = $_.name.ToString().ToLowerInvariant()
        $isAdmin = $n -match 'admin'
        try { if ($_.permissions -and ($_.permissions.admin -eq '1' -or $_.permissions.admin -eq 1 -or $_.permissions.admin -eq $true)) { $isAdmin = $true } } catch {}
        $isAdmin
    })

    if ($perfil -eq 'S') {
        if ($superGroups.Count -gt 0) {
            $selectedGroupIds += @($superGroups | ForEach-Object { [int]$_.id })
            Write-Ok ("Asignando grupo(s) superusuario: {0}" -f (($superGroups | ForEach-Object { "$($_.id):$($_.name)" }) -join ', '))
        } else {
            Write-Warn "No se encontro grupo superusuario por nombre/permiso. Ingrese IDs manualmente."
            $gIn = Read-Optional "    IDs de grupos (ej: 1,2)"
            if ($gIn) { foreach ($part in ($gIn -split '[,; ]+')) { $p = $part.Trim(); if ($p -match '^\d+$') { $selectedGroupIds += [int]$p } } }
        }
    } elseif ($perfil -eq 'A') {
        if ($adminGroups.Count -gt 0) {
            $selectedGroupIds += @($adminGroups | ForEach-Object { [int]$_.id })
            Write-Ok ("Asignando grupo(s) admin: {0}" -f (($adminGroups | ForEach-Object { "$($_.id):$($_.name)" }) -join ', '))
        } else {
            Write-Warn "No se encontro grupo admin por nombre/permiso. Ingrese IDs manualmente."
            $gIn = Read-Optional "    IDs de grupos (ej: 1,2)"
            if ($gIn) { foreach ($part in ($gIn -split '[,; ]+')) { $p = $part.Trim(); if ($p -match '^\d+$') { $selectedGroupIds += [int]$p } } }
        }
    } elseif ($perfil -eq 'G') {
        $gIn = Read-Optional "    IDs de grupos (ej: 1,2) (Enter = sin grupo)"
        if ($gIn) {
            foreach ($part in ($gIn -split '[,; ]+')) {
                $p = $part.Trim()
                if ($p -match '^\d+$') { $selectedGroupIds += [int]$p }
            }
        }
    } else {
        Write-Info "  Perfil normal: sin grupo admin/superuser."
        $gIn = Read-Optional "    (Opcional) IDs de grupos normales (Enter = ninguno)"
        if ($gIn) {
            foreach ($part in ($gIn -split '[,; ]+')) {
                $p = $part.Trim()
                if ($p -match '^\d+$') { $selectedGroupIds += [int]$p }
            }
        }
    }

    $selectedGroupIds = @($selectedGroupIds | Select-Object -Unique)

    # Password
    Write-Info "  La contraseña se mostrara al escribirla (limitacion de consola)."
    $password = $null
    while (-not $password) {
        $password = Read-SecretPlain "  * Contraseña"
        if (-not $password) { Write-Warn "La contraseña es obligatoria para crear usuario nuevo." }
    }
    $password2 = Read-SecretPlain "  * Confirmar contraseña"
    if ($password -cne $password2) {
        Write-Warn "Las contraseñas no coinciden. Se cancela esta persona."
        $again = Read-Host "  Desea intentar otra persona? [S/N] (default: N)"
        if (-not $again) { $again = 'N' }
        if ($again.Trim().ToUpperInvariant() -notin @('S','SI')) { break } else { continue }
    }

    # Resumen y confirmacion
    Write-Section "RESUMEN PERSONA"
    Write-Host ("  Nombre      : {0} {1}" -f $firstName, $lastName)
    Write-Host ("  Username    : {0}" -f $username)
    Write-Host ("  Email       : {0}" -f $(if ($email) { $email } else { '(sin email)' }))
    Write-Host ("  Empleado #  : {0}" -f $(if ($employee) { $employee } else { '(vacio)' }))
    Write-Host ("  Cargo       : {0}" -f $(if ($jobtitle) { $jobtitle } else { '(vacio)' }))
    Write-Host ("  Telefono    : {0}" -f $(if ($phone) { $phone } else { '(vacio)' }))
    Write-Host ("  UbicacionId : {0}" -f $(if ($locationId) { $locationId } else { '(ninguna)' }))
    Write-Host ("  DptoId      : {0}" -f $(if ($departmentId) { $departmentId } else { '(ninguno)' }))
    Write-Host ("  Activado    : {0}" -f $(if ($activated) { 'Si' } else { 'No' }))
    Write-Host ("  Grupos      : {0}" -f $(if ($selectedGroupIds.Count -gt 0) { ($selectedGroupIds -join ', ') } else { '(sin grupo)' }))
    Write-Host ("  Notas       : {0}" -f $(if ($notes) { $notes } else { '(vacio)' }))

    $confirm = Read-Host "  Subir esta persona a Snipe-IT? [S/N] (default: N)"
    if (-not $confirm) { $confirm = 'N' }
    if ($confirm.Trim().ToUpperInvariant() -notin @('S','SI','Y','YES')) {
        Write-Info "Persona omitida (no confirmada)."
        $results += [PSCustomObject]@{ Usuario=$username; Nombre="$firstName $lastName"; Accion='omitida'; SnipeId=''; Detalle='no confirmada' }
    } else {
        try {
            $existing = Find-User $baseUrl $headers $username $email
            $body = @{
                first_name = $firstName
                last_name  = $lastName
                username   = $username
                activated  = $activated
                password   = $password
                password_confirmation = $password2
            }
            if ($email) { $body.email = $email }
            if ($employee) { $body.employee_num = $employee }
            if ($jobtitle) { $body.jobtitle = $jobtitle }
            if ($phone) { $body.phone = $phone }
            if ($locationId) { $body.location_id = $locationId }
            if ($departmentId) { $body.department_id = $departmentId }
            if ($notes) { $body.notes = $notes }
            if ($selectedGroupIds.Count -gt 0) { $body.groups = $selectedGroupIds }

            if ($existing -and $existing.id) {
                $res = Invoke-Snipe -Method 'PATCH' -Uri ("$baseUrl/api/v1/users/{0}" -f $existing.id) -Headers $headers -Body $body
                if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
                Write-Ok ("Usuario actualizado en Snipe-IT (ID: {0})" -f $existing.id)
                $results += [PSCustomObject]@{ Usuario=$username; Nombre="$firstName $lastName"; Accion='actualizado'; SnipeId=$existing.id; Detalle='' }
            } else {
                $res = Invoke-Snipe -Method 'POST' -Uri "$baseUrl/api/v1/users" -Headers $headers -Body $body
                if ($res -and $res.status -eq 'error') { throw (Get-SnipeErrorMessage $res) }
                $id = $null
                if ($res -and $res.payload -and $res.payload.id) { $id = $res.payload.id }
                elseif ($res -and $res.id) { $id = $res.id }
                Write-Ok ("Usuario creado en Snipe-IT (ID: {0})" -f $(if ($id) { $id } else { '(sin id devuelto)' }))
                $results += [PSCustomObject]@{ Usuario=$username; Nombre="$firstName $lastName"; Accion='creado'; SnipeId=$id; Detalle='' }
            }
        } catch {
            $msg = $_.Exception.Message
            if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $msg = $msg + " | " + $_.ErrorDetails.Message }
            Write-Err ("Fallo al subir usuario: {0}" -f $msg)
            $results += [PSCustomObject]@{ Usuario=$username; Nombre="$firstName $lastName"; Accion='error'; SnipeId=''; Detalle=$msg }
        }
    }

    $again = Read-Host "  Desea cargar otra persona? [S/N] (default: N)"
    if (-not $again) { $again = 'N' }
    if ($again.Trim().ToUpperInvariant() -notin @('S','SI','Y','YES')) { break }
}

Write-Section "RESUMEN"
if ($results.Count -eq 0) {
    Write-Info "No se realizaron acciones."
} else {
    $results | Select-Object Usuario, Nombre, Accion, SnipeId | Format-Table -AutoSize -Wrap
    $okCount = @($results | Where-Object { $_.Accion -match 'creado|actualizado' }).Count
    $omitCount = @($results | Where-Object { $_.Accion -eq 'omitida' }).Count
    $errCount = @($results | Where-Object { $_.Accion -eq 'error' }).Count
    Write-Host ("  Creados/actualizados: {0}" -f $okCount) -ForegroundColor Green
    Write-Host ("  Omitidos            : {0}" -f $omitCount) -ForegroundColor DarkYellow
    Write-Host ("  Errores             : {0}" -f $errCount) -ForegroundColor Red
}

Write-Host ''
Write-Info "Nota: los privilegios en Snipe-IT se asignan por GRUPOS. Seleccione el/los IDs de grupo correspondientes."
Write-Info "Si el usuario ya existe (mismo username/email), el script intentara actualizarlo."
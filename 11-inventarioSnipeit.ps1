# 11-inventarioSnipeit.ps1
# Recolector de inventario local para Snipe-IT (Windows / PowerShell 5.1+)
# - No instala nada, no modifica el sistema.
# - Recopila datos del equipo y los crea/actualiza en Snipe-IT via API.
# - No borra datos ni activos. Actualiza si ya existe (serial / asset_tag / nombre).

param(
  [string]$SnipeUrl = $env:SNIPE_URL,
  [string]$ApiToken = $env:SNIPE_TOKEN
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$DEFAULT_URL = 'http://192.168.0.10'
if (-not $SnipeUrl) { $SnipeUrl = $DEFAULT_URL }
$SnipeUrl = $SnipeUrl.Trim().TrimEnd('/')

$BaseDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ReportDir = Join-Path $BaseDir 'reportes_inventario'
New-Item -ItemType Directory -Force -Path $ReportDir | Out-Null

$ts = Get-Date -Format 'yyyyMMdd_HHmmss'
$hostName = $env:COMPUTERNAME
$baseName = "inventario_${hostName}_$ts"
$txtPath  = Join-Path $ReportDir ($baseName + '.txt')
$jsonPath = Join-Path $ReportDir ($baseName + '.json')
$csvPath  = Join-Path $ReportDir ($baseName + '.csv')

function W([string]$s) {
  $s | Tee-Object -FilePath $txtPath -Append
}

function Get-FirstNonEmpty([object[]]$Values) {
  foreach ($v in $Values) {
    if ($null -ne $v) {
      $s = [string]$v
      if ($s.Trim() -ne '') { return $s.Trim() }
    }
  }
  return ''
}

function Fmt-Date([object]$d) {
  if ($null -eq $d) { return '' }
  try {
    if ($d -is [DateTime]) { return $d.ToString('yyyy-MM-dd HH:mm:ss') }
    $dt = [Management.ManagementDateTimeConverter]::ToDateTime([string]$d)
    return $dt.ToString('yyyy-MM-dd HH:mm:ss')
  } catch {
    return [string]$d
  }
}

# ---------------- UI ----------------
'' | Set-Content -Path $txtPath -Encoding UTF8
W '=========================================='
W '  INVENTARIO LOCAL DE EQUIPO (CLIENTE)'
W '=========================================='
W ("Fecha: " + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
W ("Equipo: $hostName")
W ("Snipe-IT: $SnipeUrl")
W ''

# ---------------- Recoleccion ----------------
$cs      = Get-CimInstance Win32_ComputerSystem
$bios    = Get-CimInstance Win32_BIOS
$os      = Get-CimInstance Win32_OperatingSystem
$cpu     = Get-CimInstance Win32_Processor | Select-Object -First 1
$csp     = Get-CimInstance Win32_ComputerSystemProduct
$disks   = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3"
$ramMods = @(Get-CimInstance Win32_PhysicalMemory)
$diskDrives = @(Get-CimInstance Win32_DiskDrive)
$netAdaptersRaw = @(Get-CimInstance Win32_NetworkAdapter -ErrorAction SilentlyContinue | Where-Object { $_.PhysicalAdapter -eq $true -and $_.MACAddress })
$videoRaw = @(Get-CimInstance Win32_VideoController)

$serial = Get-FirstNonEmpty @($bios.SerialNumber)
if (-not $serial -or $serial -match '^(?i)(To be filled|Default string|None|Not Specified|System Serial Number)$') {
  $serial = ''
}
$uuid = Get-FirstNonEmpty @($csp.UUID)
# Sin serial BIOS real: usar UUID como identificador unico (evita colision por hostname)
if (-not $serial -and $uuid) { $serial = $uuid }

$manufacturer = Get-FirstNonEmpty @($cs.Manufacturer, $bios.Manufacturer)
$model        = Get-FirstNonEmpty @($cs.Model)

$ramGb = $null
if ($cs.TotalPhysicalMemory) { $ramGb = [math]::Round([double]$cs.TotalPhysicalMemory / 1GB, 2) }

$cpuName = Get-FirstNonEmpty @($cpu.Name)
$cpuCores = $cpu.NumberOfCores
$cpuThreads = $cpu.NumberOfLogicalProcessors

$ramModules = @()
foreach ($m in $ramMods) {
  $capGb = ''
  if ($m.Capacity) { $capGb = [math]::Round([double]$m.Capacity / 1GB, 2) }
  $ramModules += ("Fabricante={0}; Parte={1}; Serie={2}; Capacidad={3}GB; Velocidad={4}MHz; TipoSMBIOS={5}" -f ([string]$m.Manufacturer).Trim(), ([string]$m.PartNumber).Trim(), ([string]$m.SerialNumber).Trim(), $capGb, ([string]$m.Speed).Trim(), ([string]$m.SMBIOSMemoryType).Trim())
}

$diskList = @()
foreach ($d in $disks) {
  $sizeGb = if ($d.Size) { [math]::Round([double]$d.Size/1GB,2) } else { '' }
  $freeGb = if ($d.FreeSpace) { [math]::Round([double]$d.FreeSpace/1GB,2) } else { '' }
  $diskList += ("{0} {1}GB libres {2}GB" -f $d.DeviceID, $sizeGb, $freeGb)
}

$physicalDisks = @()
foreach ($d in $diskDrives) {
  $sizeGb = ''
  if ($d.Size) { $sizeGb = [math]::Round([double]$d.Size / 1GB, 2) }
  $physicalDisks += ("Fabricante={0}; Modelo={1}; Serie={2}; Tamano={3}GB; Interfaz={4}; Tipo={5}" -f ([string]$d.Manufacturer).Trim(), ([string]$d.Model).Trim(), ([string]$d.SerialNumber).Trim(), $sizeGb, ([string]$d.InterfaceType).Trim(), ([string]$d.MediaType).Trim())
}

$adapters = @(Get-NetAdapter -Physical -ErrorAction SilentlyContinue | Where-Object { $_.Status -ne 'Not Present' })
$macs = @($adapters | Where-Object { $_.MacAddress } | Select-Object -ExpandProperty MacAddress -Unique)

$ips = @()
try {
  $ips = @(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction Stop |
    Where-Object { $_.IPAddress -notlike '127.*' -and $_.IPAddress -notlike '169.254*' } |
    Select-Object -ExpandProperty IPAddress -Unique)
} catch {
  $ips = @()
}
if (-not $ips -or $ips.Count -eq 0) {
  try {
    $cfgs = @(Get-CimInstance Win32_NetworkAdapterConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.IPEnabled })
    foreach ($c in $cfgs) { foreach ($ip in @($c.IPAddress)) { if ($ip -and $ip -notmatch ':' -and $ip -notlike '127.*' -and $ip -notlike '169.254*') { $ips += $ip } } }
    $ips = @($ips | Select-Object -Unique)
  } catch {}
}

$wifiAdapters = @()
$ethernetAdapters = @()
$otherAdapters = @()
foreach ($na in $netAdaptersRaw) {
  $name = [string]$na.Name
  $entry = ("Nombre={0}; Fabricante={1}; MAC={2}; Tipo={3}; Velocidad={4}; PNP={5}" -f $name.Trim(), ([string]$na.Manufacturer).Trim(), ([string]$na.MACAddress).Trim(), ([string]$na.AdapterType).Trim(), ([string]$na.Speed).Trim(), ([string]$na.PNPDeviceID).Trim())
  $n = $name.ToLower()
  $isWifi = ($n -match 'wi-?fi|wireless|wlan|802\.11')
  $isEth  = ($n -match 'ethernet|gigabit|family controller|realtek pcie gbe|tplink|usb 10/100')
  $entryNorm = $entry.ToLower()
  if ($entryNorm -match 'wireless|wi-?fi|wlan|802\.11') { $isWifi = $true }
  if ($entryNorm -match 'ethernet|gbe|family controller') { $isEth = $true }
  if ($isWifi) { $wifiAdapters += $entry }
  elseif ($isEth) { $ethernetAdapters += $entry }
  else { $otherAdapters += $entry }
}

$videoList = @()
$videoRamTotalMb = 0
foreach ($vc in $videoRaw) {
  $ramMb = 0
  if ($vc.AdapterRAM -and [int64]$vc.AdapterRAM -gt 0) { $ramMb = [int][math]::Round([double]$vc.AdapterRAM / 1MB, 0) }
  $videoRamTotalMb += $ramMb
  $res = ''
  if ($vc.CurrentHorizontalResolution -and $vc.CurrentVerticalResolution) { $res = "{0}x{1}" -f $vc.CurrentHorizontalResolution, $vc.CurrentVerticalResolution }
  $videoList += ("Nombre={0}; ProcesadorVideo={1}; RAM={2}MB; Driver={3}; Resolucion={4}" -f ([string]$vc.Name).Trim(), ([string]$vc.VideoProcessor).Trim(), $ramMb, ([string]$vc.DriverVersion).Trim(), $res)
}

$loggedUser = Get-FirstNonEmpty @($cs.UserName, ("{0}\{1}" -f $env:USERDOMAIN, $env:USERNAME))
$domain = Get-FirstNonEmpty @($cs.Domain, $env:USERDOMAIN)

$inv = [ordered]@{
  collected_at      = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
  hostname          = $hostName
  serial            = $serial
  uuid              = $uuid
  manufacturer      = $manufacturer
  model             = $model
  os                = [string]$os.Caption
  os_version        = [string]$os.Version
  os_build          = [string]$os.BuildNumber
  os_arch           = [string]$os.OSArchitecture
  cpu               = $cpuName
  cpu_nucleos       = $cpuCores
  cpu_hilos         = $cpuThreads
  ram_gb            = $ramGb
  ram_modulos_cantidad = $ramMods.Count
  ram_modulos       = ($ramModules -join ' | ')
  disks             = ($diskList -join ' | ')
  discos_fisicos    = ($physicalDisks -join ' | ')
  video_ram_total_mb = $videoRamTotalMb
  video             = ($videoList -join ' | ')
  ip_addresses      = ($ips -join ', ')
  mac_addresses     = ($macs -join ', ')
  red_wifi          = ($wifiAdapters -join ' | ')
  red_ethernet      = ($ethernetAdapters -join ' | ')
  red_otros         = ($otherAdapters -join ' | ')
  logged_user       = $loggedUser
  domain            = $domain
  last_boot         = (Fmt-Date $os.LastBootUpTime)
  install_date      = (Fmt-Date $os.InstallDate)
}

# ---------------- Salida local ----------------
W ("Hostname: " + $inv.hostname)
W ("Serial: " + $inv.serial)
W ("UUID: " + $inv.uuid)
W ("Fabricante: " + $inv.manufacturer)
W ("Modelo: " + $inv.model)
W ("SO: " + $inv.os + " " + $inv.os_version + " (" + $inv.os_arch + ") build " + $inv.os_build)
W ("CPU: " + $inv.cpu)
W ("CPU nucleos: " + $inv.cpu_nucleos + " | Hilos: " + $inv.cpu_hilos)
W ("RAM (GB): " + $inv.ram_gb)
W ("RAM modulos (cantidad): " + $inv.ram_modulos_cantidad)
W ("RAM modulos: " + $inv.ram_modulos)
W ("Discos logicos: " + $inv.disks)
W ("Discos fisicos: " + $inv.discos_fisicos)
W ("Video (RAM total MB): " + $inv.video_ram_total_mb)
W ("Video: " + $inv.video)
W ("IPs: " + $inv.ip_addresses)
W ("MACs: " + $inv.mac_addresses)
W ("Red WiFi: " + $inv.red_wifi)
W ("Red Ethernet: " + $inv.red_ethernet)
W ("Red Otros: " + $inv.red_otros)
W ("Usuario: " + $inv.logged_user)
W ("Dominio: " + $inv.domain)
W ("Ultimo arranque: " + $inv.last_boot)
W ("Instalacion SO: " + $inv.install_date)
W ''
W ("Reporte TXT:  $txtPath")
W ("Reporte JSON: $jsonPath")
W ("Reporte CSV:  $csvPath")

$inv | ConvertTo-Json -Depth 6 | Set-Content -Path $jsonPath -Encoding UTF8
[PSCustomObject]$inv | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8

# ---------------- Subida a Snipe-IT ----------------
function Get-PlainToken([string]$t) {
  if (-not $t) { return '' }
  # limpiar control chars (copy/paste)
  $chars = @($t.ToCharArray() | Where-Object { (([int]$_) -ge 32) -and (([int]$_) -ne 127) })
  return (-join $chars).Trim()
}

function Invoke-Snipe([string]$Method, [string]$Path, $Body=$null) {
  $uri = $SnipeUrl.TrimEnd('/') + '/api/v1' + $Path
  $headers = @{ 'Authorization' = "Bearer $ApiToken"; 'Accept' = 'application/json' }
  try {
    if ($null -ne $Body) {
      $json = $Body | ConvertTo-Json -Depth 8
      $jsonBytes = [System.Text.Encoding]::UTF8.GetBytes($json)
      return Invoke-RestMethod -Method $Method -Uri $uri -Headers $headers -ContentType 'application/json; charset=utf-8' -Body $jsonBytes
    } else {
      return Invoke-RestMethod -Method $Method -Uri $uri -Headers $headers
    }
  } catch {
    $detail = $_.Exception.Message
    $resp = $_.Exception.Response
    if ($resp) {
      try {
        $sr = New-Object System.IO.StreamReader($resp.GetResponseStream())
        $bodyText = $sr.ReadToEnd()
        $sr.Close()
        if ($bodyText) { $detail = $detail + " | Respuesta API: " + $bodyText }
      } catch {}
    }
    throw $detail
  }
}

function Upload-ToSnipe {
  W ''
  W '=========================================='
  W '  SUBIDA A SNIPE-IT (API)'
  W '=========================================='

  # status
  $statuses = Invoke-Snipe GET '/statuslabels?limit=50'
  $status = $null
  foreach ($r in @($statuses.rows)) {
    $meta = ([string]$r.type_meta).ToLower()
    $name = [string]$r.name
    if ($meta -in @('deployed','deployable','pending','undeployable') -or $name -match 'Ready|Listo|Deploy') { $status = $r; break }
  }
  if (-not $status -and $statuses.rows -and $statuses.rows.Count -gt 0) { $status = $statuses.rows[0] }
  if (-not $status) { throw 'No se encontro Status Label en Snipe-IT. Cree uno (ej: Ready to Deploy).' }
  $statusId = $status.id
  W ("Status usado: " + $status.name + " (id=$statusId)")

  # manufacturer
  $manufacturer = [string]$inv.manufacturer
  $mfgId = $null
  if ($manufacturer) {
    $mfg = Invoke-Snipe GET ("/manufacturers?search=" + [uri]::EscapeDataString($manufacturer) + "&limit=50")
    if ($mfg.rows -and $mfg.rows.Count -gt 0) { $mfgId = $mfg.rows[0].id }
    if (-not $mfgId) {
      $created = Invoke-Snipe POST '/manufacturers' @{ name = $manufacturer }
      if ($created.payload -and $created.payload.id) { $mfgId = $created.payload.id }
      W ("Manufacturer creado: $manufacturer (id=$mfgId)")
    } else {
      W ("Manufacturer existente: $manufacturer (id=$mfgId)")
    }
  }

  # category (Computador)
  $categoryName = 'Computador'
  $cat = Invoke-Snipe GET ("/categories?search=" + [uri]::EscapeDataString($categoryName) + "&limit=50")
  $catId = $null
  foreach ($r in @($cat.rows)) {
    $ct = ([string]$r.category_type).ToLower()
    if ($r.name -eq $categoryName -and ($ct -eq 'asset' -or $ct -eq 'activo')) { $catId = $r.id; break }
  }
  if (-not $catId) {
    # fallback: match por nombre si el tipo viene localizado de otra forma
    foreach ($r in @($cat.rows)) { if ($r.name -eq $categoryName) { $catId = $r.id; break } }
  }
  if (-not $catId) {
    try {
      $created = Invoke-Snipe POST '/categories' @{ name=$categoryName; category_type='asset' }
      if ($created.payload -and $created.payload.id) { $catId = $created.payload.id }
      if ($created.status -eq 'success' -and $catId) { W ("Categoria creada: $categoryName (id=$catId)") }
      else { W ("Categoria: respuesta al crear: " + ($created | ConvertTo-Json -Compress -Depth 4)) }
    } catch {
      # si ya existe (carrera/validacion), reintentar busqueda
      $cat2 = Invoke-Snipe GET ("/categories?search=" + [uri]::EscapeDataString($categoryName) + "&limit=50")
      foreach ($r in @($cat2.rows)) { if ($r.name -eq $categoryName) { $catId = $r.id; break } }
      if ($catId) { W ("Categoria existente (recuperada): $categoryName (id=$catId)") }
      else { throw }
    }
  } else {
    W ("Categoria existente: $categoryName (id=$catId)")
  }

  # model
  $modelName = [string]$inv.model
  if (-not $modelName) { $modelName = 'Modelo desconocido' }
  $mdl = Invoke-Snipe GET ("/models?search=" + [uri]::EscapeDataString($modelName) + "&limit=50")
  $modelId = $null
  foreach ($r in @($mdl.rows)) { if ($r.name -eq $modelName) { $modelId = $r.id; break } }
  if (-not $modelId) {
    $body = @{ name=$modelName; category_id=$catId }
    if ($mfgId) { $body.manufacturer_id = $mfgId }
    $created = Invoke-Snipe POST '/models' $body
    if ($created.payload -and $created.payload.id) { $modelId = $created.payload.id }
    W ("Modelo creado: $modelName (id=$modelId)")
  } else {
    W ("Modelo existente: $modelName (id=$modelId)")
  }

  # --- Buscar activo existente (por serial, luego asset_tag=hostname, luego nombre) ---
  $existingId = $null; $existingTag = $null
  try {
    if ($inv.serial) {
      $bySerial = Invoke-Snipe GET ("/hardware/byserial/" + [uri]::EscapeDataString([string]$inv.serial))
      if ($bySerial.rows -and $bySerial.rows.Count -gt 0) { $existingId = $bySerial.rows[0].id; $existingTag = $bySerial.rows[0].asset_tag }
    }
  } catch {}
  if (-not $existingId) {
    try {
      $byTag = Invoke-Snipe GET ("/hardware/bytag/" + [uri]::EscapeDataString($hostName))
      if ($byTag -and $byTag.id) { $existingId = $byTag.id; $existingTag = $byTag.asset_tag }
    } catch {}
  }
  if (-not $existingId) {
    try {
      $byName = Invoke-Snipe GET ("/hardware?search=" + [uri]::EscapeDataString($hostName) + "&limit=50")
      $m = @($byName.rows) | Where-Object { $_.name -eq $hostName } | Select-Object -First 1
      if ($m) { $existingId = $m.id; $existingTag = $m.asset_tag }
    } catch {}
  }

  $notes = @(
    'Inventario del equipo: '
    ("FECHA: (" + $inv.collected_at + ")")
    ("Usuario: " + $inv.logged_user)
    ("Dominio: " + $inv.domain)
    ("Hostname: " + $inv.hostname)
    ("Serial: " + $inv.serial)
    ("UUID: " + $inv.uuid)
    ("IPs: " + $inv.ip_addresses)
    ("MACs: " + $inv.mac_addresses)
    '-----------------------------'
    ("SO: " + $inv.os + " " + $inv.os_version + " (" + $inv.os_arch + ") build " + $inv.os_build)
    ("CPU: " + $inv.cpu)
    ("CPU nucleos: " + $inv.cpu_nucleos + " | Hilos: " + $inv.cpu_hilos)
    ("RAM total: " + $inv.ram_gb + " GB")
    ("RAM modulos (cantidad): " + $inv.ram_modulos_cantidad)
    ("RAM modulos: " + $inv.ram_modulos)
    '-----------------------------'
    ("Discos logicos: " + $inv.disks)
    ("Discos fisicos: " + $inv.discos_fisicos)
    '-----------------------------'
    ("Video (RAM total aprox): " + $inv.video_ram_total_mb + " MB")
    ("Video: " + $inv.video)
    '-----------------------------'
    ("Red WiFi: " + $inv.red_wifi)
    '-----------------------------'
    ("Red Ethernet: " + $inv.red_ethernet)
    '-----------------------------'
    ("Red Otros: " + $inv.red_otros)
    '-----------------------------'
    ("Ultimo arranque: " + $inv.last_boot)
    ("Instalacion SO: " + $inv.install_date)
  ) -join "`n"

  $payload = @{
    name      = $hostName
    asset_tag = $hostName
    serial    = [string]$inv.serial
    model_id  = $modelId
    status_id = $statusId
    notes     = $notes
  }

  if ($existingId) {
    W "Activo existente encontrado en Snipe-IT:"
    W ("  id=$existingId  asset_tag=$existingTag  hostname=$hostName  serial=" + $inv.serial)
    $ans = Read-Host "Ya existe. Desea actualizar este activo en Snipe-IT? (S/N) [S]"
    if (-not $ans) { $ans = 'S' }
    if ($ans.ToLower() -notin @('s','si','y','yes')) {
      W 'Actualizacion cancelada por el usuario. No se realizaron cambios en Snipe-IT.'
      return
    }
    W "Actualizando activo id=$existingId ..."
    $payload2 = @{}
    foreach ($k in $payload.Keys) { $payload2[$k] = $payload[$k] }
    $payload2.Remove('asset_tag')
    $result = Invoke-Snipe PATCH "/hardware/$existingId" $payload2
    W ("Resultado: " + $result.status)
    W ("Mensajes: " + ($result.messages | ConvertTo-Json -Compress -Depth 6))
    if ($result.status -ne 'success') { throw ("Snipe-IT rechazo la actualizacion: " + ($result.messages | ConvertTo-Json -Compress -Depth 6)) }
  } else {
    W "Activo no existe. Creando..."
    $result = Invoke-Snipe POST '/hardware' $payload
    W ("Resultado: " + $result.status)
    W ("Mensajes: " + ($result.messages | ConvertTo-Json -Compress -Depth 6))
    if ($result.payload -and $result.payload.id) { W ("Nuevo activo id: " + $result.payload.id) }
    if ($result.status -ne 'success') { throw ("Snipe-IT rechazo la creacion: " + ($result.messages | ConvertTo-Json -Compress -Depth 6)) }
  }

  W ''
  W 'Subida completada. No se borro ningun dato.'
}


# ---------------- MAIN ----------------
try {
  $ApiToken = Get-PlainToken $ApiToken
  if (-not $ApiToken) {
    $tokenFile = Join-Path $BaseDir 'credenciales\snipe_token.txt'
    if (Test-Path -LiteralPath $tokenFile) {
      $ApiToken = Get-PlainToken (Get-Content -LiteralPath $tokenFile -Raw)
      if ($ApiToken) { W "Token: cargado desde credenciales\snipe_token.txt" }
    }
  }
  if (-not $ApiToken) {
    $ApiToken = Get-PlainToken (Read-Host 'Ingrese token API Snipe-IT (o Enter para solo reporte local)')
  }

  if (-not $ApiToken) {
    W ''
    W 'Sin token: no se subio a Snipe-IT. Reporte local generado.'
  } else {
    Upload-ToSnipe
  }
}
catch {
  W ''
  W ('ERROR: ' + $_.Exception.Message)
  Write-Host ('ERROR: ' + $_.Exception.Message) -ForegroundColor Red
  exit 1
}

W ''
W 'Fin. No se borro ningun dato.'
Write-Host ''
Write-Host "Reporte generado en: $ReportDir" -ForegroundColor Cyan

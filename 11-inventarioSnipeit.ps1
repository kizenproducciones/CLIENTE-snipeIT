<#
  11-inventarioSnipeit.ps1
  Inventario local completo -> Snipe-IT (API) sin romper datos existentes.

  - Recolecta info de hardware/SO/red del equipo local.
  - Si se entrega -SnipeUrl y -SnipeToken: crea/actualiza el activo en Snipe-IT (upsert).
  - Si no se entrega token: solo genera reporte local (JSON/CSV/TXT) en reportes_inventario dentro de la raiz del stack.

  Requiere: PowerShell 5.1+ (Windows). Para subir a Snipe-IT requiere API Token.
  No borra nada en Snipe-IT. Solo crea o actualiza el activo identificado.
#>
[CmdletBinding()]
param(
  [string]$SnipeUrl   = 'http://192.168.0.10',
  [string]$SnipeToken = '',
  [string]$OutDir     = '',
  [switch]$SoloReporte
)

$ErrorActionPreference = 'Stop'
$SnipeUrl = ("" + $SnipeUrl).Trim()
$SnipeToken = ("" + $SnipeToken).Trim()
if (-not $SnipeToken -and $env:SNIPE_TOKEN) { $SnipeToken = ("" + $env:SNIPE_TOKEN).Trim() }
if (-not $OutDir) { $OutDir = Join-Path $PSScriptRoot 'reportes_inventario' }
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
$ts = Get-Date -Format 'yyyyMMdd_HHmmss'
$hostName = $env:COMPUTERNAME
$baseName = "inventario_${hostName}_$ts"
$txt  = Join-Path $OutDir "$baseName.txt"
$json = Join-Path $OutDir "$baseName.json"
$csv  = Join-Path $OutDir "$baseName.csv"

function W([string]$t='') { $t | Out-File -FilePath $txt -Append -Encoding UTF8; Write-Host $t }
function S([string]$t) { W ''; W ('='*78); W $t; W ('='*78) }

function Get-FirstNonEmpty([object[]]$vals) {
  foreach($v in $vals){ if($null -ne $v -and ("" + $v).Trim() -ne ''){ return ("" + $v).Trim() } }
  return ''
}

try {
  S 'INVENTARIO LOCAL - SNIPE-IT'
  W ("Fecha: " + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
  W ("Equipo: $hostName")
  W ("Usuario: $env:USERNAME")
  W ("Dominio: $env:USERDOMAIN")

  # --- Sistema / BIOS ---
  $cs  = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
  $bios= Get-CimInstance Win32_BIOS -ErrorAction SilentlyContinue
  $os  = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
  $cpu = Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue | Select-Object -First 1
  $disks = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3" -ErrorAction SilentlyContinue
  $nics = @()
  $ips  = @()
  try { $nics = Get-NetAdapter -Physical -ErrorAction SilentlyContinue | Where-Object { $_.Status -ne 'Not Present' } } catch {}
  try { $ips  = Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | Where-Object { $_.IPAddress -notlike '127.*' -and $_.IPAddress -notlike '169.254*' } } catch {}
  if (-not $ips -or $ips.Count -eq 0) {
    try { $ips = Get-CimInstance Win32_NetworkAdapterConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.IPEnabled } | ForEach-Object { $_.IPAddress } | Where-Object { $_ -and $_ -notlike '*:*' -and $_ -notlike '127.*' -and $_ -notlike '169.254*' } | ForEach-Object { [PSCustomObject]@{ IPAddress = $_ } } } catch {}
  }

  $manufacturer = Get-FirstNonEmpty @($cs.Manufacturer, $bios.Manufacturer)
  $model        = Get-FirstNonEmpty @($cs.Model)
  $serial       = Get-FirstNonEmpty @($bios.SerialNumber)
  if (-not $serial -or $serial -match '^(To be filled|Default string|None|Not Specified|System Serial Number)$') {
    $serial = Get-FirstNonEmpty @($cs.Name, $hostName)
  }
  $uuid = Get-FirstNonEmpty @((Get-CimInstance Win32_ComputerSystemProduct -ErrorAction SilentlyContinue).UUID)
  $ramGb = if ($cs.TotalPhysicalMemory) { [math]::Round($cs.TotalPhysicalMemory / 1GB, 2) } else { $null }
  $cpuName = Get-FirstNonEmpty @($cpu.Name)
  $osName = Get-FirstNonEmpty @($os.Caption)
  $osVer  = Get-FirstNonEmpty @($os.Version)
  $osBuild= Get-FirstNonEmpty @($os.BuildNumber)
  $osArch = Get-FirstNonEmpty @($os.OSArchitecture)
  function Convert-CimDate($v) {
    if ($null -eq $v -or ("" + $v).Trim() -eq '') { return $null }
    try { if ($v -is [DateTime]) { return $v.ToString('yyyy-MM-dd HH:mm:ss') } } catch {}
    try { return ([Management.ManagementDateTimeConverter]::ToDateTime([string]$v)).ToString('yyyy-MM-dd HH:mm:ss') } catch {}
    return [string]$v
  }
  $lastBoot = Convert-CimDate $os.LastBootUpTime
  $installDate = Convert-CimDate $os.InstallDate

  $ipList = @($ips | ForEach-Object { $_.IPAddress } | Where-Object { $_ } | Select-Object -Unique)
  $macList = @($nics | ForEach-Object { $_.MacAddress } | Where-Object { $_ } | Select-Object -Unique)
  $diskInfo = @($disks | ForEach-Object {
    $sizeGb = [math]::Round($_.Size/1GB,2)
    $freeGb = [math]::Round($_.FreeSpace/1GB,2)
    "{0} {1}GB libres/{2}GB" -f $_.DeviceID, $freeGb, $sizeGb
  })

  $inv = [ordered]@{
    hostname      = $hostName
    serial        = $serial
    uuid          = $uuid
    manufacturer  = $manufacturer
    model         = $model
    os            = $osName
    os_version    = $osVer
    os_build      = $osBuild
    os_arch       = $osArch
    cpu           = $cpuName
    ram_gb        = $ramGb
    disks         = ($diskInfo -join '; ')
    ip_addresses  = ($ipList -join ', ')
    mac_addresses = ($macList -join ', ')
    logged_user   = $env:USERNAME
    domain        = $env:USERDOMAIN
    last_boot     = $lastBoot
    install_date  = $installDate
    collected_at  = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
  }

  S 'DATOS RECOLECTADOS'
  foreach($k in $inv.Keys){ W ("{0,-16}: {1}" -f $k, $inv[$k]) }

  # Guardar reportes locales
  $inv | ConvertTo-Json -Depth 5 | Out-File -FilePath $json -Encoding UTF8
  [PSCustomObject]$inv | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
  W ''
  W "Reporte TXT:  $txt"
  W "Reporte JSON: $json"
  W "Reporte CSV:  $csv"

  if ($SoloReporte -or -not $SnipeToken) {
    S 'MODO REPORTE'
    if (-not $SnipeToken) { W 'No se entrego SnipeToken: no se sube a Snipe-IT (solo reporte local).' }
    W 'Listo. Sin cambios en Snipe-IT.'
    exit 0
  }

  # ================= API Snipe-IT =================
  S 'SUBIDA A SNIPE-IT (API)'
  $base = $SnipeUrl.TrimEnd('/')
  $headers = @{
    'Authorization' = "Bearer $SnipeToken"
    'Accept'        = 'application/json'
    'Content-Type'  = 'application/json'
  }

  function Invoke-Snipe([string]$Method, [string]$Path, $Body=$null) {
    $uri = "$base/api/v1$Path"
    $params = @{ Method=$Method; Uri=$uri; Headers=$headers; UseBasicParsing=$true; TimeoutSec=30 }
    if ($null -ne $Body) { $params.Body = ($Body | ConvertTo-Json -Depth 6) }
    try {
      $r = Invoke-RestMethod @params
      return $r
    } catch {
      $msg = $_.Exception.Message
      $detail = ''
      try {
        $resp = $_.Exception.Response
        if ($resp -and $resp.GetResponseStream) {
          $sr = New-Object IO.StreamReader($resp.GetResponseStream())
          $detail = $sr.ReadToEnd(); $sr.Close()
        }
      } catch {}
      throw "API $Method $Path fallo: $msg $detail"
    }
  }

  function Get-FirstId($resp) {
    if ($null -eq $resp) { return $null }
    if ($resp.rows -and $resp.rows.Count -gt 0) { return $resp.rows[0].id }
    return $null
  }

  # --- Status (usar el primero tipo deployable/pendiente/archived disponible) ---
  $statusId = $null
  $statuses = Invoke-Snipe GET '/statuslabels?limit=50'
  if ($statuses.rows) {
    $ready = $statuses.rows | Where-Object { $_.type_meta -in @('deployed','deployable','pending','undeployable') -or $_.name -match 'Ready|Listo|Deploy' } | Select-Object -First 1
    if (-not $ready) { $ready = $statuses.rows | Select-Object -First 1 }
    if ($ready) { $statusId = $ready.id; W ("Status usado: $($ready.name) (id=$statusId)") }
  }
  if (-not $statusId) { throw 'No se encontro ningun Status Label en Snipe-IT. Cree uno antes (ej: Ready to Deploy).' }

  # --- Manufacturer ---
  $mfgId = $null
  if ($manufacturer) {
    $mfg = Invoke-Snipe GET ("/manufacturers?search=" + [uri]::EscapeDataString($manufacturer) + "&limit=50")
    $mfgId = Get-FirstId $mfg
    if (-not $mfgId) {
      $created = Invoke-Snipe POST '/manufacturers' @{ name = $manufacturer }
      if ($created.payload -and $created.payload.id) { $mfgId = $created.payload.id }
      elseif ($created.id) { $mfgId = $created.id }
      W ("Manufacturer creado: $manufacturer (id=$mfgId)")
    } else { W ("Manufacturer existente: $manufacturer (id=$mfgId)") }
  }

  # --- Category (Computador) ---
  $categoryName = 'Computador'
  $cat = Invoke-Snipe GET ("/categories?search=" + [uri]::EscapeDataString($categoryName) + "&limit=50")
  $catId = $null
  if ($cat.rows) {
    $match = $cat.rows | Where-Object { $_.name -eq $categoryName -and $_.category_type -eq 'asset' } | Select-Object -First 1
    if ($match) { $catId = $match.id }
  }
  if (-not $catId) {
    $created = Invoke-Snipe POST '/categories' @{ name=$categoryName; category_type='asset' }
    if ($created.payload -and $created.payload.id) { $catId = $created.payload.id }
    elseif ($created.id) { $catId = $created.id }
    W ("Categoria creada: $categoryName (id=$catId)")
  } else { W ("Categoria existente: $categoryName (id=$catId)") }

  # --- Model ---
  $modelName = if ($model) { $model } else { 'Modelo desconocido' }
  $mdl = Invoke-Snipe GET ("/models?search=" + [uri]::EscapeDataString($modelName) + "&limit=50")
  $modelId = $null
  if ($mdl.rows) {
    $match = $mdl.rows | Where-Object { $_.name -eq $modelName } | Select-Object -First 1
    if ($match) { $modelId = $match.id }
  }
  if (-not $modelId) {
    $body = @{ name=$modelName; category_id=$catId }
    if ($mfgId) { $body.manufacturer_id = $mfgId }
    $created = Invoke-Snipe POST '/models' $body
    if ($created.payload -and $created.payload.id) { $modelId = $created.payload.id }
    elseif ($created.id) { $modelId = $created.id }
    W ("Modelo creado: $modelName (id=$modelId)")
  } else { W ("Modelo existente: $modelName (id=$modelId)") }

  # --- Buscar activo existente (por serial, luego asset_tag=hostname, luego nombre) ---
  $existingId = $null
  $existingTag = $null
  if ($serial) {
    $bySerial = Invoke-Snipe GET ("/hardware/byserial/" + [uri]::EscapeDataString($serial))
    if ($bySerial.rows -and $bySerial.rows.Count -gt 0) { $existingId = $bySerial.rows[0].id; $existingTag = $bySerial.rows[0].asset_tag }
  }
  if (-not $existingId) {
    $byTag = Invoke-Snipe GET ("/hardware/bytag/" + [uri]::EscapeDataString($hostName))
    if ($byTag -and $byTag.id) { $existingId = $byTag.id; $existingTag = $byTag.asset_tag }
  }
  if (-not $existingId) {
    $byName = Invoke-Snipe GET ("/hardware?search=" + [uri]::EscapeDataString($hostName) + "&limit=50")
    if ($byName.rows) {
      $m = $byName.rows | Where-Object { $_.name -eq $hostName } | Select-Object -First 1
      if ($m) { $existingId = $m.id; $existingTag = $m.asset_tag }
    }
  }

  $notes = @(
    "Inventario automatico ($($inv.collected_at))"
    "Hostname: $hostName"
    "Usuario: $env:USERNAME"
    "Dominio: $env:USERDOMAIN"
    "SO: $osName $osVer ($osArch) build $osBuild"
    "CPU: $cpuName"
    "RAM: ${ramGb} GB"
    "Discos: $($diskInfo -join ' | ')"
    "IPs: $($ipList -join ', ')"
    "MACs: $($macList -join ', ')"
    "UUID: $uuid"
    "Ultimo arranque: $lastBoot"
    "Instalacion SO: $installDate"
  ) -join "`n"

  $payload = @{
    name      = $hostName
    asset_tag = $hostName
    serial    = $serial
    model_id  = $modelId
    status_id = $statusId
    notes     = $notes
  }

  if ($existingId) {
    W "Activo existente encontrado (id=$existingId, tag=$existingTag). Actualizando..."
    # no cambiar asset_tag si ya existe uno distinto
    $payload.Remove('asset_tag')
    $result = Invoke-Snipe PATCH "/hardware/$existingId" $payload
    W ("Resultado: " + ($result.status))
    W ("Mensajes: " + (($result.messages | ConvertTo-Json -Compress -Depth 4)))
    if ($result.status -ne 'success') { throw "Snipe-IT rechazo la actualizacion: $($result.messages | ConvertTo-Json -Compress -Depth 4)" }
  } else {
    W "Activo no existe. Creando..."
    $result = Invoke-Snipe POST '/hardware' $payload
    W ("Resultado: " + ($result.status))
    W ("Mensajes: " + (($result.messages | ConvertTo-Json -Compress -Depth 4)))
    if ($result.payload -and $result.payload.id) { W ("Nuevo activo id: " + $result.payload.id) }
    if ($result.status -ne 'success') { throw "Snipe-IT rechazo la creacion: $($result.messages | ConvertTo-Json -Compress -Depth 4)" }
  }

  S 'FIN'
  W 'Proceso completado. No se borro ningun dato.'
  exit 0

} catch {
  W ''
  W ('[ERROR] ' + $_.Exception.Message)
  W 'No se realizaron borrados. Revise el mensaje y el reporte local.'
  exit 1
}
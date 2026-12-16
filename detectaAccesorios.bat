@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title detectaAccesorios - Inventario de dispositivos conectados
echo.
echo  Ejecutando deteccion de accesorios/dispositivos conectados...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
echo  Fin de la deteccion.
pause
exit /b %RC%

# POWERSHELL_BEGIN
# ============================================================
# detectaAccesorios.bat (bloque PowerShell embebido)
# Detecta dispositivos conectados y los informa en pantalla.
# No modifica Snipe-IT. No genera archivos.
# ============================================================

$ErrorActionPreference = 'SilentlyContinue'
try {
    $raw = $Host.UI.RawUI
    $raw.BackgroundColor = 'Black'
    $raw.ForegroundColor = 'White'
    Clear-Host
} catch {}
$hostName = $env:COMPUTERNAME
$userName = $env:USERNAME
$now = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'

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

function Write-Alert($text) {
    Write-Host ("  [ALERTA] {0}" -f $text) -ForegroundColor Red -BackgroundColor White
}

function Show-TableOrEmpty($items, $emptyMsg) {
    if (-not $items -or @($items).Count -eq 0) {
        Write-Alert $emptyMsg
        return
    }
    @($items) | Format-Table -AutoSize -Wrap
}

Write-Title "DETECCION DE ACCESORIOS / DISPOSITIVOS CONECTADOS"
Write-Host ("  Equipo : {0}" -f $hostName)
Write-Host ("  Usuario: {0}" -f $userName)
Write-Host ("  Fecha  : {0}" -f $now)

# ------------------------------------------------------------
# 1) ALMACENAMIENTO USB (discos externos / pendrives)
# ------------------------------------------------------------
Write-Section "1) Almacenamiento USB (discos externos / pendrives) [Tipo: DiscoUSB]"

$usbDisks = @()
try {
    $disks = Get-Disk | Where-Object { $_.BusType -eq 'USB' }
    foreach ($d in $disks) {
        $parts = Get-Partition -DiskNumber $d.Number -ErrorAction SilentlyContinue |
            Where-Object { $_.DriveLetter } |
            Select-Object -ExpandProperty DriveLetter -Unique
        $vols = @()
        foreach ($dl in $parts) {
            $v = Get-Volume -DriveLetter $dl -ErrorAction SilentlyContinue
            if ($v) {
                $vols += ("{0}: {1} ({2:N1} GB libre / {3:N1} GB)" -f $dl, $v.FileSystemLabel, ($v.SizeRemaining/1GB), ($v.Size/1GB))
            } else {
                $vols += ("{0}:" -f $dl)
            }
        }
        $usbDisks += [PSCustomObject]@{
            Tipo          = 'DiscoUSB'
            Nombre        = $d.FriendlyName
            Serial        = ($d.SerialNumber -replace '\s+', ' ').Trim()
            TamanoGB      = [math]::Round($d.Size/1GB, 2)
            Bus           = $d.BusType
            Particiones   = $d.NumberOfPartitions
            Volumenes     = if ($vols) { ($vols -join ' | ') } else { '(sin volumen/letra)' }
            Estado        = $d.OperationalStatus
            Media         = $d.MediaType
        }
    }
} catch {
    # Fallback WMI
    $wmiDisks = Get-CimInstance Win32_DiskDrive -ErrorAction SilentlyContinue | Where-Object { $_.InterfaceType -eq 'USB' }
    foreach ($d in $wmiDisks) {
        $usbDisks += [PSCustomObject]@{
            Tipo        = 'DiscoUSB'
            Nombre      = $d.Model
            Serial      = ($d.SerialNumber -replace '\s+', ' ').Trim()
            TamanoGB    = if ($d.Size) { [math]::Round($d.Size/1GB, 2) } else { '' }
            Bus         = $d.InterfaceType
            Particiones = $d.Partitions
            Volumenes   = ''
            Estado      = $d.Status
            Media       = $d.MediaType
        }
    }
}
Show-TableOrEmpty $usbDisks "No se detectaron discos/pendrives USB."

# ------------------------------------------------------------
# 2) CELULARES / DISPOSITIVOS PORTATILES (MTP/WPD)
# ------------------------------------------------------------
Write-Section "2) Celulares / dispositivos portatiles (MTP/WPD) [Tipo: Celular/Portatil]"

$portables = @()
try {
    $wpdClasses = @('WPD', 'Image', 'AndroidUsbDeviceClass', 'PortableDevice')
    $wpd = Get-PnpDevice -PresentOnly -ErrorAction SilentlyContinue |
        Where-Object { $_.Class -in $wpdClasses -or $_.FriendlyName -match 'MTP|Portable|Phone|iPhone|Android|Galaxy|Pixel|Xiaomi|HUAWEI|Moto' }
    foreach ($p in $wpd) {
        # Evitar duplicados por InstanceId
        $portables += [PSCustomObject]@{
            Tipo         = 'Celular/Portatil'
            Nombre       = $p.FriendlyName
            Clase        = $p.Class
            Estado       = $p.Status
            Fabricante   = $p.Manufacturer
            InstanceId   = $p.InstanceId
        }
    }
    # Deduplicar por InstanceId
    $portables = $portables | Sort-Object InstanceId -Unique
} catch {}
Show-TableOrEmpty $portables "No se detectaron celulares/dispositivos portatiles MTP/WPD."

# ------------------------------------------------------------
# 3) MOUSE USB/PRESENTES
# ------------------------------------------------------------
Write-Section "3) Mouse detectados [Tipo: Mouse]"

$mice = @()
try {
    $m = Get-PnpDevice -Class Mouse -PresentOnly -ErrorAction SilentlyContinue
    foreach ($d in $m) {
        $mice += [PSCustomObject]@{
            Tipo       = 'Mouse'
            Nombre     = $d.FriendlyName
            Estado     = $d.Status
            Fabricante = $d.Manufacturer
            InstanceId = $d.InstanceId
        }
    }
} catch {}
Show-TableOrEmpty $mice "No se detectaron mouse."

# ------------------------------------------------------------
# 4) TECLADOS USB/PRESENTES
# ------------------------------------------------------------
Write-Section "4) Teclados detectados [Tipo: Teclado]"

$keyboards = @()
try {
    $k = Get-PnpDevice -Class Keyboard -PresentOnly -ErrorAction SilentlyContinue
    foreach ($d in $k) {
        $keyboards += [PSCustomObject]@{
            Tipo       = 'Teclado'
            Nombre     = $d.FriendlyName
            Estado     = $d.Status
            Fabricante = $d.Manufacturer
            InstanceId = $d.InstanceId
        }
    }
} catch {}
Show-TableOrEmpty $keyboards "No se detectaron teclados."

# ------------------------------------------------------------
# 5) IMPRESORAS DETECTADAS
# ------------------------------------------------------------
Write-Section "5) Impresoras detectadas [Tipo: Impresora]"

$printers = @()
try {
    $pr = Get-CimInstance Win32_Printer -ErrorAction SilentlyContinue
    foreach ($p in $pr) {
        $printers += [PSCustomObject]@{
            Tipo        = 'Impresora'
            Nombre      = $p.Name
            Driver      = $p.DriverName
            Puerto      = $p.PortName
            Predeterminada = if ($p.Default) { 'Si' } else { 'No' }
            Estado      = $p.Status
            Local       = if ($p.Local) { 'Si' } else { 'No' }
            Red         = if ($p.Network) { 'Si' } else { 'No' }
        }
    }
} catch {}
Show-TableOrEmpty $printers "No se detectaron impresoras."

# ------------------------------------------------------------
# 6) OTROS DISPOSITIVOS USB PRESENTES (resumen)
# ------------------------------------------------------------
Write-Section "6) Otros dispositivos USB presentes (resumen) [Tipo: OtroUSB]"

$otros = @()
try {
    $knownClasses = @('DiskDrive','WPD','Image','AndroidUsbDeviceClass','PortableDevice','Mouse','Keyboard','Printer','HIDClass','USB','System','Net','Bluetooth','SoftwareDevice','AudioEndpoint','MEDIA','Camera','SmartCardReader','Volume','VolumeSnapshot')
    $usbPnp = Get-PnpDevice -PresentOnly -ErrorAction SilentlyContinue |
        Where-Object { $_.InstanceId -like 'USB\*' -and $_.Class -notin $knownClasses }
    foreach ($d in $usbPnp) {
        $otros += [PSCustomObject]@{
            Tipo       = 'OtroUSB'
            Nombre     = $d.FriendlyName
            Clase      = $d.Class
            Estado     = $d.Status
            Fabricante = $d.Manufacturer
            InstanceId = $d.InstanceId
        }
    }
    $otros = $otros | Sort-Object Clase, Nombre -Unique
} catch {}
Show-TableOrEmpty $otros "No hay otros dispositivos USB sin clasificar."

# ------------------------------------------------------------
# RESUMEN
# ------------------------------------------------------------
Write-Section "RESUMEN"
$total = @($usbDisks).Count + @($portables).Count + @($mice).Count + @($keyboards).Count + @($printers).Count + @($otros).Count
Write-Host ("  Discos USB / externos : {0}" -f @($usbDisks).Count)
Write-Host ("  Celulares / portatiles: {0}" -f @($portables).Count)
Write-Host ("  Mouse                 : {0}" -f @($mice).Count)
Write-Host ("  Teclados              : {0}" -f @($keyboards).Count)
Write-Host ("  Impresoras            : {0}" -f @($printers).Count)
Write-Host ("  Otros USB             : {0}" -f @($otros).Count)
Write-Host ("  -----------------------------")
Write-Host ("  TOTAL detectados      : {0}" -f $total)
Write-Host ''
Write-Host "  Nota: este reporte solo informa en pantalla. No crea archivos ni modifica Snipe-IT." -ForegroundColor DarkGray
Write-Host "  Los celulares pueden aparecer como 'Portatil' (MTP/WPD) o no aparecer si estan en modo solo carga." -ForegroundColor DarkGray
Write-Host "  Los dispositivos internos del equipo (touchpad, teclado integrado) tambien pueden aparecer." -ForegroundColor DarkGray

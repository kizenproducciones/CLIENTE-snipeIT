@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title subirMantencion - Cargar mantenciones en Snipe-IT
echo.
echo  Cargando asistente para subir mantenciones a Snipe-IT...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8; $f='%~f0'; $t=Get-Content -LiteralPath $f -Raw -Encoding UTF8; $m=[regex]::Match($t,'(?s)# POWERSHELL_BEGIN\r?\n(.*)'); if($m.Success){ $global:BATFILE=$f; Invoke-Expression $m.Groups[1].Value } else { Write-Host 'ERROR: No se encontro el bloque PowerShell embebido.' -ForegroundColor Red }"
set "RC=%ERRORLEVEL%"
echo.
pause
exit /b %RC%

# POWERSHELL_BEGIN
$ErrorActionPreference='Stop'; [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $OutputEncoding=[System.Text.Encoding]::UTF8
function WT($t){Write-Host "`n$('='*78)" -ForegroundColor Cyan; Write-Host "  $t" -ForegroundColor White; Write-Host ('='*78) -ForegroundColor Cyan}
function WS($t){Write-Host "`n--- $t ---" -ForegroundColor Yellow}
function OK($t){Write-Host "  [OK] $t" -ForegroundColor Green}
function WR($t){Write-Host "  [AVISO] $t" -ForegroundColor Yellow}
function ER($t){Write-Host "  [ERROR] $t" -ForegroundColor Red}
function IN($t){Write-Host "  $t" -ForegroundColor Gray}
function RTF($p){if(-not $p -or -not (Test-Path -LiteralPath $p)){return $null}; $v=Get-Content -LiteralPath $p -Raw -Encoding UTF8 -ErrorAction SilentlyContinue; if($null -eq $v){return $null}; return $v.Trim()}
function SD(){ if($global:BATFILE){return (Split-Path -Parent $global:BATFILE)}; return (Get-Location).Path }
function NU($u){ if(-not $u){return $null}; $x=$u.Trim(); if(-not $x){return $null}; if($x -notmatch '^https?://'){$x='http://'+$x}; return $x.TrimEnd('/') }
function ISN($M,$U,$H,$B=$null){ $p=@{Method=$M;Uri=$U;Headers=$H;ContentType='application/json; charset=utf-8';UseBasicParsing=$true}; if($null -ne $B){ $j=$B|ConvertTo-Json -Depth 8 -Compress; $p.Body=[System.Text.Encoding]::UTF8.GetBytes($j)}; return Invoke-RestMethod @p }
function GA($base,$h,$ep,$s){ $rows=@(); $u=($base.TrimEnd('/')+$ep+'?limit=500&offset=0'); if($s){$u=$u+'&search='+[uri]::EscapeDataString($s)}; $r=ISN GET $u $h; if($r -and $r.rows){$rows+=@($r.rows)} elseif($r -is [System.Array]){$rows+=@($r)}; return $rows }
function GM($r){ if(-not $r){return 'respuesta vacia'}; if($r.messages){ if($r.messages -is [string]){return $r.messages}; try{return ($r.messages|ConvertTo-Json -Compress -Depth 6)}catch{return [string]$r.messages}}; return 'error desconocido' }
function RR($p){ while($true){ $v=Read-Host $p; if($v -and $v.Trim()){return $v.Trim()}; WR 'Campo obligatorio.' } }
function RO($p){ $v=Read-Host $p; if($v -and $v.Trim()){return $v.Trim()}; return $null }
function FBN($items,$name){ $n=$name.Trim().ToLowerInvariant(); foreach($it in @($items)){ if($it.name -and $it.name.ToString().Trim().ToLowerInvariant() -eq $n){ return $it } }; return $null }

$sd=SD; WT 'SUBIR MANTENCIONES A SNIPE-IT'
IN ("Equipo: $env:COMPUTERNAME  Usuario: $env:USERNAME  Fecha: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
WS 'CONFIGURACION SNIPE-IT'
$def=RTF (Join-Path $sd 'credenciales\snipe_url.txt'); if(-not $def){$def='http://192.168.0.10'}
$uIn=Read-Host "  Ingrese URL de Snipe-IT [Enter = $def]"; if(-not $uIn -or -not $uIn.Trim()){$uIn=$def}; $base=NU $uIn
$tok=RTF (Join-Path $sd 'credenciales\snipe_token.txt'); if($tok){OK 'Token cargado desde credenciales\snipe_token.txt'} else { $tok=(Read-Host '  Ingrese token API de Snipe-IT').Trim() }
if(-not $tok){ER 'Token vacio.'; exit 1}; $h=@{'Authorization'="Bearer $tok";'Accept'='application/json'}
WS 'PRUEBA DE CONEXION'
try{ $me=ISN GET "$base/api/v1/users/me" $h; $mn=$(if($me.name){$me.name}elseif($me.username){$me.username}else{'usuario API'}); OK "Conectado a Snipe-IT como: $mn" } catch { ER "No se pudo conectar: $($_.Exception.Message)"; exit 1 }

$cr=@();$up=@();$sk=@();$fa=@()
while($true){
  WS 'DATOS DE LA MANTENCION'
  IN 'Campos obligatorios: asset (buscar por tag/nombre), titulo, tipo, fecha inicio (YYYY-MM-DD).'
  $assetSearch=RR '  * Asset (asset_tag o nombre a buscar)'
  $assets=@(GA $base $h '/api/v1/hardware' $assetSearch)
  $asset=$null
  foreach($a in @($assets)){ if(([string]$a.asset_tag).ToLower() -eq $assetSearch.ToLower() -or ([string]$a.name).ToLower() -eq $assetSearch.ToLower()){ $asset=$a; break } }
  if(-not $asset -and $assets.Count -gt 0){ $asset=$assets[0] }
  if(-not $asset){ ER "No se encontro activo para '$assetSearch'."; $fa+=$assetSearch; $again=Read-Host '  Cargar otra mantencion? [S/N] (default: N)'; if($again -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){break}else{continue} }
  OK "Activo seleccionado: $($asset.name) (id=$($asset.id), tag=$($asset.asset_tag))"
  $title=RR '  * Titulo de la mantencion'
  $type=RR '  * Tipo (Maintenance/Repair/Upgrade/etc)'
  $startDate=RR '  * Fecha inicio (YYYY-MM-DD)'
  $completionDate=RO '    Fecha fin (YYYY-MM-DD, opcional)'
  $cost=RO '    Costo (opcional)'
  $notes=RO '    Notas (opcional)'
  $supplierName=RO '    Proveedor (nombre, opcional)'
  $supplierId=$null
  if($supplierName){ $sups=@(GA $base $h '/api/v1/suppliers' $supplierName); $sup=FBN $sups $supplierName; if($sup){$supplierId=$sup.id; OK "Proveedor: $($sup.name) (id=$supplierId)"} else { WR "Proveedor no encontrado, se omitira." } }
  $confirm=Read-Host "  Subir mantencion '$title' al activo $($asset.name)? [S/N] (default: N)"
  if($confirm -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ $sk+=$title }
  else {
    try{
      $body=@{asset_id=$asset.id; title=$title; asset_maintenance_type=$type; start_date=$startDate}
      if($completionDate){ $body.completion_date=$completionDate }
      if($cost){ $body.cost=$cost }
      if($notes){ $body.notes=$notes }
      if($supplierId){ $body.supplier_id=$supplierId }
      $r=ISN POST "$base/api/v1/maintenances" $h $body
      if($r.status -eq 'success'){ $nid=$null; if($r.payload){$nid=$r.payload.id}; OK "Mantencion creada: $title$(if($nid){" (id=$nid)"})"; $cr+=$title } else { ER (GM $r); $fa+=$title }
    } catch { ER "Fallo: $($_.Exception.Message)"; $fa+=$title }
  }
  $again=Read-Host '  Cargar otra mantencion? [S/N] (default: N)'; if($again -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ break }
}
WS 'RESUMEN FINAL'; IN "Creados: $($cr.Count)  Omitidos: $($sk.Count)  Fallidos: $($fa.Count)"; OK 'Proceso terminado. No se borro ningun dato.'; if($fa.Count -gt 0){exit 1}else{exit 0}

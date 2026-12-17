@echo off
setlocal EnableExtensions
chcp 65001 >nul 2>&1
color 0F
title subirModelo - Cargar modelos en Snipe-IT
echo.
echo  Cargando asistente para subir modelos a Snipe-IT...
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
function ECAT($base,$h,$name,$type){ $all=@(GA $base $h '/api/v1/categories' $name); $f=FBN $all $name; if($f){ return $f }; $r=ISN POST "$base/api/v1/categories" $h @{name=$name;category_type=$type}; if($r.status -eq 'success' -and $r.payload -and $r.payload.id){ return $r.payload }; $all2=@(GA $base $h '/api/v1/categories' $name); return (FBN $all2 $name) }
function EMFG($base,$h,$name){ $all=@(GA $base $h '/api/v1/manufacturers' $name); $f=FBN $all $name; if($f){ return $f }; $r=ISN POST "$base/api/v1/manufacturers" $h @{name=$name}; if($r.status -eq 'success' -and $r.payload -and $r.payload.id){ return $r.payload }; $all2=@(GA $base $h '/api/v1/manufacturers' $name); return (FBN $all2 $name) }

$sd=SD; WT 'SUBIR MODELOS A SNIPE-IT'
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
  WS 'DATOS DEL MODELO'
  $name=RR '  * Nombre del modelo'
  $categoryName=RR '  * Categoria (nombre)'
  $catType=Read-Host '    Tipo categoria [asset/accessory/consumable/component] (default: asset)'
  if(-not $catType){$catType='asset'}
  $mfgName=RO '    Fabricante (opcional)'
  $modelNumber=RO '    Numero de modelo (opcional)'
  $notes=RO '    Notas (opcional)'
  $cat=$null; try{ $cat=ECAT $base $h $categoryName $catType } catch { ER "No se pudo resolver categoria: $($_.Exception.Message)"; continue }
  if(-not $cat -or -not $cat.id){ ER 'Categoria invalida.'; continue }
  $mfgId=$null; if($mfgName){ try{ $mfg=EMFG $base $h $mfgName; if($mfg){$mfgId=$mfg.id} } catch { WR "Fabricante no resuelto: $($_.Exception.Message)" } }
  $confirm=Read-Host "  Subir modelo '$name'? [S/N] (default: N)"
  if($confirm -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ $sk+=$name }
  else {
    try{
      $all=@(GA $base $h '/api/v1/models' $name); $found=FBN $all $name
      $body=@{name=$name;category_id=$cat.id}; if($mfgId){$body.manufacturer_id=$mfgId}; if($modelNumber){$body.model_number=$modelNumber}; if($notes){$body.notes=$notes}
      if($found){ $cu=Read-Host "  Ya existe (id=$($found.id)). Actualizar? [S/N] (default: N)"; if($cu -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){$sk+=$name} else { $r=ISN PATCH "$base/api/v1/models/$($found.id)" $h $body; if($r.status -eq 'success'){OK "Modelo actualizado: $name"; $up+=$name}else{ER (GM $r); $fa+=$name} } }
      else { $r=ISN POST "$base/api/v1/models" $h $body; if($r.status -eq 'success'){ $nid=$null; if($r.payload){$nid=$r.payload.id}; OK "Modelo creado: $name$(if($nid){" (id=$nid)"})"; $cr+=$name } else { ER (GM $r); $fa+=$name } }
    } catch { ER "Fallo: $($_.Exception.Message)"; $fa+=$name }
  }
  $again=Read-Host '  Cargar otro modelo? [S/N] (default: N)'; if($again -notin @('S','s','SI','Si','si','Y','y','YES','Yes','yes')){ break }
}
WS 'RESUMEN FINAL'; IN "Creados: $($cr.Count)  Actualizados: $($up.Count)  Omitidos: $($sk.Count)  Fallidos: $($fa.Count)"; OK 'Proceso terminado. No se borro ningun dato.'; if($fa.Count -gt 0){exit 1}else{exit 0}

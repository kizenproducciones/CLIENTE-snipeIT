<#
  credenciales-crypto.ps1
  Cifra / descifra la carpeta credenciales del paquete SNIPE-CLIENTE.

  Formato: AES-256-CBC + HMAC-SHA256, clave derivada con PBKDF2-SHA256
  (200000 iteraciones, salt e IV aleatorios). Sin dependencias externas.

  Uso:
    powershell -NoProfile -ExecutionPolicy Bypass -File credenciales-crypto.ps1 -Mode protect   -Dir .\credenciales
    powershell -NoProfile -ExecutionPolicy Bypass -File credenciales-crypto.ps1 -Mode unprotect -Dir .\credenciales

  La clave se pide por consola y no se guarda en ningun archivo.
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory=$true)]
  [ValidateSet('protect','unprotect')]
  [string]$Mode,
  [string]$Dir = (Join-Path $PSScriptRoot 'credenciales')
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null

$MagicText  = 'SNIPECL1'
$Iterations = 200000
$EncName    = 'credenciales.enc'
$KeepName   = 'LEEME.txt'

function Fail([string]$msg, [int]$code = 3) {
  [Console]::Error.WriteLine('[ERROR] ' + $msg)
  exit $code
}

function Read-PasswordPlain([string]$prompt) {
  $sec = Read-Host -AsSecureString $prompt
  $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
  try {
    return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
  } finally {
    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
  }
}

function Test-StrongPassword([string]$p) {
  if ([string]::IsNullOrEmpty($p)) { return 'Clave vacia.' }
  if ($p.Length -lt 12) { return 'La clave debe tener al menos 12 caracteres.' }
  $classes = 0
  if ($p -cmatch '[a-z]') { $classes++ }
  if ($p -cmatch '[A-Z]') { $classes++ }
  if ($p -match '[0-9]')   { $classes++ }
  if ($p -match '[^A-Za-z0-9]') { $classes++ }
  if ($classes -lt 3) { return 'Use al menos 3 de: minusculas, mayusculas, numeros, simbolos.' }
  if ($p -match '^(.)\1+$') { return 'La clave es demasiado repetitiva.' }
  return $null
}

function Get-KeyMaterial([string]$pwd, [byte[]]$salt, [int]$iter) {
  $kdf = [System.Security.Cryptography.Rfc2898DeriveBytes]::new($pwd, $salt, $iter, [System.Security.Cryptography.HashAlgorithmName]::SHA256)
  try {
    return ,$kdf.GetBytes(64)
  } finally {
    $kdf.Dispose()
  }
}

function Test-FixedEquals([byte[]]$a, [byte[]]$b) {
  if ($a.Length -ne $b.Length) { return $false }
  $diff = 0
  for ($i = 0; $i -lt $a.Length; $i++) { $diff = $diff -bor ($a[$i] -bxor $b[$i]) }
  return ($diff -eq 0)
}

function Get-CredentialFiles([string]$rootFull, [string]$encFull, [string]$keepFull) {
  $all = @(Get-ChildItem -LiteralPath $rootFull -Recurse -File -Force -ErrorAction SilentlyContinue)
  $list = @()
  foreach ($f in $all) {
    $full = [System.IO.Path]::GetFullPath($f.FullName)
    if ($full -ieq $encFull) { continue }
    if ($full -ieq $keepFull) { continue }
    if ($f.Name -like '*.tmp') { continue }
    $list += $f
  }
  return $list
}

$dirFull = [System.IO.Path]::GetFullPath($Dir).TrimEnd('\')
if (-not (Test-Path -LiteralPath $dirFull)) {
  if ($Mode -eq 'protect') {
    New-Item -ItemType Directory -Path $dirFull -Force | Out-Null
  } else {
    Fail ("No existe la carpeta: " + $dirFull) 3
  }
}
$encPath = Join-Path $dirFull $EncName

# =====================================================================
# PROTECT: empaqueta archivos en claro en un ZIP y lo cifra
# =====================================================================
if ($Mode -eq 'protect') {
  $files = @(Get-CredentialFiles -rootFull $dirFull -encFull $encPath -keepFull (Join-Path $dirFull $KeepName))
  if ($files.Count -eq 0) {
    if (Test-Path -LiteralPath $encPath) {
      Write-Host '[INFO] No hay credenciales nuevas en claro; se conserva credenciales.enc existente.'
      exit 0
    }
    Write-Host '[INFO] No hay credenciales en la carpeta credenciales (solo LEEME.txt). No se cifra nada.'
    exit 2
  }

  Write-Host ("[INFO] Archivos de credenciales a cifrar: {0}" -f $files.Count)
  foreach ($f in $files) {
    $rel = $f.FullName.Substring($dirFull.Length).TrimStart('\')
    Write-Host ("   - " + $rel)
  }

  $pwd = $null
  for ($try = 0; $try -lt 3; $try++) {
    $cand = Read-PasswordPlain 'Ingrese clave FUERTE para cifrar credenciales (min 12, 3 tipos de caracteres)'
    $err = Test-StrongPassword $cand
    if ($err) { Write-Host ("[ERROR] " + $err); continue }
    $rep = Read-PasswordPlain 'Repita la clave'
    if ($cand -cne $rep) { Write-Host '[ERROR] Las claves no coinciden.'; continue }
    $pwd = $cand
    break
  }
  if (-not $pwd) { Fail 'No se definio una clave valida. Subida cancelada.' 3 }

  # --- ZIP en memoria ---
  $zipMs = New-Object System.IO.MemoryStream
  $zip = New-Object System.IO.Compression.ZipArchive($zipMs, [System.IO.Compression.ZipArchiveMode]::Create, $true)
  try {
    foreach ($f in $files) {
      $rel = $f.FullName.Substring($dirFull.Length).TrimStart('\').Replace('\','/')
      $entry = $zip.CreateEntry($rel, [System.IO.Compression.CompressionLevel]::Optimal)
      $es = $entry.Open()
      try {
        $fs = [System.IO.File]::OpenRead($f.FullName)
        try { $fs.CopyTo($es) } finally { $fs.Dispose() }
      } finally { $es.Dispose() }
    }
  } finally { $zip.Dispose() }
  $plainZip = $zipMs.ToArray()
  $zipMs.Dispose()

  # --- Cifrado AES-256-CBC + HMAC-SHA256 ---
  $salt = New-Object byte[] 16
  $iv   = New-Object byte[] 16
  $rng  = New-Object System.Security.Cryptography.RNGCryptoServiceProvider
  $rng.GetBytes($salt); $rng.GetBytes($iv); $rng.Dispose()

  $keys = Get-KeyMaterial $pwd $salt $Iterations
  $encKey = New-Object byte[] 32
  $macKey = New-Object byte[] 32
  [Array]::Copy($keys, 0,  $encKey, 0, 32)
  [Array]::Copy($keys, 32, $macKey, 0, 32)

  $aes = [System.Security.Cryptography.Aes]::Create()
  $aes.Mode = [System.Security.Cryptography.CipherMode]::CBC
  $aes.Padding = [System.Security.Cryptography.PaddingMode]::PKCS7
  $aes.KeySize = 256
  $aes.Key = $encKey
  $aes.IV = $iv
  $enc = $aes.CreateEncryptor()
  $cipher = $enc.TransformFinalBlock($plainZip, 0, $plainZip.Length)
  $enc.Dispose(); $aes.Dispose()

  $magic = [System.Text.Encoding]::ASCII.GetBytes($MagicText)
  $out = New-Object System.IO.MemoryStream
  $bw = New-Object System.IO.BinaryWriter($out)
  $bw.Write($magic)
  $bw.Write([int]$Iterations)
  $bw.Write($salt)
  $bw.Write($iv)
  $bw.Write($cipher)
  $bw.Flush()
  $authData = $out.ToArray()

  $hmacAlg = New-Object System.Security.Cryptography.HMACSHA256 -ArgumentList (,$macKey)
  $mac = $hmacAlg.ComputeHash($authData)
  $hmacAlg.Dispose()

  $bw.Write($mac)
  $bw.Flush()
  $final = $out.ToArray()
  $bw.Dispose(); $out.Dispose()

  $tmpEnc = $encPath + '.tmp'
  [System.IO.File]::WriteAllBytes($tmpEnc, $final)
  Move-Item -LiteralPath $tmpEnc -Destination $encPath -Force

  [Array]::Clear($plainZip, 0, $plainZip.Length)
  [Array]::Clear($cipher, 0, $cipher.Length)
  [Array]::Clear($keys, 0, $keys.Length)
  [Array]::Clear($encKey, 0, $encKey.Length)
  [Array]::Clear($macKey, 0, $macKey.Length)

  Write-Host ("[OK] Credenciales cifradas en: {0} ({1} bytes)" -f $encPath, $final.Length)
  Write-Host '[INFO] Los archivos en claro NO se suben a GitHub (quedan solo en este equipo).'
  exit 0
}

# =====================================================================
# UNPROTECT: verifica HMAC, descifra y extrae
# =====================================================================
if ($Mode -eq 'unprotect') {
  if (-not (Test-Path -LiteralPath $encPath)) {
    Fail ("No existe el archivo cifrado: " + $encPath) 3
  }
  $all = [System.IO.File]::ReadAllBytes($encPath)
  if ($all.Length -lt (8 + 4 + 16 + 16 + 32 + 16)) {
    Fail 'Archivo de credenciales cifrado invalido o incompleto.' 3
  }

  $magicExpected = [System.Text.Encoding]::ASCII.GetBytes($MagicText)
  for ($i = 0; $i -lt 8; $i++) {
    if ($all[$i] -ne $magicExpected[$i]) { Fail 'Formato de archivo no reconocido.' 3 }
  }
  $iter = [BitConverter]::ToInt32($all, 8)
  if ($iter -lt 10000 -or $iter -gt 2000000) { Fail 'Iteraciones invalidas en el archivo.' 3 }

  $salt = New-Object byte[] 16
  $iv   = New-Object byte[] 16
  [Array]::Copy($all, 12, $salt, 0, 16)
  [Array]::Copy($all, 28, $iv,   0, 16)

  $macOffset = $all.Length - 32
  $cipherLen = $macOffset - 44
  if ($cipherLen -le 0) { Fail 'Archivo cifrado invalido.' 3 }

  $cipher = New-Object byte[] $cipherLen
  [Array]::Copy($all, 44, $cipher, 0, $cipherLen)
  $macStored = New-Object byte[] 32
  [Array]::Copy($all, $macOffset, $macStored, 0, 32)
  $authData = New-Object byte[] $macOffset
  [Array]::Copy($all, 0, $authData, 0, $macOffset)

  $pwd = Read-PasswordPlain 'Ingrese la clave de las credenciales'
  if ([string]::IsNullOrEmpty($pwd)) { Fail 'Clave vacia.' 3 }

  $keys = Get-KeyMaterial $pwd $salt $iter
  $encKey = New-Object byte[] 32
  $macKey = New-Object byte[] 32
  [Array]::Copy($keys, 0,  $encKey, 0, 32)
  [Array]::Copy($keys, 32, $macKey, 0, 32)

  $hmacAlg = New-Object System.Security.Cryptography.HMACSHA256 -ArgumentList (,$macKey)
  $macCalc = $hmacAlg.ComputeHash($authData)
  $hmacAlg.Dispose()
  if (-not (Test-FixedEquals $macCalc $macStored)) {
    Fail 'Clave incorrecta o archivo de credenciales alterado/corrupto.' 3
  }

  $aes = [System.Security.Cryptography.Aes]::Create()
  $aes.Mode = [System.Security.Cryptography.CipherMode]::CBC
  $aes.Padding = [System.Security.Cryptography.PaddingMode]::PKCS7
  $aes.KeySize = 256
  $aes.Key = $encKey
  $aes.IV = $iv
  $dec = $aes.CreateDecryptor()
  try {
    $plain = $dec.TransformFinalBlock($cipher, 0, $cipher.Length)
  } catch {
    Fail 'No se pudo descifrar el contenido (clave incorrecta o archivo danado).' 3
  } finally {
    $dec.Dispose(); $aes.Dispose()
  }

  $zms = New-Object System.IO.MemoryStream -ArgumentList (,$plain)
  $zip = New-Object System.IO.Compression.ZipArchive($zms, [System.IO.Compression.ZipArchiveMode]::Read, $true)
  $dirPrefix = $dirFull.TrimEnd('\') + '\'
  $extracted = @()
  try {
    foreach ($entry in $zip.Entries) {
      if ($entry.FullName.EndsWith('/')) { continue }
      $rel = $entry.FullName.Replace('/', '\')
      $target = [System.IO.Path]::GetFullPath((Join-Path $dirFull $rel))
      if (-not $target.StartsWith($dirPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        Fail 'Entrada sospechosa en el archivo cifrado.' 3
      }
      $parent = [System.IO.Path]::GetDirectoryName($target)
      if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
      }
      $es = $entry.Open()
      $fs = [System.IO.File]::Create($target)
      try { $es.CopyTo($fs) } finally { $fs.Dispose(); $es.Dispose() }
      $extracted += $rel
    }
  } finally {
    $zip.Dispose(); $zms.Dispose()
  }

  [Array]::Clear($plain, 0, $plain.Length)
  [Array]::Clear($cipher, 0, $cipher.Length)
  [Array]::Clear($keys, 0, $keys.Length)
  [Array]::Clear($encKey, 0, $encKey.Length)
  [Array]::Clear($macKey, 0, $macKey.Length)

  if ($extracted.Count -eq 0) {
    Write-Host '[INFO] El archivo cifrado no contenia archivos.'
  } else {
    Write-Host ("[OK] Credenciales extraidas en: {0}" -f $dirFull)
    foreach ($rel in $extracted) { Write-Host ("   - " + $rel) }
  }
  exit 0
}

<#
  Organizador de Imagens e Videos  -  versao 3.0
  Windows 10 / 11  (Windows PowerShell 5.1)

  - Organiza fotografias, videos e ficheiros .THM por ANO\MM - NomeDoMes
  - Renomeia para AAAAMMDD.extensao (com sufixos " (1)", " (2)" se necessario)
  - Nunca apaga nem substitui ficheiros; duplicados exatos (SHA-256) vao para Duplicados_Exatos
  - Trabalha apenas dentro da pasta escolhida
  - O trabalho pesado corre num Runspace em segundo plano (a janela nunca bloqueia)

  Ficheiro guardado em UTF-8 com BOM (necessario para os acentos no Windows PowerShell 5.1).
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# ======================================================================================
#  MOTOR (corre dentro de um Runspace; tambem pode ser testado sem interface)
# ======================================================================================
$CoreCode = @'
#CORE-BEGIN
function Invoke-Organizador {
 param(
  $Sync,
  [string]$RootPath,
  [bool]$DryRun,
  [string]$ExifToolPath,
  [bool]$RemoveEmpty,
  [string]$ReportDir,
  [bool]$ReevaluateYears = $false
 )
 $ErrorActionPreference = 'Stop'
 $sep  = [IO.Path]::DirectorySeparatorChar
 $ic   = [StringComparer]::OrdinalIgnoreCase
 $inv  = [Globalization.CultureInfo]::InvariantCulture
 $cedil = [string][char]0x00E7

 $allLog = New-Object 'System.Collections.Generic.List[string]'
 function Write-Log([string]$msg) {
  $line = ('{0} {1}' -f (Get-Date -Format 'HH:mm:ss'), $msg)
  $allLog.Add($line)
  $Sync.Log.Enqueue($line)
 }
 function Add-Count([string]$key, [int]$n) { $Sync[$key] = [int]$Sync[$key] + $n }

 # ---------- constantes ----------
 $MonthNames = @('Janeiro','Fevereiro',"Mar${cedil}o",'Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro')
 $MinYear = 1970
 $MaxYear = (Get-Date).Year + 1
 $MaxDate = (Get-Date).Date.AddDays(2)
 $DupFolderName = 'Duplicados_Exatos'
 $VideoExt = @('.mp4','.mov','.avi','.mkv','.m4v','.3gp','.3g2','.mts','.m2ts','.wmv','.mpg','.mpeg','.webm','.flv')
 $ImageExt = @('.jpg','.jpeg','.jfif','.png','.gif','.bmp','.webp','.heic','.heif','.tif','.tiff','.dng','.raw','.arw','.cr2','.cr3','.nef','.nrw','.orf','.rw2')
 $MediaExt = [Collections.Generic.HashSet[string]]::new($ic)
 foreach ($e in ($VideoExt + $ImageExt + @('.thm'))) { [void]$MediaExt.Add($e) }
 $VideoSet = [Collections.Generic.HashSet[string]]::new($ic)
 foreach ($e in $VideoExt) { [void]$VideoSet.Add($e) }

 # ---------- validacao de datas ----------
 function Test-ValidDate([int]$y, [int]$m, [int]$d) {
  if ($y -lt $MinYear -or $y -gt $MaxYear) { return $false }
  if ($m -lt 1 -or $m -gt 12) { return $false }
  if ($d -lt 1 -or $d -gt [DateTime]::DaysInMonth($y, $m)) { return $false }
  if ($y -eq 1970 -and $m -eq 1 -and $d -eq 1) { return $false }   # zero do Unix
  if ([datetime]::new($y, $m, $d) -gt $MaxDate) { return $false }  # datas futuras
  return $true
 }
 function ConvertTo-ValidDate($v) {
  if ($null -eq $v) { return $null }
  $s = ([string]$v).Trim()
  $mt = [regex]::Match($s, '^(\d{4})[:\-/\.](\d{2})[:\-/\.](\d{2})(?!\d)')
  if (-not $mt.Success) { return $null }
  $y = [int]$mt.Groups[1].Value; $mo = [int]$mt.Groups[2].Value; $d = [int]$mt.Groups[3].Value
  if (Test-ValidDate $y $mo $d) { return [datetime]::new($y, $mo, $d) }
  return $null
 }
 $NamePatterns = @(
  '(?<!\d)(?<y>(?:19|20)\d{2})(?<m>0[1-9]|1[0-2])(?<d>0[1-9]|[12]\d|3[01])(?:(?:[01]\d|2[0-3])[0-5]\d[0-5]\d)?(?!\d)',
  '(?<!\d)(?<y>(?:19|20)\d{2})(?<s>[-_.])(?<m>0?[1-9]|1[0-2])\k<s>(?<d>0?[1-9]|[12]\d|3[01])(?!\d)',
  '(?<!\d)(?<d>0?[1-9]|[12]\d|3[01])(?<s>[-_.])(?<m>0?[1-9]|1[0-2])\k<s>(?<y>(?:19|20)\d{2})(?!\d)'
 )
 function Get-DateFromName([string]$baseName) {
  foreach ($p in $NamePatterns) {
   foreach ($mt in [regex]::Matches($baseName, $p)) {
    $y = [int]$mt.Groups['y'].Value; $mo = [int]$mt.Groups['m'].Value; $d = [int]$mt.Groups['d'].Value
    if (Test-ValidDate $y $mo $d) { return [datetime]::new($y, $mo, $d) }
   }
  }
  return $null
 }

 # ---------- nomes de pastas ----------
 function Get-MonthFolderName([int]$m) { return ('{0:D2} - {1}' -f $m, $MonthNames[$m - 1]) }
 function Test-YearFolderName([string]$n) {
  if ($n -notmatch '^\d{4}$') { return $false }
  $y = [int]$n
  return ($y -ge $MinYear -and $y -le $MaxYear)
 }
 # devolve o numero do mes (1-12) se o nome for "06", "6", "06 - junho", "06_Junho", ... ; 0 caso contrario
 function Get-MonthOfFolderName([string]$name) {
  $mt = [regex]::Match($name, '^\s*0?(?<m>1[0-2]|[1-9])\s*(?:[-_.]+\s*(?<n>.+?))?\s*$')
  if (-not $mt.Success) { return 0 }
  $m = [int]$mt.Groups['m'].Value
  $n = $mt.Groups['n'].Value
  if ($n.Length -eq 0) { return $m }
  $norm = $n.Trim().ToLowerInvariant().Replace($cedil, 'c')
  $want = $MonthNames[$m - 1].ToLowerInvariant().Replace($cedil, 'c')
  if ($norm -eq $want) { return $m }
  return 0
 }

 # ---------- seguranca de caminhos ----------
 $root = [IO.Path]::GetFullPath($RootPath).TrimEnd($sep)
 if ([IO.Path]::GetPathRoot($root).TrimEnd($sep) -eq $root) { throw 'Escolhe uma pasta dentro do disco, nao a raiz do disco.' }
 if (-not [IO.Directory]::Exists($root)) { throw 'A pasta escolhida nao existe.' }
 $rootPrefix = $root + $sep
 $dupDir = [IO.Path]::Combine($root, $DupFolderName)

 function Test-InRoot([string]$p) {
  return ([IO.Path]::GetFullPath($p)).StartsWith($rootPrefix, [StringComparison]::OrdinalIgnoreCase)
 }
 function Get-Rel([string]$p) {
  if ($p.StartsWith($rootPrefix, [StringComparison]::OrdinalIgnoreCase)) { return $p.Substring($rootPrefix.Length) }
  return $p
 }
 function Test-Exists([string]$p) { return ([IO.File]::Exists($p) -or [IO.Directory]::Exists($p)) }

 function Move-FileSafe([string]$src, [string]$dst) {
  if (-not (Test-InRoot $src)) { throw "Origem fora da pasta selecionada: $src" }
  if (-not (Test-InRoot $dst)) { throw "Destino fora da pasta selecionada: $dst" }
  if (-not [IO.File]::Exists($src)) { throw "Origem nao existe: $src" }
  if (Test-Exists $dst) { throw "O destino ja existe (nao e substituido): $dst" }
  $dd = [IO.Path]::GetDirectoryName($dst)
  if (-not [IO.Directory]::Exists($dd)) { [void][IO.Directory]::CreateDirectory($dd) }
  [IO.File]::Move($src, $dst)          # nunca substitui ficheiros existentes
 }

 # ---------- hash SHA-256 ----------
 $hashCache = @{}
 function Get-HashCached([string]$path) {
  if ($hashCache.ContainsKey($path)) { return $hashCache[$path] }
  $h = $null
  $sha = [Security.Cryptography.SHA256]::Create()
  $fs = $null
  try {
   $fs = [IO.File]::Open($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
   $buf = New-Object byte[] (4MB)
   while (($n = $fs.Read($buf, 0, $buf.Length)) -gt 0) {
    if ($Sync.Cancel) { return $null }
    [void]$sha.TransformBlock($buf, 0, $n, $null, 0)
   }
   [void]$sha.TransformFinalBlock($buf, 0, 0)
   $h = [BitConverter]::ToString($sha.Hash).Replace('-', '')
  } catch { $h = $null }
  finally { if ($fs) { $fs.Dispose() }; $sha.Dispose() }
  if ($h) { $hashCache[$path] = $h }
  return $h
 }

 # ---------- nomes livres (nunca substituir) ----------
 function Find-FreeBase([string]$dir, [string]$base, [string[]]$exts, $occupied) {
  for ($n = 0; $n -lt 100000; $n++) {
   if ($n -eq 0) { $b = $base } else { $b = "$base ($n)" }
   $free = $true
   foreach ($e in $exts) {
    $nm = $b + $e
    if ($occupied.Contains($nm) -or (Test-Exists ([IO.Path]::Combine($dir, $nm)))) { $free = $false; break }
   }
   if ($free) { return $b }
  }
  throw 'Nao foi possivel encontrar um nome livre.'
 }
 $dupOcc = [Collections.Generic.HashSet[string]]::new($ic)
 if ([IO.Directory]::Exists($dupDir)) { foreach ($x in (New-Object IO.DirectoryInfo $dupDir).EnumerateFileSystemInfos()) { [void]$dupOcc.Add($x.Name) } }

 # ---------- pastas de meses (ocupacao e reparacao) ----------
 $occ = @{}
 function Get-MonthVariantDirs([string]$yearDir, [int]$m) {
  $res = New-Object System.Collections.ArrayList
  if ([IO.Directory]::Exists($yearDir)) {
   foreach ($sub in (New-Object IO.DirectoryInfo $yearDir).EnumerateDirectories()) {
    if (($sub.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) { continue }
    if ((Get-MonthOfFolderName $sub.Name) -eq $m) { [void]$res.Add($sub) }
   }
  }
  return ,$res
 }
 function Get-Occupied([string]$yearDir, [int]$m) {
  $key = "$yearDir|$m"
  if (-not $occ.ContainsKey($key)) {
   $set = [Collections.Generic.HashSet[string]]::new($ic)
   foreach ($v in (Get-MonthVariantDirs $yearDir $m)) {
    foreach ($f in $v.EnumerateFiles()) { [void]$set.Add($f.Name) }
   }
   $occ[$key] = $set
  }
  return ,$occ[$key]
 }

 function Get-UniqueName([string]$dir, [string]$name) {
  if (-not (Test-Exists ([IO.Path]::Combine($dir, $name)))) { return $name }
  $b = [IO.Path]::GetFileNameWithoutExtension($name); $e = [IO.Path]::GetExtension($name)
  for ($n = 1; $n -lt 100000; $n++) {
   $c = "$b ($n)$e"
   if (-not (Test-Exists ([IO.Path]::Combine($dir, $c)))) { return $c }
  }
  throw 'Nao foi possivel encontrar um nome livre.'
 }

 function Merge-LegacyFolder($old, [string]$canonPath) {
  $moved = 0
  foreach ($entry in $old.GetFileSystemInfos()) {
   try {
    if ($Sync.Cancel) { break }
    if ($entry -is [IO.DirectoryInfo]) {
     $nm = Get-UniqueName $canonPath $entry.Name
     [IO.Directory]::Move($entry.FullName, [IO.Path]::Combine($canonPath, $nm)); $moved++
    } else {
     $dest = [IO.Path]::Combine($canonPath, $entry.Name)
     if ([IO.File]::Exists($dest)) {
      $same = $false
      $other = New-Object IO.FileInfo $dest
      if ($other.Length -eq $entry.Length) {
       $h1 = Get-HashCached $entry.FullName; $h2 = Get-HashCached $dest
       if ($h1 -and $h1 -eq $h2) { $same = $true }
      }
      if ($same) {
       $base = [IO.Path]::GetFileNameWithoutExtension($entry.Name); $ext = [IO.Path]::GetExtension($entry.Name)
       $b = Find-FreeBase $dupDir $base @($ext) $dupOcc
       Move-FileSafe $entry.FullName ([IO.Path]::Combine($dupDir, $b + $ext))
       [void]$dupOcc.Add($b + $ext); Add-Count 'Dups' 1
       Write-Log ("DUPLICADO EXATO (pasta antiga de mes): " + (Get-Rel $entry.FullName) + "  ->  " + $DupFolderName)
       continue
      }
      $nm = Get-UniqueName $canonPath $entry.Name
      Move-FileSafe $entry.FullName ([IO.Path]::Combine($canonPath, $nm)); $moved++
     } else {
      Move-FileSafe $entry.FullName $dest; $moved++
     }
    }
   } catch {
    Add-Count 'Errors' 1
    Write-Log ("ERRO ao integrar '" + (Get-Rel $entry.FullName) + "': " + $_.Exception.Message)
   }
  }
  try {
   if ($old.GetFileSystemInfos().Count -eq 0) { [IO.Directory]::Delete($old.FullName, $false) }
   else { Write-Log ("AVISO: a pasta antiga '" + (Get-Rel $old.FullName) + "' nao ficou vazia e foi mantida.") }
  } catch { Write-Log ("AVISO: nao foi possivel remover a pasta antiga vazia '" + (Get-Rel $old.FullName) + "'.") }
  return $moved
 }

 function Repair-MonthFolders([string]$yearDir) {
  $byMonth = @{}
  foreach ($sub in (New-Object IO.DirectoryInfo $yearDir).EnumerateDirectories()) {
   if (($sub.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) { continue }
   $m = Get-MonthOfFolderName $sub.Name
   if ($m -gt 0) {
    if (-not $byMonth.ContainsKey($m)) { $byMonth[$m] = New-Object System.Collections.ArrayList }
    [void]$byMonth[$m].Add($sub)
   }
  }
  foreach ($m in ($byMonth.Keys | Sort-Object)) {
   try {
    $canon = Get-MonthFolderName $m
    $canonPath = [IO.Path]::Combine($yearDir, $canon)
    $list = @($byMonth[$m])
    $exact = @($list | Where-Object { $_.Name -ceq $canon })
    if ($exact.Count -gt 0) {
     $rest = @($list | Where-Object { $_.Name -cne $canon })
    } else {
     $caseOnly = @($list | Where-Object { $_.Name -ieq $canon })
     if ($caseOnly.Count -gt 0) { $first = $caseOnly[0] } else { $first = $list[0] }
     $rest = @($list | Where-Object { $_.FullName -ne $first.FullName })
     $label = (Get-Rel $first.FullName)
     if ($DryRun) {
      Write-Log "[SIMULACAO] Pasta '$label' seria renomeada para '$canon'."
     } else {
      if ($caseOnly.Count -gt 0) {
       $tmp = [IO.Path]::Combine($yearDir, '__tmp_' + [guid]::NewGuid().ToString('N'))
       [IO.Directory]::Move($first.FullName, $tmp); [IO.Directory]::Move($tmp, $canonPath)
      } else {
       [IO.Directory]::Move($first.FullName, $canonPath)
      }
      Write-Log "PASTA CORRIGIDA: '$label'  ->  '$canon'"
     }
     Add-Count 'FoldersFixed' 1
    }
    foreach ($old in $rest) {
     $label = Get-Rel $old.FullName
     if ($DryRun) {
      $cnt = $old.GetFileSystemInfos().Count
      Write-Log "[SIMULACAO] Seriam integrados $cnt item(ns) de '$label' em '$canon' (sem substituir nada)."
     } else {
      $n = Merge-LegacyFolder $old $canonPath
      Write-Log "PASTA ANTIGA INTEGRADA: '$label'  ->  '$canon'  ($n item(ns) movido(s))"
     }
     Add-Count 'FoldersFixed' 1
    }
   } catch {
    Add-Count 'Errors' 1
    Write-Log ("ERRO ao corrigir pastas do mes " + $m + " em '" + (Get-Rel $yearDir) + "': " + $_.Exception.Message)
   }
  }
 }

 # ---------- enumeracao ----------
 function Get-MediaFiles([string]$start, $skipTopNames) {
  $result = New-Object 'System.Collections.Generic.List[IO.FileInfo]'
  $stack = New-Object 'System.Collections.Generic.Stack[string]'
  $stack.Push($start)
  while ($stack.Count -gt 0) {
   if ($Sync.Cancel) { break }
   $d = $stack.Pop()
   try {
    $di = New-Object IO.DirectoryInfo $d
    foreach ($f in $di.EnumerateFiles()) {
     if ($f.Name.StartsWith('._')) { continue }
     if ($MediaExt.Contains($f.Extension)) { $result.Add($f) }
    }
    $isTop = [string]::Equals($d, $start, [StringComparison]::OrdinalIgnoreCase)
    foreach ($s in $di.EnumerateDirectories()) {
     if (($s.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) { continue }
     if ($s.Name -eq '$RECYCLE.BIN' -or $s.Name -eq 'System Volume Information') { continue }
     if ($isTop -and $skipTopNames -and $skipTopNames.Contains($s.Name)) { continue }
     $stack.Push($s.FullName)
    }
   } catch {
    Add-Count 'Errors' 1
    Write-Log ("AVISO: nao foi possivel ler a pasta '" + (Get-Rel $d) + "': " + $_.Exception.Message)
   }
  }
  return ,$result
 }

 # ---------- ExifTool ----------
 $meta = @{}
 $script:exifWarned = $false
 function Read-ExifBatch($batch) {
  $argFile = [IO.Path]::Combine([IO.Path]::GetTempPath(), 'organizador_args_' + [guid]::NewGuid().ToString('N') + '.txt')
  $lines = New-Object 'System.Collections.Generic.List[string]'
  foreach ($x in $batch) { $lines.Add($x.FullName) }
  [IO.File]::WriteAllLines($argFile, $lines, (New-Object Text.UTF8Encoding($false)))
  try {
   $psi = New-Object Diagnostics.ProcessStartInfo
   $psi.FileName = $ExifToolPath
   $psi.Arguments = '-json -charset utf8 -charset filename=utf8 -api QuickTimeUTC=1 -DateTimeOriginal -CreationDate -DateCreated -CreateDate -MediaCreateDate -TrackCreateDate -@ "' + $argFile + '"'
   $psi.UseShellExecute = $false
   $psi.CreateNoWindow = $true
   $psi.RedirectStandardOutput = $true
   $psi.RedirectStandardError = $true
   $psi.StandardOutputEncoding = [Text.Encoding]::UTF8
   $p = [Diagnostics.Process]::Start($psi)
   $errTask = $p.StandardError.ReadToEndAsync()
   $out = $p.StandardOutput.ReadToEnd()
   $p.WaitForExit()
   if ([string]::IsNullOrWhiteSpace($out)) { return }
   $json = $out | ConvertFrom-Json
   foreach ($r in @($json)) {
    $sf = [string]$r.SourceFile
    if ([string]::IsNullOrEmpty($sf)) { continue }
    $full = [IO.Path]::GetFullPath($sf.Replace('/', [string]$sep))
    foreach ($tag in @('DateTimeOriginal','CreationDate','DateCreated','CreateDate','MediaCreateDate','TrackCreateDate')) {
     $dt = ConvertTo-ValidDate $r.$tag
     if ($dt) { $meta[$full] = $dt; break }
    }
   }
  } catch {
   if (-not $script:exifWarned) { $script:exifWarned = $true; Write-Log ("AVISO: falha ao ler metadados com o ExifTool (" + $_.Exception.Message + "). Serao usadas as datas dos nomes.") }
  } finally {
   try { [IO.File]::Delete($argFile) } catch {}
  }
 }

 # ---------- processamento de uma unidade (ficheiro + THM associado) ----------
 $seen = @{}
 $orgSizes = @{}
 $lenCount = @{}
 $undatedList = New-Object 'System.Collections.Generic.List[string]'
 $dupList = New-Object 'System.Collections.Generic.List[string]'
 $sourceDirs = [Collections.Generic.HashSet[string]]::new($ic)
 $prefix = ''
 if ($DryRun) { $prefix = '[SIMULACAO] ' }

# 1) metadados  2) nome do ficheiro  3) metadados do THM (nunca a data de modificacao)
 function Resolve-Unit($u) {
  $f = $u.Main; $t = $u.Thm
  $baseName = [IO.Path]::GetFileNameWithoutExtension($f.Name)
  $dt = $null; $origem = ''
  if ($meta.ContainsKey($f.FullName)) { $dt = $meta[$f.FullName]; $origem = 'metadados' }
  if (-not $dt) { $dt = Get-DateFromName $baseName; if ($dt) { $origem = 'nome do ficheiro' } }
  if (-not $dt -and $t -and $meta.ContainsKey($t.FullName)) { $dt = $meta[$t.FullName]; $origem = 'metadados do THM' }
  # ja esta na pasta certa? (ANO\MM - ... com o mes e ano da data)
  $inPlace = $false
  if ($dt) {
   $par = $f.Directory.Parent
   if ($par) {
    $wantYear = [IO.Path]::Combine($root, $dt.Year.ToString('0000', $inv))
    if ([string]::Equals($par.FullName.TrimEnd($sep), $wantYear, [StringComparison]::OrdinalIgnoreCase) -and (Get-MonthOfFolderName $f.Directory.Name) -eq $dt.Month) { $inPlace = $true }
   }
  }
  Add-Member -InputObject $u -NotePropertyName Dt -NotePropertyValue $dt -Force
  Add-Member -InputObject $u -NotePropertyName Origem -NotePropertyValue $origem -Force
  Add-Member -InputObject $u -NotePropertyName InPlace -NotePropertyValue $inPlace -Force
 }

 function Invoke-Unit($u) {
  $f = $u.Main; $t = $u.Thm
  $count = 1; if ($t) { $count = 2 }
  $baseName = [IO.Path]::GetFileNameWithoutExtension($f.Name)
  $dt = $u.Dt; $origem = $u.Origem
  if (-not $dt) {
   Add-Count 'Undated' $count
   [void]$undatedList.Add($f.FullName)
   if ($t) { [void]$undatedList.Add($t.FullName) }
   Write-Log ("SEM DATA VALIDA (fica no local): " + (Get-Rel $f.FullName))
   return
  }

  # duplicados exatos (SHA-256, so quando ha ficheiros com o mesmo tamanho)
  $isDup = $false; $orig = ''; $h = $null
  $lenKey = [string]$f.Length
  if ($f.Length -gt 0 -and ($lenCount[$lenKey] -gt 1 -or $orgSizes.ContainsKey($lenKey))) {
   $h = Get-HashCached $f.FullName
   if (-not $h) {
    if ($Sync.Cancel) { return }
    throw 'Nao foi possivel calcular o SHA-256 (ficheiro ilegivel); foi mantido no local.'
   }
   if ($seen.ContainsKey($h)) { $isDup = $true; $orig = $seen[$h] }
   elseif ($orgSizes.ContainsKey($lenKey)) {
    foreach ($p in $orgSizes[$lenKey]) {
     if ($Sync.Cancel) { return }
     if ((Get-HashCached $p) -eq $h) { $isDup = $true; $orig = $p; break }
    }
   }
  }

  if ($isDup) {
   $mainExt = $f.Extension
   $exts = @($mainExt); if ($t) { $exts += $t.Extension }
   $b = Find-FreeBase $dupDir $baseName $exts $dupOcc
   $destMain = [IO.Path]::Combine($dupDir, $b + $mainExt)
   if (-not $DryRun) {
    Move-FileSafe $f.FullName $destMain
    if ($t) { Move-FileSafe $t.FullName ([IO.Path]::Combine($dupDir, $b + $t.Extension)) }
   }
   foreach ($e in $exts) { [void]$dupOcc.Add($b + $e) }
   [void]$sourceDirs.Add($f.DirectoryName)
   Add-Count 'Dups' 1
   Write-Log ($prefix + "DUPLICADO EXATO: " + (Get-Rel $f.FullName) + "  ->  " + $DupFolderName + $sep + $b + $mainExt + "  (igual a " + (Get-Rel $orig) + ")")
   [void]$dupList.Add((Get-Rel $f.FullName) + "  ==  " + (Get-Rel $orig))
   return
  }

  # ficheiro que ja esta no ano/mes certo: fica como esta (so se regista para detetar copias)
  if ($u.InPlace) {
   if ($h) { $seen[$h] = $f.FullName }
   Add-Count 'InPlace' $count
   return
  }

  # destino normal: ANO\MM - NomeDoMes\AAAAMMDD.ext
  $yearStr = $dt.Year.ToString('0000', $inv)
  $mo = $dt.Month
  $monthName = Get-MonthFolderName $mo
  $wanted = $dt.ToString('yyyyMMdd', $inv)
  if ($yearStr -notmatch '^(19|20)\d{2}$' -or -not (Test-YearFolderName $yearStr)) { throw "Ano invalido ($yearStr): ficheiro mantido." }
  if ($monthName -notmatch '^(0[1-9]|1[0-2]) - \p{Lu}\p{L}+$') { throw "Nome de mes invalido ($monthName): ficheiro mantido." }
  if ($wanted -notmatch '^(19|20)\d{6}$') { throw "Nome invalido ($wanted): ficheiro mantido." }
  $yearDir = [IO.Path]::Combine($root, $yearStr)
  $monthDir = [IO.Path]::Combine($yearDir, $monthName)
  $mainExt = $f.Extension.ToLowerInvariant()
  $exts = @($mainExt); if ($t) { $exts += '.thm' }
  $occSet = Get-Occupied $yearDir $mo
  $b = Find-FreeBase $monthDir $wanted $exts $occSet
  if ($b -notmatch '^(19|20)\d{6}( \(\d+\))?$') { throw "Nome final invalido ($b): ficheiro mantido." }
  $destMain = [IO.Path]::Combine($monthDir, $b + $mainExt)
  if (-not $DryRun) {
   Move-FileSafe $f.FullName $destMain
   if ($t) {
    try { Move-FileSafe $t.FullName ([IO.Path]::Combine($monthDir, $b + '.thm')) }
    catch {
     try { Move-FileSafe $destMain $f.FullName } catch {}   # desfaz para manter a associacao
     throw
    }
   }
  }
  foreach ($e in $exts) { [void]$occSet.Add($b + $e) }
  if ($h) { $seen[$h] = $destMain }
  [void]$sourceDirs.Add($f.DirectoryName)
  Add-Count 'Organized' $count
  Write-Log ($prefix + (Get-Rel $f.FullName) + "  ->  " + (Get-Rel $destMain) + "  [" + $origem + "]")
  if ($t) { Write-Log ($prefix + "   (THM acompanha)  " + (Get-Rel $t.FullName) + "  ->  " + (Get-Rel ([IO.Path]::Combine($monthDir, $b + '.thm')))) }
 }

 # ======================= EXECUCAO =======================
 try {
  if ($ReevaluateYears) { Write-Log 'Reavaliar pastas de ano: ATIVO (ficheiros no ano/mes errado serao corrigidos; os que ja estao certos nao sao alterados).' }
  if ($DryRun) { Write-Log '*** MODO DE SIMULACAO: nenhum ficheiro sera movido, renomeado ou apagado. ***' }
  Write-Log ("Pasta selecionada: " + $root)

  # pastas protegidas (anos validos + Duplicados_Exatos) e avisos
  $protectedNames = [Collections.Generic.HashSet[string]]::new($ic)
  $yearDirs = New-Object System.Collections.ArrayList
  foreach ($d in (New-Object IO.DirectoryInfo $root).EnumerateDirectories()) {
   if (($d.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) { continue }
   if ($d.Name -ieq $DupFolderName) { [void]$protectedNames.Add($d.Name) }
   elseif (Test-YearFolderName $d.Name) { if (-not $ReevaluateYears) { [void]$protectedNames.Add($d.Name) }; [void]$yearDirs.Add($d.FullName) }
   elseif ($d.Name -match '^\d{4}$') {
    Write-Log ("AVISO: a pasta '" + $d.Name + "' nao e um ano valido; sera tratada como pasta normal e os seus ficheiros serao reavaliados.")
   }
  }

  # 1) corrigir/integrar pastas de meses antigas dentro das pastas de ano
  $Sync.Status = 'A verificar as pastas de meses...'
  foreach ($yd in $yearDirs) { if ($Sync.Cancel) { break }; Repair-MonthFolders $yd }

  # 2) indice (so tamanhos) dos ficheiros ja organizados, para detetar duplicados
  $Sync.Status = 'A ler as pastas ja organizadas...'
  if (-not $ReevaluateYears) { foreach ($yd in $yearDirs) {
   if ($Sync.Cancel) { break }
   foreach ($f in (Get-MediaFiles $yd $null)) {
    $k = [string]$f.Length
    if (-not $orgSizes.ContainsKey($k)) { $orgSizes[$k] = New-Object System.Collections.ArrayList }
    [void]$orgSizes[$k].Add($f.FullName)
   }
  } }

  # 3) ficheiros a organizar
  $Sync.Status = 'A procurar ficheiros...'
  $found = Get-MediaFiles $root $protectedNames
  $files = @($found | Sort-Object -Property FullName)
  $total = $files.Count
  $Sync.Total = $total
  Write-Log ("Ficheiros de imagem/video a analisar: " + $total)

  if ($total -gt 0 -and -not $Sync.Cancel) {
   # 4) metadados com ExifTool (em lotes)
   $baseProg = 0
   if ($ExifToolPath) {
    $baseProg = 25
    Write-Log ("ExifTool: " + $ExifToolPath)
    $batchSize = 100
    for ($o = 0; $o -lt $total; $o += $batchSize) {
     if ($Sync.Cancel) { break }
     $last = [Math]::Min($o + $batchSize - 1, $total - 1)
     $Sync.Status = "A ler metadados: $([Math]::Min($last + 1, $total)) de $total"
     Read-ExifBatch @($files[$o..$last])
     $Sync.Progress = [int](25 * ($last + 1) / $total)
    }
    Write-Log ("Datas lidas dos metadados: " + $meta.Count + " ficheiro(s).")
   } else {
    Write-Log 'AVISO: ExifTool nao encontrado. Apenas serao usadas as datas validas existentes nos nomes dos ficheiros.'
   }

   # 5) agrupar ficheiro + THM
   $groups = @{}
   foreach ($f in $files) {
    $key = ($f.DirectoryName + '|' + [IO.Path]::GetFileNameWithoutExtension($f.Name)).ToLowerInvariant()
    if (-not $groups.ContainsKey($key)) { $groups[$key] = New-Object System.Collections.ArrayList }
    [void]$groups[$key].Add($f)
   }
   $units = New-Object System.Collections.ArrayList
   foreach ($g in $groups.Values) {
    $prim = @($g | Where-Object { $_.Extension -ine '.thm' })
    $thms = @($g | Where-Object { $_.Extension -ieq '.thm' })
    if ($prim.Count -eq 0) {
     foreach ($x in $thms) { [void]$units.Add([pscustomobject]@{ Main = $x; Thm = $null }) }
    } else {
     $owner = $prim | Where-Object { $VideoSet.Contains($_.Extension) } | Select-Object -First 1
     if (-not $owner) { $owner = $prim[0] }
     $thmFirst = $null; if ($thms.Count -gt 0) { $thmFirst = $thms[0] }
     foreach ($x in $prim) {
      $th = $null; if ($x.FullName -eq $owner.FullName) { $th = $thmFirst }
      [void]$units.Add([pscustomobject]@{ Main = $x; Thm = $th })
     }
     if ($thms.Count -gt 1) { for ($i = 1; $i -lt $thms.Count; $i++) { [void]$units.Add([pscustomobject]@{ Main = $thms[$i]; Thm = $null }) } }
    }
   }
   foreach ($u in $units) { Resolve-Unit $u }
   $units = @($units | Sort-Object @{ Expression = { if ($_.InPlace) { 0 } else { 1 } } }, @{ Expression = { if ([IO.Path]::GetFileNameWithoutExtension($_.Main.Name) -match ' \(\d+\)$') { 1 } else { 0 } } }, @{ Expression = { $_.Main.FullName } })
   foreach ($u in $units) { $k = [string]$u.Main.Length; $lenCount[$k] = [int]$lenCount[$k] + 1 }

   # 6) processar
   foreach ($u in $units) {
    if ($Sync.Cancel) { Write-Log 'Operacao cancelada pelo utilizador.'; break }
    $Sync.Status = 'A processar: ' + $u.Main.Name
    $n = 1; if ($u.Thm) { $n = 2 }
    try { Invoke-Unit $u }
    catch {
     Add-Count 'Errors' 1
     Write-Log ("ERRO em '" + (Get-Rel $u.Main.FullName) + "': " + $_.Exception.Message)
    }
    $Sync.Done = [int]$Sync.Done + $n
    $Sync.Progress = [int]($baseProg + (100 - $baseProg) * $Sync.Done / $total)
   }

   # 7) remover pastas que ficaram vazias (opcional; nunca apaga ficheiros)
   if ($RemoveEmpty -and -not $DryRun) {
    foreach ($sd in ($sourceDirs | Sort-Object { $_.Length } -Descending)) {
     $cur = $sd
     while ($cur -and (Test-InRoot $cur) -and -not [string]::Equals($cur.TrimEnd($sep), $root, [StringComparison]::OrdinalIgnoreCase)) {
      try {
       if ([IO.Directory]::Exists($cur) -and (New-Object IO.DirectoryInfo $cur).GetFileSystemInfos().Count -eq 0) {
        [IO.Directory]::Delete($cur, $false)
        Write-Log ("Pasta vazia removida: " + (Get-Rel $cur))
        $cur = [IO.Path]::GetDirectoryName($cur)
       } else { break }
      } catch { break }
     }
    }
   }
  } elseif ($total -eq 0) {
   Write-Log 'Nao ha ficheiros novos para organizar.'
  }

  # resumo
  $Sync.Progress = 100
  $mode = ''; if ($DryRun) { $mode = ' (SIMULACAO)' }
  $state = 'Concluido'; if ($Sync.Cancel) { $state = 'Cancelado' }
  $lines = @(
   "$state$mode.",
   ("Ficheiros analisados: " + $Sync.Done + " de " + $Sync.Total),
   ("Ficheiros organizados: " + $Sync.Organized),
   ("Ja no sitio certo (nao alterados): " + $Sync.InPlace),
   ("Duplicados exatos: " + $Sync.Dups),
   ("Sem data valida (mantidos no local): " + $Sync.Undated),
   ("Pastas de meses corrigidas/integradas: " + $Sync.FoldersFixed),
   ("Erros: " + $Sync.Errors)
  )
  Write-Log '------------------------------------------------------------'
  foreach ($l in $lines) { Write-Log $l }
  if ($undatedList.Count -gt 0) {
   Write-Log '--- Ficheiros nao organizados (sem data valida) ---'
   foreach ($x in $undatedList) { Write-Log ('  ' + (Get-Rel $x)) }
  }
  $Sync.Summary = ($lines -join [Environment]::NewLine)
 }
 catch {
  $Sync.Error = $_.Exception.Message
  Write-Log ("ERRO FATAL: " + $_.Exception.Message)
 }
 finally {
  try {
   if ($ReportDir) {
    [void][IO.Directory]::CreateDirectory($ReportDir)
    $suffix = ''; if ($DryRun) { $suffix = '_SIMULACAO' }
    $rp = [IO.Path]::Combine($ReportDir, ('Relatorio_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + $suffix + '.txt'))
    [IO.File]::WriteAllLines($rp, $allLog, (New-Object Text.UTF8Encoding($true)))
    $Sync.ReportPath = $rp
    $Sync.Log.Enqueue('Relatorio guardado em: ' + $rp)
   }
  } catch {}
  $Sync.Finished = $true
 }
}
#CORE-END
'@

# ======================================================================================
#  INTERFACE GRAFICA
# ======================================================================================
$ScriptDir = $PSScriptRoot
if ([string]::IsNullOrEmpty($ScriptDir)) { $ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path }

function Find-ExifTool {
 foreach ($c in @(
   (Join-Path $ScriptDir 'exiftool.exe'),
   (Join-Path (Join-Path $ScriptDir 'exiftool') 'exiftool.exe'))) {
  if (Test-Path -LiteralPath $c -PathType Leaf) { return $c }
 }
 $cmd = Get-Command exiftool.exe -ErrorAction SilentlyContinue
 if ($cmd) { return $cmd.Source }
 return $null
}

$script:sync = $null
$script:ps = $null
$script:rs = $null
$script:handle = $null
$script:running = $false
$script:closeWhenDone = $false
$exifPath = Find-ExifTool

$fontUI    = New-Object Drawing.Font('Segoe UI', 9.5)
$fontTitle = New-Object Drawing.Font('Segoe UI Semibold', 16)
$fontSmall = New-Object Drawing.Font('Segoe UI', 9)
$fontLog   = New-Object Drawing.Font('Consolas', 9)
$accent    = [Drawing.Color]::FromArgb(0, 120, 212)
$grey      = [Drawing.Color]::FromArgb(96, 96, 96)

$form = New-Object Windows.Forms.Form
$form.Text = 'Organizador de Imagens e V' + [char]0x00ED + 'deos'
$form.StartPosition = 'CenterScreen'
$form.ClientSize = New-Object Drawing.Size(860, 680)
$form.MinimumSize = New-Object Drawing.Size(780, 620)
$form.Font = $fontUI
$form.BackColor = [Drawing.Color]::White

$lblTitle = New-Object Windows.Forms.Label
$lblTitle.Text = 'Organizador de Imagens e V' + [char]0x00ED + 'deos'
$lblTitle.Font = $fontTitle; $lblTitle.ForeColor = $accent
$lblTitle.Location = '20,14'; $lblTitle.Size = '820,34'
$form.Controls.Add($lblTitle)

$lblInfo = New-Object Windows.Forms.Label
$lblInfo.Text = 'Organiza por ANO e M' + [char]0x00CA + 'S (ex.: 2024\11 - Novembro) usando a data real de captura. S' + [char]0x00F3 + ' mexe na pasta escolhida e nunca apaga nem substitui ficheiros.'
$lblInfo.Font = $fontSmall; $lblInfo.ForeColor = $grey
$lblInfo.Location = '22,50'; $lblInfo.Size = '816,36'
$lblInfo.Anchor = 'Top,Left,Right'
$form.Controls.Add($lblInfo)

$txtFolder = New-Object Windows.Forms.TextBox
$txtFolder.Location = '22,92'; $txtFolder.Size = '690,27'
$txtFolder.Anchor = 'Top,Left,Right'
$form.Controls.Add($txtFolder)

$btnBrowse = New-Object Windows.Forms.Button
$btnBrowse.Text = 'Escolher pasta...'
$btnBrowse.Location = '722,90'; $btnBrowse.Size = '116,30'
$btnBrowse.Anchor = 'Top,Right'
$btnBrowse.FlatStyle = 'System'
$form.Controls.Add($btnBrowse)

$chkDry = New-Object Windows.Forms.CheckBox
$chkDry.Text = 'Modo de simula' + [char]0x00E7 + [char]0x00E3 + 'o (Dry Run): mostra o que seria feito sem alterar nada'
$chkDry.Location = '22,130'; $chkDry.Size = '800,24'
$chkDry.Anchor = 'Top,Left,Right'
$form.Controls.Add($chkDry)

$chkClean = New-Object Windows.Forms.CheckBox
$chkClean.Text = 'Remover pastas vazias que fiquem para tr' + [char]0x00E1 + 's (n' + [char]0x00E3 + 'o apaga ficheiros)'
$chkClean.Checked = $true
$chkClean.Location = '22,156'; $chkClean.Size = '800,24'
$chkClean.Anchor = 'Top,Left,Right'
$form.Controls.Add($chkClean)

$chkReeval = New-Object Windows.Forms.CheckBox
$chkReeval.Text = 'Reavaliar tamb' + [char]0x00E9 + 'm as pastas de ano j' + [char]0x00E1 + ' organizadas (move ficheiros que estejam no ano/m' + [char]0x00EA + 's errado)'
$chkReeval.Location = '22,182'; $chkReeval.Size = '800,24'
$chkReeval.Anchor = 'Top,Left,Right'
$form.Controls.Add($chkReeval)

$lblExif = New-Object Windows.Forms.Label
$lblExif.Font = $fontSmall
$lblExif.Location = '22,210'; $lblExif.Size = '816,36'
$lblExif.Anchor = 'Top,Left,Right'
if ($exifPath) {
 $lblExif.Text = 'ExifTool encontrado: ' + $exifPath
 $lblExif.ForeColor = [Drawing.Color]::FromArgb(16, 124, 16)
} else {
 $lblExif.Text = 'ExifTool N' + [char]0x00C3 + 'O encontrado: s' + [char]0x00F3 + ' ser' + [char]0x00E3 + 'o usadas datas v' + [char]0x00E1 + 'lidas nos nomes dos ficheiros. Coloca o exiftool.exe (e a pasta exiftool_files) junto a este programa.'
 $lblExif.ForeColor = [Drawing.Color]::FromArgb(196, 89, 17)
}
$form.Controls.Add($lblExif)

$bar = New-Object Windows.Forms.ProgressBar
$bar.Location = '22,250'; $bar.Size = '816,22'
$bar.Minimum = 0; $bar.Maximum = 100
$bar.Anchor = 'Top,Left,Right'
$form.Controls.Add($bar)

$lblStatus = New-Object Windows.Forms.Label
$lblStatus.Text = 'Pronto.'
$lblStatus.Font = $fontSmall; $lblStatus.ForeColor = $grey
$lblStatus.Location = '22,276'; $lblStatus.Size = '816,20'
$lblStatus.Anchor = 'Top,Left,Right'
$form.Controls.Add($lblStatus)

$stats = New-Object Windows.Forms.TableLayoutPanel
$stats.Location = '22,302'; $stats.Size = '816,52'
$stats.Anchor = 'Top,Left,Right'
$stats.ColumnCount = 5; $stats.RowCount = 1
for ($i = 0; $i -lt 5; $i++) { [void]$stats.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle('Percent', 20))) }
function New-StatLabel([string]$text) {
 $l = New-Object Windows.Forms.Label
 $l.Text = $text; $l.Dock = 'Fill'; $l.TextAlign = 'MiddleCenter'
 $l.Font = New-Object Drawing.Font('Segoe UI Semibold', 10)
 $l.BackColor = [Drawing.Color]::FromArgb(243, 246, 250)
 $l.Margin = '2,2,2,2'
 return $l
}
$lblAn = New-StatLabel 'Analisados: 0 / 0'
$lblOrg = New-StatLabel 'Organizados: 0'
$lblUnd = New-StatLabel ('Sem data v' + [char]0x00E1 + 'lida: 0')
$lblDup = New-StatLabel 'Duplicados: 0'
$lblErr = New-StatLabel 'Erros: 0'
foreach ($l in @($lblAn, $lblOrg, $lblUnd, $lblDup, $lblErr)) { $stats.Controls.Add($l) }
$form.Controls.Add($stats)

$txtLog = New-Object Windows.Forms.TextBox
$txtLog.Multiline = $true; $txtLog.ReadOnly = $true
$txtLog.ScrollBars = 'Vertical'; $txtLog.WordWrap = $false
$txtLog.Font = $fontLog
$txtLog.BackColor = [Drawing.Color]::FromArgb(250, 250, 250)
$txtLog.Location = '22,362'; $txtLog.Size = '816,252'
$txtLog.Anchor = 'Top,Bottom,Left,Right'
$txtLog.ScrollBars = 'Both'
$form.Controls.Add($txtLog)

$btnStart = New-Object Windows.Forms.Button
$btnStart.Text = 'Iniciar organiza' + [char]0x00E7 + [char]0x00E3 + 'o'
$btnStart.Location = '22,628'; $btnStart.Size = '190,36'
$btnStart.Anchor = 'Bottom,Left'
$btnStart.FlatStyle = 'Flat'; $btnStart.BackColor = $accent; $btnStart.ForeColor = [Drawing.Color]::White
$btnStart.FlatAppearance.BorderSize = 0
$form.Controls.Add($btnStart)

$btnCancel = New-Object Windows.Forms.Button
$btnCancel.Text = 'Cancelar'
$btnCancel.Location = '222,628'; $btnCancel.Size = '110,36'
$btnCancel.Anchor = 'Bottom,Left'
$btnCancel.Enabled = $false
$form.Controls.Add($btnCancel)

$btnClose = New-Object Windows.Forms.Button
$btnClose.Text = 'Fechar'
$btnClose.Location = '728,628'; $btnClose.Size = '110,36'
$btnClose.Anchor = 'Bottom,Right'
$form.Controls.Add($btnClose)

# ---------- temporizador que atualiza a interface (o trabalho corre noutro thread) ----------
$timer = New-Object Windows.Forms.Timer
$timer.Interval = 200

function Update-Ui {
 $s = $script:sync
 if (-not $s) { return }
 $sb = New-Object Text.StringBuilder
 $line = $null; $c = 0
 while ($c -lt 500 -and $s.Log.TryDequeue([ref]$line)) { [void]$sb.AppendLine($line); $c++ }
 if ($sb.Length -gt 0) {
  if ($txtLog.TextLength -gt 800000) { $txtLog.Text = $txtLog.Text.Substring(400000) }
  $txtLog.AppendText($sb.ToString())
 }
 $bar.Value = [Math]::Max(0, [Math]::Min(100, [int]$s.Progress))
 if ($s.Status) { $lblStatus.Text = [string]$s.Status }
 $lblAn.Text  = 'Analisados: ' + $s.Done + ' / ' + $s.Total
 $lblOrg.Text = 'Organizados: ' + $s.Organized
 $lblUnd.Text = 'Sem data v' + [char]0x00E1 + 'lida: ' + $s.Undated
 $lblDup.Text = 'Duplicados: ' + $s.Dups
 $lblErr.Text = 'Erros: ' + $s.Errors
}

function Complete-Run {
 $timer.Stop()
 Update-Ui
 $s = $script:sync
 try { [void]$script:ps.EndInvoke($script:handle) } catch {}
 $psErr = ''
 if ($script:ps.Streams.Error.Count -gt 0) { $psErr = [string]$script:ps.Streams.Error[0] }
 try { $script:ps.Dispose(); $script:rs.Close(); $script:rs.Dispose() } catch {}
 $script:running = $false
 $btnStart.Enabled = $true; $btnBrowse.Enabled = $true; $txtFolder.Enabled = $true
 $chkDry.Enabled = $true; $chkClean.Enabled = $true; $chkReeval.Enabled = $true; $btnCancel.Enabled = $false
 $lblStatus.Text = 'Terminado.'
 if ($script:closeWhenDone) { $form.Close(); return }
 if ($s.Error -or $psErr) {
  $msg = $s.Error; if (-not $msg) { $msg = $psErr }
  [Windows.Forms.MessageBox]::Show("Ocorreu um erro:`r`n`r`n$msg", 'Organizador', 'OK', 'Error') | Out-Null
 } else {
  $text = [string]$s.Summary
  if ($s.ReportPath) { $text += "`r`n`r`nRelat" + [char]0x00F3 + "rio: " + $s.ReportPath }
  [Windows.Forms.MessageBox]::Show($text, 'Resumo do trabalho', 'OK', 'Information') | Out-Null
 }
}

$timer.Add_Tick({
 Update-Ui
 if ($script:sync -and $script:sync.Finished -and $script:sync.Log.IsEmpty) { Complete-Run }
})

$btnBrowse.Add_Click({
 $fd = New-Object Windows.Forms.FolderBrowserDialog
 $fd.Description = 'Escolhe a pasta principal (ex.: D:\Imagens e Videos)'
 $fd.ShowNewFolderButton = $false
 if ($fd.ShowDialog() -eq 'OK') { $txtFolder.Text = $fd.SelectedPath }
})

$btnClose.Add_Click({ $form.Close() })

$btnCancel.Add_Click({
 if ($script:sync) { $script:sync.Cancel = $true }
 $btnCancel.Enabled = $false
 $lblStatus.Text = 'A cancelar...'
})

$btnStart.Add_Click({
 $folder = $txtFolder.Text.Trim().Trim('"')
 if (-not $folder -or -not [IO.Directory]::Exists($folder)) {
  [Windows.Forms.MessageBox]::Show('Escolhe uma pasta v' + [char]0x00E1 + 'lida.', 'Aviso', 'OK', 'Warning') | Out-Null
  return
 }
 $full = [IO.Path]::GetFullPath($folder).TrimEnd('\')
 if ([IO.Path]::GetPathRoot($full).TrimEnd('\') -eq $full) {
  [Windows.Forms.MessageBox]::Show('Escolhe uma pasta dentro do disco (ex.: D:\Imagens e Videos), n' + [char]0x00E3 + 'o a raiz do disco.', 'Aviso', 'OK', 'Warning') | Out-Null
  return
 }
 $dry = $chkDry.Checked
 $reeval = $chkReeval.Checked
 if (-not $dry) {
  $q = 'Os ficheiros v' + [char]0x00E3 + 'o ser MOVIDOS e RENOMEADOS dentro de:' + "`r`n`r`n" + $full + "`r`n`r`n" + 'Nada ' + [char]0x00E9 + ' apagado nem substitu' + [char]0x00ED + 'do. ' + $(if ($reeval) { 'ATEN' + [char]0x00C7 + [char]0x00C3 + 'O: tamb' + [char]0x00E9 + 'm ser' + [char]0x00E3 + 'o reavaliados os ficheiros das pastas de ano. ' } else { '' }) + 'Recomenda-se executar primeiro a simula' + [char]0x00E7 + [char]0x00E3 + 'o.' + "`r`n`r`n" + 'Continuar?'
  if ([Windows.Forms.MessageBox]::Show($q, 'Confirmar organiza' + [char]0x00E7 + [char]0x00E3 + 'o', 'YesNo', 'Question') -ne 'Yes') { return }
 }

 $txtLog.Clear(); $bar.Value = 0
 $lblStatus.Text = 'A iniciar...'
 $sync = [hashtable]::Synchronized(@{})
 $sync.Log = New-Object 'System.Collections.Concurrent.ConcurrentQueue[string]'
 $sync.Cancel = $false; $sync.Finished = $false
 $sync.Progress = 0; $sync.Status = ''; $sync.Summary = ''; $sync.Error = ''; $sync.ReportPath = ''
 $sync.Total = 0; $sync.Done = 0; $sync.Organized = 0; $sync.Dups = 0; $sync.Undated = 0; $sync.Errors = 0; $sync.FoldersFixed = 0; $sync.InPlace = 0
 $script:sync = $sync

 $btnStart.Enabled = $false; $btnBrowse.Enabled = $false; $txtFolder.Enabled = $false
 $chkDry.Enabled = $false; $chkClean.Enabled = $false; $chkReeval.Enabled = $false; $btnCancel.Enabled = $true
 $script:running = $true

 $rs = [runspacefactory]::CreateRunspace()
 $rs.ApartmentState = 'MTA'
 $rs.ThreadOptions = 'ReuseThread'
 $rs.Open()
 $rs.SessionStateProxy.SetVariable('Sync', $sync)
 $rs.SessionStateProxy.SetVariable('RootPath', $full)
 $rs.SessionStateProxy.SetVariable('DryRun', [bool]$dry)
 $rs.SessionStateProxy.SetVariable('ExifToolPath', [string]$exifPath)
 $rs.SessionStateProxy.SetVariable('RemoveEmpty', [bool]$chkClean.Checked)
 $rs.SessionStateProxy.SetVariable('ReportDir', (Join-Path $ScriptDir 'Relatorios'))
 $rs.SessionStateProxy.SetVariable('ReevaluateYears', [bool]$chkReeval.Checked)
 $ps = [powershell]::Create()
 $ps.Runspace = $rs
 [void]$ps.AddScript($CoreCode + "`r`nInvoke-Organizador -Sync `$Sync -RootPath `$RootPath -DryRun `$DryRun -ExifToolPath `$ExifToolPath -RemoveEmpty `$RemoveEmpty -ReportDir `$ReportDir -ReevaluateYears `$ReevaluateYears")
 $script:rs = $rs
 $script:ps = $ps
 $script:handle = $ps.BeginInvoke()
 $timer.Start()
})

$form.Add_FormClosing({
 param($sender, $e)
 if ($script:running) {
  $r = [Windows.Forms.MessageBox]::Show('A organiza' + [char]0x00E7 + [char]0x00E3 + 'o est' + [char]0x00E1 + ' em curso. Cancelar e sair?', 'Organizador', 'YesNo', 'Question')
  if ($r -eq 'Yes') {
   $script:closeWhenDone = $true
   if ($script:sync) { $script:sync.Cancel = $true }
   $lblStatus.Text = 'A cancelar... a janela fecha quando terminar.'
  }
  $e.Cancel = $true
 }
})

[void]$form.ShowDialog()

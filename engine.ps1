# 학기 폴더 정리기
# 다운로드(와 카톡 받은 파일)에 쌓인 학교 파일을 보관폴더\학기\과목\자료종류 로 옮겨 줍니다.
# 지우는 건 절대 하지 않고, 옮긴 건 되돌리기.bat 으로 되돌릴 수 있습니다.
# 과목·학기는 같은 폴더의 설정.txt 에서 고칩니다. 이 파일은 고칠 필요가 없습니다.
param([switch]$Undo, [switch]$Yes, [switch]$NoPause, [switch]$Preview, [string]$Downloads, [string]$Config)

$ErrorActionPreference = 'Stop'
$skipExt      = @('.crdownload', '.part', '.partial', '.download', '.tmp', '.lnk', '.url', '.ini')
$installerExt = @('.exe', '.msi')

function Test-Exists([string]$p) { [IO.File]::Exists($p) -or [IO.Directory]::Exists($p) }
function NFC([string]$s) { $s.Normalize([Text.NormalizationForm]::FormC) }
function Trim-Sep([string]$p) { return $p.TrimEnd('\', '/') }
# 비교용: 띄어쓰기·밑줄·하이픈을 빼고 소문자로
function Get-Key([string]$s) { return ((NFC $s) -replace '[\s_\-]', '').ToLowerInvariant() }
function Get-SafeName([string]$s) { return (($s -replace '[\\/:*?"<>|]', ' ').Trim().TrimEnd('.')) }
function Test-Yes([string]$v) { return ($v -match '^\s*(예|네|y|yes|true|1|o)\s*$') }

function Find-Downloads {
  try {
    $v = (Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders' -ErrorAction Stop).'{374DE290-123F-4565-9164-39C4925E467B}'
    if ($v) {
      $p = [IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($v))
      if ([IO.Directory]::Exists($p)) { return (Trim-Sep $p) }
    }
  } catch {}
  return (Trim-Sep ([IO.Path]::Combine($env:USERPROFILE, 'Downloads')))
}

function Get-Documents {
  $d = $null
  try { $d = [Environment]::GetFolderPath('MyDocuments') } catch {}
  if (-not $d) { $d = [IO.Path]::Combine($env:USERPROFILE, 'Documents') }
  return $d
}

# 3~8월 = 1학기, 9~2월 = 2학기
function Get-AutoSemester {
  $now = Get-Date
  if ($now.Month -ge 3 -and $now.Month -le 8) { return "$($now.Year)-1학기" }
  if ($now.Month -ge 9) { return "$($now.Year)-2학기" }
  return "$($now.Year - 1)-2학기"
}

function Read-Config([string]$path) {
  $lines = [IO.File]::ReadAllLines($path)
  # 메모장에서 ANSI 로 저장한 경우 다시 읽음
  if ((($lines -join '').IndexOf([char]0xFFFD)) -ge 0) { $lines = [IO.File]::ReadAllLines($path, [Text.Encoding]::Default) }
  $settings = @{}; $subjects = [ordered]@{}; $types = [ordered]@{}
  $section = ''
  foreach ($raw in $lines) {
    $line = $raw.Trim()
    if (-not $line -or $line.StartsWith('#')) { continue }
    if ($line -match '^\[(.+)\]$') { $section = $Matches[1].Trim(); continue }
    $i = $line.IndexOf('=')
    if ($i -lt 1) {
      # '=' 없이 과목 이름만 적어도 됨
      if ($section -eq '과목') { $n = Get-SafeName $line; if ($n) { $subjects[$n] = @($n) } }
      continue
    }
    $k = $line.Substring(0, $i).Trim(); $v = $line.Substring($i + 1).Trim()
    $list = @($v.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($section -eq '과목') { $n = Get-SafeName $k; if ($n) { $subjects[$n] = @($n) + $list } }
    elseif ($section -eq '자료종류') { $n = Get-SafeName $k; if ($n) { $types[$n] = $list } }
    else { $settings[$k] = $v }
  }
  return @{ Settings = $settings; Subjects = $subjects; Types = $types }
}

function Test-Kw([string]$key, $words) {
  foreach ($w in $words) { $wk = Get-Key $w; if ($wk -and $key.Contains($wk)) { return $true } }
  return $false
}

function Get-Why($er) {
  $e = $er.Exception.GetBaseException()
  $code = $e.HResult -band 0xFFFF
  if ($e -is [IO.FileNotFoundException] -or $e -is [IO.DirectoryNotFoundException]) { return '원래 자리에 없음 (이미 옮겨졌거나 이름이 바뀜)' }
  if ($e -is [IO.PathTooLongException] -or $code -eq 206) { return '경로가 너무 김' }
  if ($e -is [UnauthorizedAccessException] -or $code -eq 5) { return '권한 없음 또는 읽기 전용' }
  if ($code -eq 32 -or $code -eq 33) { return '다른 프로그램에서 열려 있음 (닫고 다시 실행)' }
  if ($code -eq 112) { return '저장 공간 부족' }
  if ($code -ge 358 -and $code -le 406) { return '원드라이브 문제 (꺼져 있거나 동기화 중)' }
  return $e.Message.Trim()
}

function Add-LogLine([string]$path, [string]$line, [string]$header) {
  if (-not [IO.File]::Exists($path)) {
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    if ($header) { $line = $header + "`r`n" + $line }
  }
  [IO.File]::AppendAllText($path, $line + "`r`n", (New-Object Text.UTF8Encoding $true))
}
function Format-CsvCell([string]$s) { return '"' + $s.Replace('"', '""') + '"' }

# ---------- 중복 검사 (보관폴더 전체와 내용 비교) ----------
$sizeIndex = @{}
$hashCache = @{}
$goneAway  = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
$planned   = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
function Add-Index([string]$p, [long]$len) {
  if (-not $sizeIndex.ContainsKey($len)) { $sizeIndex[$len] = New-Object System.Collections.Generic.List[string] }
  $sizeIndex[$len].Add($p)
}
function Test-CloudOnly([string]$p) {
  # 원드라이브 '온라인 전용' 파일은 열면 내려받아지므로 내용 비교를 안 함
  try { return (([int](New-Object IO.FileInfo $p).Attributes) -band 0x441000) -ne 0 } catch { return $true }
}
function Get-Hash([string]$p) {
  if (-not $hashCache.ContainsKey($p)) { $hashCache[$p] = (Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash }
  return $hashCache[$p]
}
function Find-Dup([string]$p, [long]$len) {
  if ($len -le 0 -or -not $sizeIndex.ContainsKey($len)) { return $null }
  foreach ($q in $sizeIndex[$len]) {
    if ($q -eq $p -or $goneAway.Contains($q) -or -not [IO.File]::Exists($q)) { continue }
    if ((Test-CloudOnly $p) -or (Test-CloudOnly $q)) {
      if ((NFC ([IO.Path]::GetFileName($p))) -eq (NFC ([IO.Path]::GetFileName($q)))) { return $q }
      continue
    }
    try { if ((Get-Hash $p) -eq (Get-Hash $q)) { return $q } } catch {}
  }
  return $null
}
function Get-FreePath([string]$dir, [string]$name) {
  $p = [IO.Path]::Combine($dir, $name)
  if (-not (Test-Exists $p) -and -not $planned.Contains($p)) { return $p }
  $b = [IO.Path]::GetFileNameWithoutExtension($name); $e = [IO.Path]::GetExtension($name)
  for ($i = 2; ; $i++) {
    $p = [IO.Path]::Combine($dir, "$b ($i)$e")
    if (-not (Test-Exists $p) -and -not $planned.Contains($p)) { return $p }
  }
}

# ---------- 되돌리기 ----------
function Invoke-Undo([string]$logDir) {
  $csv = $null
  if ([IO.Directory]::Exists($logDir)) {
    $csv = @([IO.Directory]::GetFiles($logDir, '이동기록_*.csv') | Where-Object { $_ -notmatch '_되돌림\.csv$' } | Sort-Object) | Select-Object -Last 1
  }
  if (-not $csv) { Write-Host '되돌릴 기록이 없어요.'; return }
  $rows = @(Import-Csv -LiteralPath $csv -Encoding UTF8)
  $stamp = [IO.Path]::GetFileNameWithoutExtension($csv).Substring('이동기록_'.Length)
  Write-Host ("가장 최근 정리({0})에서 옮긴 {1}개를 원래 자리로 되돌릴게요." -f $stamp, $rows.Count)
  if (-not $Yes) {
    $ans = Read-Host '진행할까요? (엔터 = 진행, N = 취소)'
    if ($ans -match '^\s*[nNㄴ]') { Write-Host '취소했어요.'; return }
  }
  [array]::Reverse($rows)
  $back = 0; $skipped = New-Object System.Collections.Generic.List[string]
  foreach ($r in $rows) {
    $n = NFC ([IO.Path]::GetFileName($r.To))
    try {
      if (-not [IO.File]::Exists($r.To)) { $skipped.Add("$n  - 옮긴 자리에 없음 (직접 옮겼거나 이름을 바꿈)"); continue }
      if (Test-Exists $r.From) { $skipped.Add("$n  - 원래 자리에 같은 이름이 새로 생김"); continue }
      [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($r.From))
      [IO.File]::Move($r.To, $r.From); $back++
    } catch { $skipped.Add("$n  - " + (Get-Why $_)) }
  }
  # 정리하면서 새로 만든 폴더 중 비어 있는 것은 지움
  $mk = [IO.Path]::Combine($logDir, "만든폴더_$stamp.txt")
  if ([IO.File]::Exists($mk)) {
    foreach ($d in @([IO.File]::ReadAllLines($mk) | Where-Object { $_ } | Sort-Object Length -Descending)) {
      try { if ([IO.Directory]::Exists($d) -and [IO.Directory]::GetFileSystemEntries($d).Length -eq 0) { [IO.Directory]::Delete($d) } } catch {}
    }
  }
  if ($skipped.Count -eq 0) {
    try { [IO.File]::Move($csv, [IO.Path]::Combine($logDir, "이동기록_${stamp}_되돌림.csv")) } catch {}
  }
  Write-Host ''
  Write-Host ("되돌렸어요: {0}개" -f $back)
  if ($skipped.Count -gt 0) {
    Write-Host ''; Write-Host '되돌리지 못한 것 (이유):'
    foreach ($x in $skipped) { Write-Host (' - ' + $x) }
  }
}

try {
  if (-not $Config) { $Config = [IO.Path]::Combine($PSScriptRoot, '설정.txt') }
  if ($Downloads) { $dl = Trim-Sep ([IO.Path]::GetFullPath($Downloads)) } else { $dl = Find-Downloads }
  $logDir    = [IO.Path]::Combine($dl, '_정리기록')
  $trashRoot = [IO.Path]::Combine($dl, '_삭제후보')
  $dupDir    = [IO.Path]::Combine($trashRoot, '중복')

  Write-Host ''
  if ($Undo) { Invoke-Undo $logDir; throw [OperationCanceledException]::new() }

  if (-not [IO.File]::Exists($Config)) { throw "설정.txt 를 찾지 못했어요. 압축을 푼 폴더 안에서 실행해 주세요." }
  $cfg = Read-Config $Config
  $st = $cfg.Settings; $subjects = $cfg.Subjects; $types = $cfg.Types

  if ($subjects.Count -eq 0) {
    Write-Host '아직 과목이 하나도 없어요.'
    Write-Host '설정.txt 의 [과목] 아래에 이번 학기 과목을 한 줄에 하나씩 적고 저장한 다음 다시 실행해 주세요.'
    Write-Host '  예)  경영학원론 = 경영학, 마케팅'
    if (-not $Yes -and -not $Preview) { try { Start-Process notepad.exe -ArgumentList ('"' + $Config + '"') } catch {} }
    throw [OperationCanceledException]::new()
  }

  $semester = ''; if ($st.ContainsKey('학기')) { $semester = Get-SafeName $st['학기'] }
  if (-not $semester) { $semester = Get-AutoSemester }
  $root = ''; if ($st.ContainsKey('보관폴더')) { $root = $st['보관폴더'].Trim('"', ' ') }
  if ($root) { $root = [IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($root)) }
  else { $root = [IO.Path]::Combine((Get-Documents), '학교') }
  $root = Trim-Sep $root
  $semRoot = [IO.Path]::Combine($root, $semester)
  $defaultType = '수업자료'; if ($st.ContainsKey('기본종류') -and (Get-SafeName $st['기본종류'])) { $defaultType = Get-SafeName $st['기본종류'] }
  $useTypes = $true; if ($st.ContainsKey('자료종류나누기')) { $useTypes = Test-Yes $st['자료종류나누기'] }
  $moveInstallers = $false; if ($st.ContainsKey('설치파일정리')) { $moveInstallers = Test-Yes $st['설치파일정리'] }
  $useKakao = $true; if ($st.ContainsKey('카톡폴더')) { $useKakao = Test-Yes $st['카톡폴더'] }

  Write-Host ("살펴보는 중...  ({0}  ->  {1})" -f $dl, $semRoot)

  # 보관폴더에 이미 있는 파일 목록 (중복 검사용)
  if ([IO.Directory]::Exists($root)) {
    foreach ($f in [IO.Directory]::GetFiles($root, '*', [IO.SearchOption]::AllDirectories)) {
      try { Add-Index $f (New-Object IO.FileInfo $f).Length } catch {}
    }
  }

  # 살펴볼 파일 모으기 (바로 아래에 있는 파일만, 폴더 속은 안 건드림)
  $items = New-Object System.Collections.Generic.List[object]
  foreach ($f in [IO.Directory]::GetFiles($dl)) { $items.Add(@{ Path = $f; Src = '다운로드' }) }
  if ($useKakao) {
    $kd = [IO.Path]::Combine((Get-Documents), '카카오톡 받은 파일')
    if ([IO.Directory]::Exists($kd)) { foreach ($f in [IO.Directory]::GetFiles($kd)) { $items.Add(@{ Path = $f; Src = '카톡' }) } }
  }

  $plan      = New-Object System.Collections.Generic.List[object]
  $unknown   = New-Object System.Collections.Generic.List[string]
  $ambiguous = New-Object System.Collections.Generic.List[string]

  foreach ($it in $items) {
    $leaf = [IO.Path]::GetFileName($it.Path); $name = NFC $leaf
    $fi = New-Object IO.FileInfo $it.Path
    if ($name.StartsWith('~$') -or $name.StartsWith('.')) { continue }
    if ($fi.Attributes -band ([IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System)) { continue }
    $ext = $fi.Extension.ToLower()
    if ($skipExt -contains $ext) { continue }
    $len = $fi.Length

    if ($installerExt -contains $ext) {
      if ($moveInstallers) {
        $dst = Get-FreePath ([IO.Path]::Combine($trashRoot, '설치파일')) $leaf; [void]$planned.Add($dst); [void]$goneAway.Add($it.Path)
        $plan.Add([pscustomobject]@{ Kind = '삭제후보'; From = $it.Path; To = $dst; Src = $it.Src; Note = '' })
      }
      continue
    }

    # 보관폴더에 내용까지 똑같은 파일이 이미 있으면 중복
    $twin = Find-Dup $it.Path $len
    if ($twin) {
      $dst = Get-FreePath $dupDir $leaf; [void]$planned.Add($dst); [void]$goneAway.Add($it.Path)
      $note = $twin; if ($twin.StartsWith($root + '\')) { $note = $twin.Substring($root.Length + 1) } else { $note = '같이 옮기는 ' + (NFC ([IO.Path]::GetFileName($twin))) }
      $plan.Add([pscustomobject]@{ Kind = '중복'; From = $it.Path; To = $dst; Src = $it.Src; Note = $note })
      continue
    }

    $key = Get-Key ([IO.Path]::GetFileNameWithoutExtension($name))
    $hits = @(); foreach ($s in $subjects.Keys) { if (Test-Kw $key $subjects[$s]) { $hits += $s } }
    if ($hits.Count -eq 0) { $unknown.Add($name); continue }
    if ($hits.Count -gt 1) { $ambiguous.Add("$name  (" + ($hits -join ', ') + ')'); continue }

    $destDir = [IO.Path]::Combine($semRoot, $hits[0])
    if ($useTypes) {
      $t = $defaultType
      foreach ($tn in $types.Keys) { if (Test-Kw $key $types[$tn]) { $t = $tn; break } }
      $destDir = [IO.Path]::Combine($destDir, $t)
    }
    $dst = Get-FreePath $destDir $leaf; [void]$planned.Add($dst)
    $kind = '이동'; if ([IO.Path]::GetFileName($dst) -ne $leaf) { $kind = '이름겹침' }
    $plan.Add([pscustomobject]@{ Kind = $kind; From = $it.Path; To = $dst; Src = $it.Src; Note = '' })
    Add-Index $it.Path $len
  }

  # ---------- 미리보기 ----------
  Write-Host ''
  if ($plan.Count -eq 0) { Write-Host '옮길 게 없어요.' }
  else {
    Write-Host '이렇게 옮길게요 (지우는 건 없어요)'
    $groups = @(
      @('이동',     '제자리로'),
      @('이름겹침', '같은 이름인데 내용이 달라서 번호 붙여서 제자리로'),
      @('삭제후보', '다운로드\_삭제후보\설치파일 로'),
      @('중복',     '똑같은 파일이 이미 있어서 다운로드\_삭제후보\중복 으로')
    )
    foreach ($g in $groups) {
      $rows = @($plan | Where-Object { $_.Kind -eq $g[0] })
      if ($rows.Count -eq 0) { continue }
      Write-Host ''; Write-Host ("[{0}] {1}개" -f $g[1], $rows.Count)
      foreach ($r in $rows) {
        $from = NFC ([IO.Path]::GetFileName($r.From))
        if ($r.Kind -eq '중복') { Write-Host ("  {0}  ({1})  = {2}" -f $from, $r.Src, $r.Note); continue }
        if ($r.Kind -eq '삭제후보') { Write-Host ("  {0}  ({1})" -f $from, $r.Src); continue }
        $to = [IO.Path]::GetDirectoryName($r.To).Substring($root.Length + 1)
        Write-Host ("  {0}  ({1})  -> {2}" -f $from, $r.Src, $to)
      }
    }
  }
  if ($ambiguous.Count -gt 0) {
    Write-Host ''; Write-Host ("[과목이 둘 이상 걸려서 그대로 둠] {0}개" -f $ambiguous.Count)
    foreach ($x in $ambiguous) { Write-Host ('  ' + $x) }
  }
  if ($unknown.Count -gt 0) {
    Write-Host ''; Write-Host ("[어느 과목인지 몰라서 그대로 둠] {0}개" -f $unknown.Count)
    foreach ($x in @($unknown | Select-Object -First 15)) { Write-Host ('  ' + $x) }
    if ($unknown.Count -gt 15) { Write-Host ("  ... 그 밖에 {0}개" -f ($unknown.Count - 15)) }
    Write-Host '  (학교 파일인데 여기 있으면, 파일 이름에 나오는 말을 설정.txt 의 그 과목 줄에 추가하세요)'
  }

  if ($plan.Count -gt 0 -and -not $Preview) {
    $go = $true
    if (-not $Yes) {
      Write-Host ''
      $ans = Read-Host '진행할까요? (엔터 = 진행, N = 취소)'
      if ($ans -match '^\s*[nNㄴ]') { $go = $false }
    }
    if (-not $go) { Write-Host '취소했어요. 아무것도 안 옮겼어요.' }
    else {
      $ts     = Get-Date -Format 'yyyyMMdd_HHmmss'
      $logCsv = [IO.Path]::Combine($logDir, "이동기록_$ts.csv")
      $mkTxt  = [IO.Path]::Combine($logDir, "만든폴더_$ts.txt")
      $done = 0; $failed = New-Object System.Collections.Generic.List[string]
      foreach ($r in $plan) {
        try {
          $dst = $r.To
          if (Test-Exists $dst) { $planned.Clear(); $dst = Get-FreePath ([IO.Path]::GetDirectoryName($dst)) ([IO.Path]::GetFileName($dst)) }
          # 없는 폴더는 위에서부터 만들고 적어 둠 (되돌릴 때 빈 폴더를 치우려고)
          $need = New-Object System.Collections.Generic.List[string]
          $d = [IO.Path]::GetDirectoryName($dst)
          while ($d -and -not [IO.Directory]::Exists($d)) { $need.Add($d); $d = [IO.Path]::GetDirectoryName($d) }
          for ($i = $need.Count - 1; $i -ge 0; $i--) { [void][IO.Directory]::CreateDirectory($need[$i]); Add-LogLine $mkTxt $need[$i] $null }
          # 기록을 먼저 남기고 옮김 (중간에 창을 닫아도 거기까지는 되돌릴 수 있게)
          Add-LogLine $logCsv ((Format-CsvCell $r.From) + ',' + (Format-CsvCell $dst)) '"From","To"'
          [IO.File]::Move($r.From, $dst)
          $done++
        } catch { $failed.Add((NFC ([IO.Path]::GetFileName($r.From))) + '  - ' + (Get-Why $_)) }
      }
      Write-Host ''
      Write-Host ("다 옮겼어요: {0}개" -f $done)
      if ($failed.Count -gt 0) {
        Write-Host ''; Write-Host '옮기지 못한 것 (이유):'
        foreach ($x in $failed) { Write-Host (' - ' + $x) }
      }
      if ($done -gt 0) { Write-Host ''; Write-Host '마음에 안 들면 되돌리기.bat 을 더블클릭하세요.' }
    }
  }
} catch [OperationCanceledException] {
} catch {
  Write-Host ''
  Write-Host ('문제가 생겼어요: ' + (Get-Why $_))
  if ($_.InvocationInfo -and $_.InvocationInfo.ScriptLineNumber) { Write-Host ("  (engine.ps1 {0}번째 줄)" -f $_.InvocationInfo.ScriptLineNumber) }
}
if (-not $NoPause) { Write-Host ''; [void](Read-Host '엔터를 누르면 창이 닫힙니다') }

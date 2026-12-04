# =====================================================================
#  교실 정보 화면(아이패드)으로 주간 시간표 보내기
#  - 이 폴더의 상위 폴더에서 '시간표 작성용(...) week NN.xlsx' 중 최근 2개 주를 읽음
#  - 시트 '1. ...'(주안 작성용)의 CD8:CI14 = 우리 반 시간표, BI5 = 주 날짜
#  - 바뀐 주만 GitHub 저장소의 timetable.json에 올림 → 화면이 자동으로 읽음
#  - 같은 실행에서 매시 한 번(그 시의 25분 이후) GitHub에 '미세먼지 데이터 갱신' 실행을 요청
#    (GitHub 예약 실행이 자주 빠지므로 교실 PC가 대신 깨움. 토큰에 Actions 읽기·쓰기 권한 필요)
#  실행:  -Setup  처음 설정(토큰 저장 + 30분마다 자동 실행 등록)
#         (없음)  지금 한 번 보내기
#  Windows PowerShell 5.1 기준
# =====================================================================
param([switch]$Setup, [switch]$Quiet)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.IO.Compression.FileSystem

$Repo      = 'vimil97-git/classroom-clock'
$JsonPath  = 'timetable.json'
$Folder    = Split-Path -Parent $PSScriptRoot
$Rows      = 9..14                       # 1~6교시
$DayCols   = @('CE','CF','CG','CH','CI') # 월~금
$DateCell  = 'BI5'
$KeepDays  = 28                          # 지난 주 기록은 4주까지만 남김
$TaskName  = 'ClassroomClock-Timetable'
$DataDir   = Join-Path $env:LOCALAPPDATA 'classroom-clock'
$TokenFile = Join-Path $DataDir 'token.dat'
$LogFile   = Join-Path $DataDir 'log.txt'
$AirFile   = Join-Path $DataDir 'air-last.txt'   # 마지막으로 미세먼지 갱신을 요청한 시각
if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir | Out-Null }

function Log([string]$msg) {
  $line = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + $msg
  Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8
  if (-not $Quiet) { Write-Host $msg }
}

# ---------- 토큰 ----------
function Save-Token {
  $sec = Read-Host -AsSecureString 'GitHub 토큰을 붙여넣고 Enter (화면에는 보이지 않습니다)'
  $sec | ConvertFrom-SecureString | Set-Content -LiteralPath $TokenFile
  Log '토큰을 이 PC 사용자 계정에 암호화해 저장했습니다.'
}
function Get-Token {
  if (-not (Test-Path $TokenFile)) { throw '저장된 토큰이 없습니다. 1_처음설정.bat 을 먼저 실행하세요.' }
  $sec = Get-Content -LiteralPath $TokenFile | ConvertTo-SecureString
  $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
  try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) }
  finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
}

# ---------- 엑셀(xlsx) 읽기: 엑셀 없이 zip 안의 XML에서 저장된 값만 읽음 ----------
function Read-Entry($zip, [string]$name) {
  $e = $zip.GetEntry($name)
  if ($null -eq $e) { return $null }
  $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
  try { return $sr.ReadToEnd() } finally { $sr.Close() }
}
function Read-Cells([string]$path, [string[]]$refs) {
  $tmp = Join-Path $env:TEMP ('cc_tt_' + [guid]::NewGuid().ToString('N') + '.xlsx')
  Copy-Item -LiteralPath $path -Destination $tmp   # 엑셀에서 열려 있어도 저장된 내용은 복사됨
  $zip = [IO.Compression.ZipFile]::OpenRead($tmp)
  try {
    [xml]$wb   = Read-Entry $zip 'xl/workbook.xml'
    [xml]$rels = Read-Entry $zip 'xl/_rels/workbook.xml.rels'
    $sheets = @($wb.workbook.sheets.sheet)
    $sh = $sheets | Where-Object { $_.name -like '1.*' } | Select-Object -First 1
    if ($null -eq $sh) { $sh = $sheets[$sheets.Count - 1] }
    $rid = $sh.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $target = (@($rels.Relationships.Relationship) | Where-Object { $_.Id -eq $rid } | Select-Object -First 1).Target
    if ($target.StartsWith('/')) { $target = $target.Substring(1) } else { $target = 'xl/' + $target }

    $ss = New-Object System.Collections.Generic.List[string]
    $sstText = Read-Entry $zip 'xl/sharedStrings.xml'
    if ($sstText) {
      [xml]$sst = $sstText
      foreach ($si in $sst.DocumentElement.ChildNodes) {
        if ($si.LocalName -ne 'si') { continue }
        $s = ''
        foreach ($t in $si.SelectNodes("*[local-name()='t'] | *[local-name()='r']/*[local-name()='t']")) { $s += $t.InnerText }
        $ss.Add($s)
      }
    }

    [xml]$ws = Read-Entry $zip $target
    $want = @{}; foreach ($r in $refs) { $want[$r] = $true }
    $out = @{}
    foreach ($c in $ws.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']/*[local-name()='c']")) {
      $ref = $c.GetAttribute('r')
      if (-not $want.ContainsKey($ref)) { continue }
      $type = $c.GetAttribute('t')
      $v  = $c.SelectSingleNode("*[local-name()='v']")
      $val = ''
      if ($type -eq 's' -and $v) { $val = $ss[[int]$v.InnerText] }
      elseif ($type -eq 'inlineStr') { $is = $c.SelectSingleNode("*[local-name()='is']"); if ($is) { $val = $is.InnerText } }
      elseif ($v) { $val = $v.InnerText }
      $out[$ref] = $val.Trim()
    }
    return $out
  } finally { $zip.Dispose(); Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue }
}

function Get-Week($file, [int]$num) {
  $refs = @($DateCell)
  foreach ($r in $Rows) { foreach ($col in $DayCols) { $refs += ($col + $r) } }
  $cells = Read-Cells $file.FullName $refs
  $title = '' + $cells[$DateCell]
  $m = [regex]::Match($title, '(\d+)\D+?(\d+)')
  if (-not $m.Success) { throw ("날짜를 찾지 못했습니다: " + $file.Name + " " + $DateCell + "='" + $title + "'") }
  $now = Get-Date
  $start = (Get-Date -Year $now.Year -Month ([int]$m.Groups[1].Value) -Day ([int]$m.Groups[2].Value)).Date
  if (($start - $now).TotalDays -gt 180) { $start = $start.AddYears(-1) }
  elseif (($start - $now).TotalDays -lt -180) { $start = $start.AddYears(1) }
  # 새 주 파일을 복사해 만들고 날짜 칸(BI5)을 아직 안 고친 경우: '(NN주)'가 파일의 week 번호와 다르면 그 차이만큼 날짜를 옮김
  $tw = [regex]::Match($title, '\((\d+)')
  if ($tw.Success -and [int]$tw.Groups[1].Value -ne $num) {
    $diff = $num - [int]$tw.Groups[1].Value
    $start = $start.AddDays(7 * $diff)
    Log ("주의: " + $file.Name + " 의 날짜 칸이 " + $tw.Groups[1].Value + "주로 되어 있어 week 번호(" + $num + ") 기준으로 " + (7 * $diff) + "일 옮겨 계산했습니다.")
  }
  $monday = $start.AddDays(-((([int]$start.DayOfWeek) + 6) % 7))
  $days = [ordered]@{}
  for ($d = 0; $d -lt 5; $d++) {
    $list = @()
    foreach ($r in $Rows) { $list += ('' + $cells[$DayCols[$d] + $r]) }
    $days[[string]($d + 1)] = $list
  }
  return [ordered]@{ key = $monday.ToString('yyyy-MM-dd'); week = $num; title = $title; days = $days }
}

function Sig($w) {
  $parts = @()
  foreach ($d in 1..5) { $parts += ((@($w.days."$d") | ForEach-Object { '' + $_ }) -join ',') }
  return ('' + $w.week) + '|' + ('' + $w.title) + '|' + ($parts -join '|')
}

# ---------- GitHub ----------
function Gh([string]$method, [string]$url, $body) {
  $p = @{ Method = $method; Uri = $url; UserAgent = 'classroom-clock-timetable'
          Headers = @{ Authorization = ('Bearer ' + $script:Token) } }
  if ($body) {
    $p.Body = [Text.Encoding]::UTF8.GetBytes(($body | ConvertTo-Json -Depth 4 -Compress))
    $p.ContentType = 'application/json; charset=utf-8'
  }
  return Invoke-RestMethod @p
}

function Send-Timetable {
  $script:Token = Get-Token
  $files = @(Get-ChildItem -LiteralPath $Folder -File -Filter '*.xlsx' |
    Where-Object { $_.Name -notlike '~$*' -and $_.Name -match 'week\s*(\d+)\.xlsx$' } |
    ForEach-Object { [pscustomobject]@{ File = $_; Num = [int]([regex]::Match($_.Name, 'week\s*(\d+)\.xlsx$').Groups[1].Value) } } |
    Sort-Object Num -Descending | Select-Object -First 2)
  if ($files.Count -eq 0) { Log '시간표 엑셀(week NN.xlsx)을 찾지 못했습니다.'; return }

  $api = "https://api.github.com/repos/$Repo/contents/$JsonPath"
  $remote = $null; $sha = $null
  try {
    $r = Gh 'GET' ($api + '?ref=main') $null
    $sha = $r.sha
    $remote = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String(($r.content -replace '\s', ''))) | ConvertFrom-Json
  } catch {
    $code = 0; if ($_.Exception.Response) { $code = [int]$_.Exception.Response.StatusCode }
    if ($code -ne 404) { throw }
  }

  $cut = (Get-Date).Date.AddDays(-$KeepDays).ToString('yyyy-MM-dd')
  $weeks = [ordered]@{}
  if ($remote -and $remote.weeks) {
    foreach ($p in ($remote.weeks.PSObject.Properties | Sort-Object Name)) {
      if ($p.Name -ge $cut) { $weeks[$p.Name] = $p.Value }
    }
  }
  $changed = @()
  foreach ($f in ($files | Sort-Object Num)) {
    $w = Get-Week $f.File $f.Num
    $old = $null; if ($weeks.Contains($w.key)) { $old = $weeks[$w.key] }
    if ($null -eq $old -or (Sig $old) -ne (Sig $w)) {
      $weeks[$w.key] = [ordered]@{ week = $w.week; title = $w.title; days = $w.days }
      $changed += ('' + $w.week + 'wk(' + $w.key + ')')
    }
  }
  if ($changed.Count -eq 0) { Log '변경 없음 — 올리지 않았습니다.'; return }

  $doc = [ordered]@{ updated = (Get-Date -Format 'yyyy-MM-dd HH:mm'); weeks = $weeks }
  $json = $doc | ConvertTo-Json -Depth 6 -Compress
  $body = @{ message = ('timetable: ' + ($changed -join ', ')); branch = 'main'
             content = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($json)) }
  if ($sha) { $body.sha = $sha }
  $null = Gh 'PUT' $api $body
  Log ('올렸습니다: ' + ($changed -join ', '))
}

# ---------- 미세먼지 갱신 요청 (1시간에 한 번) ----------
function Request-AirUpdate([switch]$Force) {
  $now = Get-Date
  if (-not $Force) {
    if ($now.Minute -lt 25) { return }   # 에어코리아 정시 자료가 보통 15~25분 뒤에 나오므로 25분 이후에만
    if (Test-Path $AirFile) {
      $last = [datetime]::MinValue
      if ([datetime]::TryParse((Get-Content -LiteralPath $AirFile -Raw).Trim(), [ref]$last)) {
        # 같은 시(時)의 25분 이후에 이미 요청했으면 건너뜀 → 매시 한 번씩은 반드시 요청
        if ($last.Date -eq $now.Date -and $last.Hour -eq $now.Hour -and $last.Minute -ge 25) { return }
      }
    }
  }
  if (-not $script:Token) { $script:Token = Get-Token }
  $null = Gh 'POST' "https://api.github.com/repos/$Repo/actions/workflows/air.yml/dispatches" @{ ref = 'main' }
  Set-Content -LiteralPath $AirFile -Value ($now.ToString('yyyy-MM-dd HH:mm:ss'))
  Log '미세먼지 갱신을 요청했습니다.'
}

function Register-Task {
  $vbs = Join-Path $PSScriptRoot 'run-hidden.vbs'
  $action = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ('"' + $vbs + '"')
  $trig = New-ScheduledTaskTrigger -Daily -At '07:30'
  $rep  = New-ScheduledTaskTrigger -Once -At '07:30' -RepetitionInterval (New-TimeSpan -Minutes 30) -RepetitionDuration (New-TimeSpan -Hours 11)
  $trig.Repetition = $rep.Repetition
  $set = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 5)
  Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trig -Settings $set -Force | Out-Null
  Log ("자동 실행 등록: 작업 스케줄러 '" + $TaskName + "' (매일 07:30~18:30, 30분마다, 바뀐 경우에만 올림)")
}

$failed = $false
try {
  if ($Setup) { Save-Token; Send-Timetable; Register-Task; Log '설정 완료.' }
  else { Send-Timetable }
} catch {
  Log ('시간표 오류: ' + $_.Exception.Message); $failed = $true
}
try {
  if ($Quiet) { Request-AirUpdate } else { Request-AirUpdate -Force }   # 직접 실행(bat)하면 바로 요청
} catch {
  Log ('미세먼지 갱신 요청 오류: ' + $_.Exception.Message + ' (토큰에 Actions 읽기·쓰기 권한이 있는지 확인)'); $failed = $true
}
if ($failed -and $Quiet) { exit 1 }

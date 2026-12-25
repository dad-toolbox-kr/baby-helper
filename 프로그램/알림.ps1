# 할일.csv를 읽어 오늘 알릴 것을 메일로 보낸다. -Preview: 파일로만 / -Test: 시험 메일 / -Today 2027-01-05: 날짜 바꿔 보기
param([switch]$Preview, [switch]$Test, [string]$Today)
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $dir
$logFile = Join-Path $dir '보낸기록.csv'
$inv = [Globalization.CultureInfo]::InvariantCulture
function Write-Note($m) { Add-Content -LiteralPath (Join-Path $dir '실행기록.txt') -Value ("{0:yyyy-MM-dd HH:mm} {1}" -f (Get-Date), $m) -Encoding UTF8; Write-Output $m }
function Read-Text($p) {
  # 엑셀로 열어 둔 상태에서도 읽는다
  $fs = New-Object IO.FileStream($p, 'Open', 'Read', 'ReadWrite')
  try { $ms = New-Object IO.MemoryStream; $fs.CopyTo($ms); $b = $ms.ToArray() } finally { $fs.Dispose() }
  # 엑셀에서 저장하면 글자 방식이 바뀔 수 있어서 둘 다 읽는다
  try { $t = (New-Object Text.UTF8Encoding($false, $true)).GetString($b) } catch { $t = [Text.Encoding]::GetEncoding(949).GetString($b) }
  $t.TrimStart([char]0xFEFF)
}
function Get-Day($s, $name) {
  $s = "$s".Trim(); if (-not $s) { return $null }
  $d = [datetime]::MinValue
  if ([datetime]::TryParseExact($s, [string[]]@('yyyy-MM-dd','yyyy-M-d','yyyy.MM.dd','yyyy.M.d','yyyy/MM/dd','yyyy/M/d'), $inv, 'None', [ref]$d)) { return $d }
  throw "'$name'의 날짜 '$s'를 읽을 수 없어요. 2027-01-05처럼 적어 주세요."
}
function Esc($s) { [Net.WebUtility]::HtmlEncode("$s") }
try {
  $now = if ($Today) { Get-Day $Today '오늘' } else { (Get-Date).Date }
  $csv = Join-Path $root '할일.csv'; $text = Read-Text $csv
  # 엑셀에서 한글이 깨지지 않게 파일 앞에 표시를 붙여 둔다. 엑셀로 열어 둔 상태면 다음에 한다
  try { if ([IO.File]::ReadAllBytes($csv)[0] -ne 0xEF) { [IO.File]::WriteAllText($csv, $text, (New-Object Text.UTF8Encoding($true))) } } catch { }
  $rows = @($text | ConvertFrom-Csv)
  if ($rows.Count -and -not ($rows[0].PSObject.Properties.Name -contains '상태')) { throw '할일.csv 첫 줄의 칸 이름이 바뀌었어요.' }
  $sent = @{}
  if (Test-Path -LiteralPath $logFile) { Import-Csv -LiteralPath $logFile -Encoding UTF8 | ForEach-Object { $sent[$_.키] = 1 } }
  $new = @()
  foreach ($r in $rows) {
    $name = "$($r.'할 일')".Trim()
    if (-not $name -or "$($r.상태)".Trim() -ne '할 일') { continue }
    $s = Get-Day $r.시작일 $name; $e = Get-Day $r.마감일 $name
    if ($s -and $s -gt $now) { continue }
    $stage = $null; $tag = '지금 할 수 있어요'
    if ($e) {
      $left = ($e - $now).Days
      if ($left -lt 0) { $stage = '지남'; $tag = "마감일이 지났어요. 끝냈으면 완료로 바꿔 주세요" }
      else {
        # 놓친 날이 있어도 지금 단계 하나만 보낸다
        foreach ($k in 0, 1, 3, 7, 14) { if ($left -le $k) { $stage = "$k"; break } }
        if ($stage) { $tag = if ($left -eq 0) { '오늘까지' } else { "$($left)일 남음" } }
      }
    }
    if (-not $stage) { $stage = '시작' }
    $key = "$name|$($r.시작일)|$($r.마감일)|$stage"
    if ($sent[$key]) { continue }
    $new += [pscustomobject]@{ Row = $r; Name = $name; Tag = $tag; Key = $key; Sort = $(if ($e) { $e } else { [datetime]::MaxValue }) }
  }
  $new = @($new | Sort-Object Sort)
  $h = New-Object Text.StringBuilder
  [void]$h.Append("<div style='max-width:560px;font-family:Malgun Gothic,sans-serif;font-size:16px;line-height:1.6;color:#222'><h2 style='margin:0 0 12px'>$($now.ToString('M월 d일', $inv)) 육아 알림</h2>")
  if (-not $new.Count) { [void]$h.Append('<p>오늘 새로 챙길 건 없어요.</p>') }
  foreach ($n in $new) {
    $r = $n.Row
    [void]$h.Append("<div style='border:1px solid #ccc;border-radius:10px;padding:14px;margin:0 0 12px'><b style='color:#c62828'>$(Esc $n.Tag)</b><br><b style='font-size:19px'>$(Esc $n.Name)</b>")
    foreach ($c in @('왜 하는지','왜'), @('마감일','마감'), @('날짜 이유','날짜 이유'), @('어디서','어디서'), @('준비물','준비물')) { $v = "$($r.($c[0]))".Trim(); if ($v) { [void]$h.Append("<br><b>$($c[1]):</b> $(Esc $v)") } }
    $u = "$($r.'공식 주소')".Trim(); if ($u -match '^https?://') { [void]$h.Append("<br><a href='$(Esc $u)'>공식 사이트에서 확인하기</a>") }
    [void]$h.Append('</div>')
  }
  [void]$h.Append("<p style='color:#777;font-size:13px'>다 했으면 할일.csv에서 상태를 '완료'로 바꾸거나 비서에게 말해 주세요. 신청 전에는 공식 사이트에서 한 번 더 확인해 주세요.</p></div>")
  if ($Preview) {
    [IO.File]::WriteAllText((Join-Path $dir '미리보기.html'), "<meta charset='utf-8'>$h", (New-Object Text.UTF8Encoding($false)))
    Write-Output "미리보기를 만들었어요. 알릴 것 $($new.Count)개"; $new | ForEach-Object { Write-Output "- [$($_.Tag)] $($_.Name)" }; exit 0
  }
  if (-not $new.Count -and -not $Test) { Write-Note '알릴 것이 없어서 메일을 보내지 않았어요.'; exit 0 }
  $cfgFile = Join-Path $dir '설정.json'; $pwFile = Join-Path $dir '비밀\앱비밀번호.txt'
  if (-not (Test-Path -LiteralPath $cfgFile) -or -not (Test-Path -LiteralPath $pwFile)) { throw '메일이 아직 연결되지 않았어요. 메일연결.bat을 먼저 열어 주세요.' }
  $cfg = Read-Text $cfgFile | ConvertFrom-Json
  $sec = (Get-Content -LiteralPath $pwFile -Raw).Trim() | ConvertTo-SecureString
  $m = New-Object Net.Mail.MailMessage; $m.From = $cfg.보내는메일
  $to = @($cfg.받는메일); if ($Test) { $to = @($cfg.보내는메일) }
  $to | ForEach-Object { $m.To.Add($_) }
  $m.SubjectEncoding = $m.BodyEncoding = [Text.Encoding]::UTF8; $m.IsBodyHtml = $true; $m.Body = "$h"
  $m.Subject = if ($Test) { '[시험] 육아 비서 메일이 연결됐어요' } elseif ($new.Count -eq 1) { "육아 알림: $($new[0].Name) ($($new[0].Tag))" } else { "육아 알림: $($new[0].Name) 외 $($new.Count - 1)개" }
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  $c = New-Object Net.Mail.SmtpClient($cfg.서버, [int]$cfg.포트); $c.EnableSsl = [bool]$cfg.암호화; $c.Timeout = 30000
  $c.Credentials = New-Object Net.NetworkCredential($cfg.보내는메일, $sec)
  # 켜진 직후에는 인터넷이 늦게 붙을 수 있어서 연결이 안 된 때만 다시 해 본다
  for ($i = 1; ; $i++) {
    try { $c.Send($m); break } catch {
      $x = $_.Exception; $net = $false; while ($x) { if ($x -is [Net.WebException]) { $net = $true }; $x = $x.InnerException }
      if (-not $net -or $i -ge 3) { throw }; Start-Sleep -Seconds 60
    }
  }
  $c.Dispose()
  if (-not $Test) { $new | ForEach-Object { [pscustomobject]@{ 키 = $_.Key; 보낸날 = $now.ToString('yyyy-MM-dd') } } | Export-Csv -LiteralPath $logFile -Append -NoTypeInformation -Encoding UTF8 }
  Write-Note $(if ($Test) { '시험 메일을 보냈어요.' } else { "메일을 보냈어요. $($new.Count)개" })
} catch { Write-Note "실패: $($_.Exception.Message)"; exit 1 }

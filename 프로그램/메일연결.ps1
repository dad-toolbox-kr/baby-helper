# 앱 비밀번호를 이 PC의 이 사용자만 풀 수 있게 잠가서 저장한다
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
Write-Host '육아 비서 메일 연결' ; Write-Host '앱 비밀번호 만드는 곳: https://myaccount.google.com/apppasswords' ; Write-Host ''
$from = (Read-Host '보내고 받을 내 지메일 주소').Trim()
if ($from -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { Write-Host '메일 주소를 다시 확인해 주세요.'; exit 1 }
$pw = Read-Host '앱 비밀번호 16자리 (화면에는 *로 보여요)' -AsSecureString
$plain = (New-Object Net.NetworkCredential('', $pw)).Password -replace '\s', ''
if ($plain.Length -ne 16) { Write-Host '16자리가 아니에요. 구글 비밀번호가 아니라 앱 비밀번호를 넣어 주세요.'; exit 1 }
$null = New-Item -ItemType Directory -Force -Path (Join-Path $dir '비밀')
ConvertTo-SecureString $plain -AsPlainText -Force | ConvertFrom-SecureString | Set-Content -LiteralPath (Join-Path $dir '비밀\앱비밀번호.txt') -Encoding ASCII
$plain = $null
@{ 보내는메일 = $from; 받는메일 = @($from); 서버 = 'smtp.gmail.com'; 포트 = 587; 암호화 = $true } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $dir '설정.json') -Encoding UTF8
Write-Host '' ; Write-Host '저장했어요. 이 창을 닫고 비서에게 "메일 연결했어"라고 해 주세요.'

# 매일 아침 8시 알림 등록. -Remove: 해제
param([switch]$Remove)
$ErrorActionPreference = 'Stop'
$name = '육아비서_아침알림'
if ($Remove) { Unregister-ScheduledTask -TaskName $name -Confirm:$false; Write-Output '예약을 없앴어요.'; exit 0 }
$ps1 = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) '알림.ps1'
$a = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$ps1`""
$t = New-ScheduledTaskTrigger -Daily -At '08:00'
$s = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 10)
$null = Register-ScheduledTask -TaskName $name -Action $a -Trigger $t -Settings $s -Description '육아 비서가 할일.csv를 읽고 메일을 보내요' -Force
Write-Output '매일 아침 8시로 등록했어요. 그때 PC가 꺼져 있었으면 켜고 로그인한 뒤에 보내요. 이 폴더를 옮기면 다시 등록해야 해요.'

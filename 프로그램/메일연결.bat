@echo off
powershell -NoProfile -ExecutionPolicy Bypass -Command "& (Get-ChildItem -LiteralPath '%~dp0.' -Filter *.ps1 | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8) -match 'apppasswords' } | Select-Object -First 1).FullName"
pause

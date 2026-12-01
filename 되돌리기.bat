@echo off
set "SFO_DIR=%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$p=Join-Path $env:SFO_DIR 'engine.ps1'; $b=[IO.File]::ReadAllBytes($p); if($b[0] -ne 239){[IO.File]::WriteAllText($p,[IO.File]::ReadAllText($p),(New-Object Text.UTF8Encoding $true))}"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0engine.ps1" -Undo

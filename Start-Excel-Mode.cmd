@echo off
setlocal
set "WP_EXCEL_DIR=%~dp0"
powershell.exe -NoLogo -NoProfile -Command "$script = Join-Path $env:WP_EXCEL_DIR 'excel-local.ps1'; Start-Process powershell.exe -WindowStyle Hidden -ArgumentList ('-NoLogo -NoProfile -ExecutionPolicy Bypass -STA -File ' + [char]34 + $script + [char]34)"

@echo off
:: Purpose: Install, update or remove the __PRODUCT__ add-in. Double-click to run; no admin needed.
:: Built by scripts/mksetup.ps1 from scripts/setup.ps1 (therepos/excelUI) when a release is made: do not edit.
set "PS_TEMP=%TEMP%\addin-setup-%RANDOM%.ps1"
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$l = [IO.File]::ReadAllLines('%~f0'); $s = [Array]::IndexOf($l, '::__PS_BEGIN__') + 1; [IO.File]::WriteAllLines('%PS_TEMP%', $l[$s..($l.Count - 1)])"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%PS_TEMP%" -Product __PRODUCT__
set "RC=%ERRORLEVEL%"
del /f /q "%PS_TEMP%" >nul 2>&1
exit /b %RC%
::__PS_BEGIN__

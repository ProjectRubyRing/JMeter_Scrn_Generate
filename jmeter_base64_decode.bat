@echo off
rem ===========================================================================
rem  jmeter_base64_decode.bat - launcher for jmeter_base64_decode.ps1 (Windows 11)
rem  Restores files (xlsx etc.) from "<name>_base64.txt" (Base64 text).
rem  Runs the PowerShell script with "-ExecutionPolicy Bypass" for this process
rem  only, so it works even when running .ps1 files is restricted.
rem  Usage: jmeter_base64_decode.bat
rem         jmeter_base64_decode.bat docs\JMeter_Scrn_Usage_Guide_base64.txt
rem         jmeter_base64_decode.bat <folder> [-Recurse]
rem         jmeter_base64_decode.bat -Clipboard -OutFile JMeter_Scrn_Usage_Guide.xlsx
rem         jmeter_base64_decode.bat -Help
rem ===========================================================================
setlocal DisableDelayedExpansion
set "ERRORLEVEL="
set "JB_PS1=%~dp0jmeter_base64_decode.ps1"
if not exist "%JB_PS1%" (
  echo [ERROR] jmeter_base64_decode.ps1 not found: "%JB_PS1%"
  exit /b 1
)
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -STA -File "%JB_PS1%" %*
exit /b %ERRORLEVEL%

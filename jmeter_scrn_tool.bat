@echo off
rem jmeter_scrn_tool.bat - launcher for jmeter_scrn_tool.ps1 (Windows 11 / PowerShell 5.1)
rem Usage: jmeter_scrn_tool.bat init / generate -i input\scrn_definition.xlsx / gui -t output\scrn_test.jmx / manual / controller-guide / help
setlocal DisableDelayedExpansion
set "ERRORLEVEL="
set "JS_PS1=%~dp0jmeter_scrn_tool.ps1"
if not exist "%JS_PS1%" (
  echo [ERROR] jmeter_scrn_tool.ps1 not found: "%JS_PS1%"
  exit /b 1
)
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%JS_PS1%" %*
exit /b %ERRORLEVEL%

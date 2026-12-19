@echo off
rem ===========================================================================
rem  warmup.bat - launcher for warmup.ps1 (Windows 11)
rem  Warm-up before running JMeter: resolves each target host (and connects to
rem  its TCP port, if one is given) with retries, then checks all targets once
rem  more. Then, if requests.txt (or -RequestFile) is given, sends each HTTP
rem  request in it once with curl.exe and checks that it returns status 200.
rem  Exit code: 0 = all checks OK, 1 = a check failed, 2 = usage error.
rem  Runs the PowerShell script with "-ExecutionPolicy Bypass" for this process
rem  only, so it works even when running .ps1 files is restricted.
rem  Usage: warmup.bat app.test.local api.test.local:8443
rem         warmup.bat -TargetFile targets.txt -MaxAttempts 20
rem         warmup.bat -RequestFile requests.txt -SkipCertificateCheck
rem         warmup.bat -Help
rem ===========================================================================
setlocal DisableDelayedExpansion
set "ERRORLEVEL="
set "WU_PS1=%~dp0warmup.ps1"
if not exist "%WU_PS1%" (
  echo [ERROR] warmup.ps1 not found: "%WU_PS1%"
  exit /b 2
)
:scan_args
if "%~1"=="" goto scan_empty
if /i "%~1"=="-Help" goto help
if /i "%~1"=="-h" goto help
if /i "%~1"=="--help" goto help
if "%~1"=="-?" goto help
if "%~1"=="/?" goto help
shift
goto scan_args
:scan_empty
if [%1]==[] goto scan_done
shift
goto scan_args
:scan_done
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%WU_PS1%" %*
exit /b %ERRORLEVEL%

:help
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -Command "Get-Help -Detailed -Name $env:WU_PS1"
exit /b 0

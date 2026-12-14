@echo off
rem ===========================================================================
rem  jmeter_report.bat - launcher for jmeter_report.ps1 (Windows 11)
rem  Creates an Excel report from JMeter results (JTL / CSV / logs / HTML report),
rem  and <report name>_Items.xlsx: the list of tables / charts / items actually
rem  written to that report, with their descriptions.
rem  Runs the PowerShell script with "-ExecutionPolicy Bypass" for this process
rem  only, so it works even when running .ps1 files is restricted.
rem  Usage: jmeter_report.bat
rem         jmeter_report.bat -i result\api_test_20261108_170251
rem         jmeter_report.bat -i results\P1_20261108_170305 -SlowThreshold 800
rem         jmeter_report.bat -MergeZip server1.zip,server2.zip,server3.zip -o output
rem         jmeter_report.bat -Guide
rem         jmeter_report.bat -Help
rem ===========================================================================
setlocal DisableDelayedExpansion
rem Use the process exit code even if the parent defines an ERRORLEVEL variable.
set "ERRORLEVEL="
set "JR_PS1=%~dp0jmeter_report.ps1"
if not exist "%JR_PS1%" (
  echo [ERROR] jmeter_report.ps1 not found: "%JR_PS1%"
  exit /b 1
)
set "JR_PS=powershell.exe"
if defined PROCESSOR_ARCHITEW6432 (
  if exist "%SystemRoot%\SysNative\WindowsPowerShell\v1.0\powershell.exe" (
    set "JR_PS=%SystemRoot%\SysNative\WindowsPowerShell\v1.0\powershell.exe"
  )
)
"%JR_PS%" -NoLogo -NoProfile -ExecutionPolicy Bypass -STA -File "%JR_PS1%" %*
exit /b %ERRORLEVEL%

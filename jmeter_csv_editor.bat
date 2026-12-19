@echo off
rem ===========================================================================
rem  jmeter_csv_editor.bat - launcher for jmeter_csv_editor.ps1 (Windows 11)
rem  Opens the editor for CSV / TSV test data read by JMeter "CSV Data Set Config".
rem  Before saving, the editor reads the data the same way as JMeter 5.6.3 and
rem  shows fix proposals when the values would not be set to the variables.
rem  Supports GUI editing, auto-adding rows and bulk-updating existing columns
rem  (sequence, prefix+sequence, random string, repeating list, repeating range),
rem  folder CSV data distribution analysis to styled Excel (.xlsx),
rem  and non-GUI CLI check / batch data generation.
rem  Runs the PowerShell script with "-ExecutionPolicy Bypass" for this process
rem  only, so it works even when running .ps1 files is restricted.
rem  Usage: jmeter_csv_editor.bat                        (open the editor)
rem         jmeter_csv_editor.bat output\data\testdata.csv
rem                                   (open a file; drag and drop onto this file also works)
rem         jmeter_csv_editor.bat -Check output\data\testdata.csv [-Jmx output\api_test.jmx]
rem                                   (check only, no window; exit code 0 / 1 / 2 / 3)
rem         jmeter_csv_editor.bat -Analyze output\stb4\data [-OutPath report.xlsx]
rem                                   (analyze CSV data distributions under folder and export Excel)
rem         jmeter_csv_editor.bat -AutoAdd output\data\testdata.csv -Column 1 -Pattern seq -Count 100
rem         jmeter_csv_editor.bat -UpdateColumn output\data\testdata.csv -Column 2 -Pattern random -Length 12
rem         jmeter_csv_editor.bat -Help
rem ===========================================================================
setlocal DisableDelayedExpansion
set "ERRORLEVEL="
set "JCE_PS1=%~dp0jmeter_csv_editor.ps1"
if not exist "%JCE_PS1%" (
  echo [ERROR] jmeter_csv_editor.ps1 not found: "%JCE_PS1%"
  pause
  exit /b 1
)
set "JCE_CONSOLE=0"
:scan_args
if "%~1"=="" goto scan_empty
if /i "%~1"=="-Check" set "JCE_CONSOLE=1"
if /i "%~1"=="-Analyze" set "JCE_CONSOLE=1"
if /i "%~1"=="-AutoAdd" set "JCE_CONSOLE=1"
if /i "%~1"=="-UpdateColumn" set "JCE_CONSOLE=1"
if /i "%~1"=="-Help" set "JCE_CONSOLE=1"
if /i "%~1"=="-h" set "JCE_CONSOLE=1"
if /i "%~1"=="--help" set "JCE_CONSOLE=1"
if /i "%~1"=="-?" set "JCE_CONSOLE=1"
if "%~1"=="/?" set "JCE_CONSOLE=1"
shift
goto scan_args

:scan_empty
if [%1]==[] goto scan_done
shift
goto scan_args

:scan_done
set "JCE_PS=powershell.exe"
if defined PROCESSOR_ARCHITEW6432 (
  if exist "%SystemRoot%\SysNative\WindowsPowerShell\v1.0\powershell.exe" (
    set "JCE_PS=%SystemRoot%\SysNative\WindowsPowerShell\v1.0\powershell.exe"
  )
)
if "%JCE_CONSOLE%"=="1" goto console

rem Window mode: start PowerShell in its own hidden console and return at once
rem (errors are shown in a dialog and written to %APPDATA%\JMeterCsvEditor\error.log)
start "" "%JCE_PS%" -NoLogo -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%JCE_PS1%" %*
exit /b 0

:console
"%JCE_PS%" -NoLogo -NoProfile -ExecutionPolicy Bypass -STA -File "%JCE_PS1%" %*
exit /b %ERRORLEVEL%

@echo off
rem ---------------------------------------------------------------------------
rem  run_import.cmd - update this clone, then run import_hosts.vbs in SecureCRT.
rem
rem  Usage:
rem    run_import.cmd [C:\path\hosts.csv] [option ...]
rem
rem  The CSV is optional; without it, JCL-Sandbox-Resources.csv next to this
rem  file is used. Options are passed to the script as /ARG values:
rem    quiet exit dryrun private nocreate hostvm "folder=Name"
rem  (quote "folder=Name", because cmd splits arguments at "=").
rem
rem  For Task Scheduler use:  run_import.cmd C:\path\hosts.csv quiet exit
rem
rem  Environment overrides:
rem    SCRT_EXE     full path to SecureCRT.exe
rem    SCRT_NOPULL  set to 1 to skip "git pull"
rem
rem  Progress is logged to run_import.log next to this file.
rem ---------------------------------------------------------------------------
setlocal EnableExtensions

set "REPO=%~dp0"
set "REPO=%REPO:~0,-1%"
set "LOG=%REPO%\run_import.log"
set "SCRIPT=%REPO%\import_hosts.vbs"

call :log ==== run_import started

rem ---- CSV: first argument if it ends in .csv, else the default next to this file
if /i "%~x1"==".csv" (
    set "CSV=%~f1"
    shift
) else (
    set "CSV=%REPO%\JCL-Sandbox-Resources.csv"
)
if not exist "%CSV%" (
    call :log ERROR CSV not found: "%CSV%"
    echo CSV not found: "%CSV%"
    exit /b 2
)

rem ---- SecureCRT.exe
if defined SCRT_EXE (
    set "EXE=%SCRT_EXE%"
    goto :haveexe
)
set "EXE=%ProgramFiles%\VanDyke Software\SecureCRT\SecureCRT.exe"
if exist "%EXE%" goto :haveexe
set "EXE=%ProgramFiles(x86)%\VanDyke Software\SecureCRT\SecureCRT.exe"
if exist "%EXE%" goto :haveexe
call :log ERROR SecureCRT.exe not found; set SCRT_EXE to its full path
echo SecureCRT.exe not found. Set SCRT_EXE to its full path.
exit /b 3
:haveexe
if not exist "%EXE%" (
    call :log ERROR SCRT_EXE does not exist: "%EXE%"
    echo SCRT_EXE does not exist: "%EXE%"
    exit /b 3
)

rem ---- git pull (a failure is logged, and the current copy still runs)
if "%SCRT_NOPULL%"=="1" goto :pulled
where git >nul 2>&1
if errorlevel 1 (
    call :log WARNING git not found on PATH; running the current copy
    goto :pulled
)
git -C "%REPO%" pull --ff-only >>"%LOG%" 2>&1
if errorlevel 1 call :log WARNING git pull failed; running the current copy
:pulled

rem ---- build the /ARG list: CSV first, then every remaining option
set ARGS=/ARG "%CSV%"
:nextarg
if "%~1"=="" goto :run
set ARGS=%ARGS% /ARG "%~1"
shift
goto :nextarg

:run
call :log running "%EXE%" /SCRIPT "%SCRIPT%" %ARGS%
rem start returns at once, so the task never hangs if SecureCRT stays open.
start "" "%EXE%" /SCRIPT "%SCRIPT%" %ARGS%
exit /b 0

:log
>>"%LOG%" echo %DATE% %TIME%  %*
exit /b 0

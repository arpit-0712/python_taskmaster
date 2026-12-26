@echo off
REM Native Windows Command Prompt launcher.
REM Delayed expansion is required so errorlevel is re-evaluated inside blocks.
setlocal enabledelayedexpansion
where python >nul 2>nul
if !errorlevel!==0 (
    python "%~dp0run.py" %*
    exit /b !errorlevel!
)
where py >nul 2>nul
if !errorlevel!==0 (
    py "%~dp0run.py" %*
    exit /b !errorlevel!
)
echo [error] Python 3.11+ is required but was not found on PATH.
exit /b 1

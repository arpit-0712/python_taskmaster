@echo off
REM Native Windows Command Prompt launcher.
setlocal
where python >nul 2>nul
if %errorlevel%==0 (
    python "%~dp0run.py" %*
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        py "%~dp0run.py" %*
    ) else (
        echo [error] Python 3.11+ is required but was not found on PATH.
        exit /b 1
    )
)
exit /b %errorlevel%

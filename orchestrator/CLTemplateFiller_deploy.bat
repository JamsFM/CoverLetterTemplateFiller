@echo off
setlocal

for %%I in ("%~dp0..") do set "APP_ROOT=%%~fI"

set "UV_EXE="
where uv >nul 2>&1
if not errorlevel 1 set "UV_EXE=uv"

if not defined UV_EXE (
    where winget >nul 2>&1
    if errorlevel 1 (
        echo winget is required to install uv. Install uv, then run this script again.
        exit /b 127
    )

    echo Installing uv...
    winget install --id=astral-sh.uv -e --accept-source-agreements --accept-package-agreements
    if errorlevel 1 (
        echo uv installation failed.
        exit /b 1
    )

    set "PATH=%PATH%;%USERPROFILE%\.local\bin;%LOCALAPPDATA%\Microsoft\WinGet\Links"
    if exist "%USERPROFILE%\.local\bin\uv.exe" set "UV_EXE=%USERPROFILE%\.local\bin\uv.exe"
    if not defined UV_EXE if exist "%LOCALAPPDATA%\Microsoft\WinGet\Links\uv.exe" set "UV_EXE=%LOCALAPPDATA%\Microsoft\WinGet\Links\uv.exe"
    if not defined UV_EXE (
        where uv >nul 2>&1
        if not errorlevel 1 set "UV_EXE=uv"
    )

    if not defined UV_EXE (
        echo uv was installed, but could not be found in this terminal.
        echo Open a new terminal and run this deployment script again.
        exit /b 127
    )
)

echo Syncing project dependencies...
"%UV_EXE%" sync --project "%APP_ROOT%"
if errorlevel 1 (
    echo Project setup failed.
    exit /b 1
)

echo Project setup completed. Run orchestrator\CLTemplateFiller_run.bat to start the app.
exit /b 0

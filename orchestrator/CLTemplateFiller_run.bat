@echo off
setlocal

for %%I in ("%~dp0..") do set "APP_ROOT=%%~fI"

where uv >nul 2>&1
if errorlevel 1 (
    echo uv is required. Install it with: winget install --id=astral-sh.uv -e
    exit /b 127
)

uv run --project "%APP_ROOT%" python "%APP_ROOT%\src\CoverLetterTemplateFiller.py" %*
exit /b %errorlevel%
@echo off
setlocal
set "PROJECT_ROOT=%~dp0"

if exist "%PROJECT_ROOT%\.venv\Scripts\python.exe" (
    "%PROJECT_ROOT%\.venv\Scripts\python.exe" -m image2pdf_tool.app
) else (
    python -m image2pdf_tool.app
)

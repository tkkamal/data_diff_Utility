@echo off
setlocal

cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
) else (
    set "PYTHON_EXE=python"
)

echo Starting CSV Diff UI...
echo.
"%PYTHON_EXE%" -m streamlit run "%~dp0streamlit_app.py"

endlocal

@echo off
setlocal

cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
) else (
    echo Project virtual environment not found. Falling back to system Python.
    set "PYTHON_EXE=python"
)

echo Using Python: %PYTHON_EXE%

"%PYTHON_EXE%" -c "import streamlit, xlsxwriter, polars, typer, rich" >nul 2>&1
if errorlevel 1 (
    echo Installing missing dependencies...
    "%PYTHON_EXE%" -m pip install -r "%~dp0requirements.txt"
    if errorlevel 1 (
        echo.
        echo Failed to install dependencies. Please run manually:
        echo "%PYTHON_EXE%" -m pip install -r "%~dp0requirements.txt"
        pause
        exit /b 1
    )
)

echo Starting CSV Diff UI...
echo.
"%PYTHON_EXE%" -m streamlit run "%~dp0streamlit_app.py"

endlocal

@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    where py >nul 2>nul
    if not errorlevel 1 (
        py -3 -m venv .venv
    ) else (
        python -m venv .venv
    )
    if errorlevel 1 (
        echo Python 3 is required. Install Python 3 and enable the PATH option, then try again.
        pause
        exit /b 1
    )
)
if not exist ".venv\dependencies-installed.txt" (
    .venv\Scripts\python.exe -m pip install -r requirements.txt
    if errorlevel 1 (
        echo Could not install the required packages.
        pause
        exit /b 1
    )
    type nul > .venv\dependencies-installed.txt
)
start "Ipotek PDF Excel" .venv\Scripts\pythonw.exe app.py
endlocal

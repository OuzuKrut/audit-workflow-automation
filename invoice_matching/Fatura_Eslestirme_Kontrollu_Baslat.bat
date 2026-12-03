@echo off
setlocal
cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" "main.py"
) else (
    py "main.py"
)

if errorlevel 1 (
    echo.
    echo Program baslatilamadi. requirements.txt ve Python kurulumunu kontrol edin.
    pause
)

endlocal
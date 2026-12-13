@echo off
setlocal
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" goto install
where python >nul 2>&1
if not errorlevel 1 (
    python -m venv .venv
) else (
    py -3 -m venv .venv
)
if errorlevel 1 goto fail
:install
if not exist ".venv\.requirements_ok" (
    echo Installing dependencies. Internet is required on first run.
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 goto fail
    type nul > ".venv\.requirements_ok"
)
where cargo >nul 2>&1
if not errorlevel 1 (
    cargo build --release --locked --manifest-path native\Cargo.toml --target-dir native\target
    if errorlevel 1 echo Could not build the Rust scanner. Excel scanning can use the Python reader.
)
".venv\Scripts\python.exe" app.py
if errorlevel 1 goto fail
exit /b 0
:fail
echo Error. Install Python 3.11-3.13 with Tcl/Tk and PATH enabled, then retry.
pause
exit /b 1

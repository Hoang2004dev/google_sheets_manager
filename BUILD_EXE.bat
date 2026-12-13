@echo off
setlocal
cd /d "%~dp0"
cargo build --release --locked --manifest-path native\Cargo.toml --target-dir native\target
if errorlevel 1 goto fail
if exist ".venv\Scripts\python.exe" goto install
where python >nul 2>&1
if not errorlevel 1 (
    python -m venv .venv
) else (
    py -3 -m venv .venv
)
if errorlevel 1 goto fail
:install
".venv\Scripts\python.exe" -m pip install -r requirements.txt "pyinstaller>=6.12,<7"
if errorlevel 1 goto fail
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onedir --windowed --name ExcelSheetsManager --collect-all googleapiclient --collect-all google_auth_oauthlib --collect-data certifi --hidden-import xlrd --add-binary "%~dp0native\target\release\excel-scan.exe:." app.py
if errorlevel 1 goto fail
echo Built: dist\ExcelSheetsManager\ExcelSheetsManager.exe
 echo Keep the entire dist\ExcelSheetsManager folder when distributing.
pause
exit /b 0
:fail
echo Build failed. Check the output above and verify Rust stable and MSVC Build Tools are available.
pause
exit /b 1

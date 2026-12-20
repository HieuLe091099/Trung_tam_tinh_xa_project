@echo off
setlocal

set "ROOT=%~dp0"
set "BUILD_ROOT=%LOCALAPPDATA%\TrungTamTinhXaBuild"
set "VENV_PY=%BUILD_ROOT%\venv\Scripts\python.exe"
set "DIST_DIR=%ROOT%dist"

if not exist "%BUILD_ROOT%" mkdir "%BUILD_ROOT%"
if not exist "%VENV_PY%" (
    py -3 -m venv "%BUILD_ROOT%\venv"
    if errorlevel 1 goto :error
)

"%VENV_PY%" -m pip install -r "%ROOT%requirements.txt" pyinstaller
if errorlevel 1 goto :error

"%VENV_PY%" -m PyInstaller --noconfirm --clean --onefile ^
    --name TrungTamTinhXa ^
    --specpath "%BUILD_ROOT%\spec" ^
    --workpath "%BUILD_ROOT%\work" ^
    --distpath "%DIST_DIR%" ^
    --add-data "%ROOT%app\templates;app\templates" ^
    --add-data "%ROOT%app\static;app\static" ^
    "%ROOT%run.py"
if errorlevel 1 goto :error

if not exist "%DIST_DIR%\data" mkdir "%DIST_DIR%\data"
if not exist "%DIST_DIR%\data\excel" mkdir "%DIST_DIR%\data\excel"
if not exist "%DIST_DIR%\data\backup_excel" mkdir "%DIST_DIR%\data\backup_excel"

if not exist "%DIST_DIR%\data\tinh_xa.db" (
    if not exist "%ROOT%data\tinh_xa.db" (
        echo Missing source database: "%ROOT%data\tinh_xa.db"
        goto :error
    )
    copy "%ROOT%data\tinh_xa.db" "%DIST_DIR%\data\tinh_xa.db" > nul
    if errorlevel 1 goto :error
)

if not exist "%DIST_DIR%\data\excel\DanhSachTrungTamTinhXa_2026_09_01.xlsm" (
    if not exist "%ROOT%data\excel\DanhSachTrungTamTinhXa_2026_09_01.xlsm" (
        echo Missing source Excel workbook.
        goto :error
    )
    copy "%ROOT%data\excel\DanhSachTrungTamTinhXa_2026_09_01.xlsm" "%DIST_DIR%\data\excel\DanhSachTrungTamTinhXa_2026_09_01.xlsm" > nul
    if errorlevel 1 goto :error
)

echo.
echo Build complete: "%DIST_DIR%\TrungTamTinhXa.exe"
echo Keep the data folder beside the EXE. It contains the database and Excel workbook.
pause
exit /b 0

:error
echo.
echo Build failed. Review the error above and try again.
pause
exit /b 1

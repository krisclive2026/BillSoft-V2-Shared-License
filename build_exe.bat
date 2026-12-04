@echo off
setlocal
cd /d "%~dp0"

echo ============================================
echo          BillSoft Windows EXE Builder
echo ============================================

where py >nul 2>nul
if errorlevel 1 (
    echo Python launcher was not found. Install Python 3.13 and try again.
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    py -3.13 -m venv .venv
    if errorlevel 1 goto :error
)

call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
if errorlevel 1 goto :error

python -m pip install pyinstaller tkcalendar pywin32 reportlab cryptography openpyxl pillow
if errorlevel 1 goto :error

python -m py_compile BILLSOFT.py excel_db3.py licensing.py
if errorlevel 1 goto :error

if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
python -m PyInstaller --clean --noconfirm BillSoft.spec
if errorlevel 1 goto :error

echo.
echo BUILD COMPLETE: dist\BillSoft\BillSoft.exe
echo Copy the entire dist\BillSoft folder to the target PC.
echo Do not copy only the EXE by itself.
pause
exit /b 0

:error
echo.
echo BUILD FAILED. Read the error shown above.
pause
exit /b 1

@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist "word_to_excel.py" (
  echo [ERROR] word_to_excel.py not found in this folder.
  echo If the download was renamed, e.g. "word_to_excel (1).py", rename it to word_to_excel.py
  pause
  exit /b 1
)

set "PY=py"
where py >nul 2>nul || set "PY=%LOCALAPPDATA%\Python\pythoncore-3.15-64\python.exe"

taskkill /f /im WordToExcel.exe >nul 2>nul
del /f /q "WordToExcel.exe" >nul 2>nul
if exist "WordToExcel.exe" (
  echo [ERROR] Old WordToExcel.exe cannot be deleted. Close it and try again.
  pause
  exit /b 1
)

echo [1/2] Installing packages...
"%PY%" -m pip install --upgrade python-docx openpyxl pillow pyinstaller
if errorlevel 1 goto fail

echo [2/2] Building WordToExcel.exe ...
"%PY%" -m PyInstaller --onefile --windowed --noconfirm --clean --name WordToExcel word_to_excel.py
if errorlevel 1 goto fail

copy /y "dist\WordToExcel.exe" "WordToExcel.exe" >nul
if errorlevel 1 goto fail
rmdir /s /q build dist >nul 2>nul
del /q WordToExcel.spec >nul 2>nul
echo.
echo Done! New WordToExcel.exe is in: %~dp0
pause
exit /b 0

:fail
echo.
echo Build failed. Please screenshot this window.
pause
exit /b 1

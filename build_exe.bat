@echo off
REM ------------------------------------------------------------------
REM Builds WazingasMailMigrator.exe from mail_migrator.py (run this on Windows).
REM Needs Python from python.org (tick "Add python.exe to PATH" when installing).
REM Keep this file and mail_migrator.py in the same folder.
REM ------------------------------------------------------------------
cd /d "%~dp0"

py -m pip install --upgrade pip
py -m pip install pyinstaller openpyxl
if errorlevel 1 goto :fail

py -m PyInstaller --onefile --console --name WazingasMailMigrator mail_migrator.py
if errorlevel 1 goto :fail

echo.
echo ================================================================
echo  Done! Your program is:  dist\WazingasMailMigrator.exe
echo  Double-click it to run. It saves its progress and the failed-
echo  emails spreadsheet in the same folder as the .exe.
echo ================================================================
pause
exit /b 0

:fail
echo.
echo Something went wrong - see the messages above.
pause
exit /b 1

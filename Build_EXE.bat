@echo off
setlocal
cd /d "%~dp0"
py -m venv .buildenv || goto fail
".buildenv\Scripts\python.exe" -m pip install --upgrade pip || goto fail
".buildenv\Scripts\python.exe" -m pip install openpyxl pyinstaller || goto fail
".buildenv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed --name MasterList masterlist.py || goto fail
echo Build complete: dist\MasterList.exe
pause
exit /b 0
:fail
echo Build failed. Review the error above.
pause
exit /b 1

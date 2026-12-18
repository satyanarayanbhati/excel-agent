@echo off
REM Builds dist\ExcelAgent\ExcelAgent.exe (and an installer if Inno Setup 6 is installed).
REM Run on Windows from the project folder, with Python 3.12 installed from python.org.
cd /d "%~dp0\.."
py -3.12 -m venv .build-venv || python -m venv .build-venv
.build-venv\Scripts\python -m pip install --upgrade pip
.build-venv\Scripts\pip install -r requirements-build.txt
.build-venv\Scripts\pyinstaller --noconfirm --clean ExcelAgent.spec
powershell -NoProfile -Command "Compress-Archive -Force -Path dist\ExcelAgent\* -DestinationPath dist\Excel-Agent-windows.zip"
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" (
  "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" scripts\installer.iss
)
echo Done. See the dist folder.

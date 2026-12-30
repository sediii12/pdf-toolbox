@echo off
rem Makes installer\PDFToolbox-Setup-1.3.exe, then deletes everything it used on the way.
cd /d "%~dp0"
set "ENV=%TEMP%\pdftoolbox-build"
py -m venv "%ENV%" || goto fail
"%ENV%\Scripts\python.exe" -m pip install --no-cache-dir -r requirements.txt || goto fail
"%ENV%\Scripts\python.exe" -m PyInstaller --noconfirm --clean build.spec || goto fail
set "ISCC="
for %%D in ("%ProgramFiles%\Inno Setup 7" "%ProgramFiles(x86)%\Inno Setup 7" "%LOCALAPPDATA%\Programs\Inno Setup 7" "%ProgramFiles(x86)%\Inno Setup 6" "%LOCALAPPDATA%\Programs\Inno Setup 6") do if exist "%%~D\ISCC.exe" set "ISCC=%%~D\ISCC.exe"
if not defined ISCC goto noinno
"%ISCC%" installer.iss || goto fail
rmdir /s /q build dist "%ENV%"
explorer installer
pause
exit /b
:noinno
echo Inno Setup was not found. Install it, then run build.bat again.
pause
exit /b 1
:fail
echo Build failed. Copy the error text above and send it to me.
pause
exit /b 1

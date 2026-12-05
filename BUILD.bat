@echo off
setlocal
cd /d "%~dp0"
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
if not exist "%VSWHERE%" goto fail
for /f "usebackq delims=" %%I in (`"%VSWHERE%" -latest -products * -requires Microsoft.Component.MSBuild -find MSBuild\**\Bin\MSBuild.exe`) do if not defined MSBUILD_EXE set "MSBUILD_EXE=%%I"
if not defined MSBUILD_EXE goto fail
powershell -NoProfile -File "%~dp0Restore-WebView2.ps1"
if errorlevel 1 goto fail
"%MSBUILD_EXE%" JobstarDesk.vcxproj /p:Configuration=Release /p:Platform=x64 /m
if errorlevel 1 goto fail
echo Build completed. Open the x64\Release folder.
pause
exit /b 0
:fail
echo Build failed. See the message above and README.md.
pause
exit /b 1

@echo off
setlocal
cd /d "%~dp0"
if not exist "JobstarDesk.vcxproj" (
    echo Put this BUILD.bat next to JobstarDesk.vcxproj.
    goto fail
)
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
if not exist "%VSWHERE%" goto fail
for /f "usebackq delims=" %%I in (`"%VSWHERE%" -latest -products * -requires Microsoft.Component.MSBuild -find MSBuild\**\Bin\MSBuild.exe`) do if not defined MSBUILD_EXE set "MSBUILD_EXE=%%I"
if not defined MSBUILD_EXE goto fail
set "WV_VERSION=1.0.2903.40"
set "WV_CACHE=%LOCALAPPDATA%\JobstarDesk\packages"
set "WV_ROOT=%WV_CACHE%\Microsoft.Web.WebView2.%WV_VERSION%"
set "WV_HEADER=build\native\include\WebView2.h"
set "WV_LIB=build\native\x64\WebView2LoaderStatic.lib"
if exist "%WV_ROOT%\%WV_HEADER%" if exist "%WV_ROOT%\%WV_LIB%" goto build

set "WV_CURL=%SystemRoot%\System32\curl.exe"
set "WV_TAR=%SystemRoot%\System32\tar.exe"
if not exist "%WV_CURL%" (
    echo Windows curl.exe was not found. Restore the WebView2 NuGet SDK to the JobstarDesk package cache first.
    goto fail
)
if not exist "%WV_TAR%" (
    echo Windows tar.exe was not found. Restore the WebView2 NuGet SDK to the JobstarDesk package cache first.
    goto fail
)
if not exist "%WV_CACHE%\" mkdir "%WV_CACHE%"
set "WV_STAGE=%WV_CACHE%\webview2-restore-%RANDOM%-%RANDOM%"
mkdir "%WV_STAGE%"
if errorlevel 1 goto fail
echo Downloading Microsoft WebView2 SDK %WV_VERSION% from NuGet...
"%WV_CURL%" --fail --show-error --silent --location --proto "=https" --proto-redir "=https" --retry 2 --connect-timeout 20 --max-time 180 --output "%WV_STAGE%\sdk.zip" "https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/%WV_VERSION%/microsoft.web.webview2.%WV_VERSION%.nupkg"
if errorlevel 1 goto restore_failed
mkdir "%WV_STAGE%\sdk"
if errorlevel 1 goto restore_failed
"%WV_TAR%" -xf "%WV_STAGE%\sdk.zip" -C "%WV_STAGE%\sdk"
if errorlevel 1 goto restore_failed
if not exist "%WV_STAGE%\sdk\%WV_HEADER%" goto restore_failed
if not exist "%WV_STAGE%\sdk\%WV_LIB%" goto restore_failed
xcopy "%WV_STAGE%\sdk\*" "%WV_ROOT%\" /E /I /Y /Q >nul
if errorlevel 1 goto restore_failed
rmdir /s /q "%WV_STAGE%"
goto build

:restore_failed
echo WebView2 restore failed. Check the download and extraction messages above.
rmdir /s /q "%WV_STAGE%"
goto fail

:build
"%MSBUILD_EXE%" JobstarDesk.vcxproj /p:Configuration=Release /p:Platform=x64 %* /m
if errorlevel 1 goto fail
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-WebUpdateConfig.ps1"
if errorlevel 1 echo Web update settings could not be installed. The application build succeeded.
echo Build completed. Open the x64\Release folder.
pause
exit /b 0
:fail
echo Build failed. See the message above and README.md.
pause
exit /b 1

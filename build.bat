@echo off
setlocal
cd /d "%~dp0"

rem Builds DesktopIconPositions.exe with the VB compiler that ships with Windows.
rem No Visual Studio or SDK is needed.

set "VBC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\vbc.exe"
if not exist "%VBC%" (
    echo vbc.exe was not found at:
    echo   %VBC%
    echo This needs 64-bit Windows with .NET Framework 4.x.
    if not defined CI pause
    exit /b 1
)

set "ICON="
if exist "DesktopIconPositions.ico" set "ICON=/win32icon:DesktopIconPositions.ico"
set "MANIFEST="
if exist "app.manifest" set "MANIFEST=/win32manifest:app.manifest"

echo Building DesktopIconPositions.exe ...
"%VBC%" /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 %ICON% %MANIFEST% ^
    /out:DesktopIconPositions.exe ^
    /reference:System.dll,System.Core.dll,System.Drawing.dll,System.Windows.Forms.dll,System.Web.Extensions.dll ^
    DesktopIconPositions.vb

if errorlevel 1 (
    echo.
    echo BUILD FAILED. Please copy the error lines above and send them back.
    if not defined CI pause
    exit /b 1
)

echo.
echo Done: DesktopIconPositions.exe
if not defined CI pause
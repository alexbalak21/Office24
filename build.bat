@echo off
cd /d "%~dp0"

:: csc.exe ships with Windows (.NET Framework 4.x) - no Visual Studio needed
set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"

:: Optional icon: put icon.ico next to this file
set "ICON="
if exist icon.ico set "ICON=/win32icon:icon.ico"

"%CSC%" /nologo /target:winexe /optimize+ /platform:anycpu ^
  /win32manifest:app.manifest %ICON% ^
  /reference:System.dll /reference:System.Core.dll ^
  /reference:System.Windows.Forms.dll /reference:System.Drawing.dll ^
  /out:Office2024.exe App.cs

if errorlevel 1 (
    echo.
    echo BUILD FAILED
) else (
    echo.
    echo Built Office2024.exe
)
pause

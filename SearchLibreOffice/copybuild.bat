@echo off
setlocal

REM Usage: copybuild.bat <Configuration> <TargetFramework> "<TargetDir>"
set "CONFIG=%~1"
if "%CONFIG%"=="" set "CONFIG=Debug"

REM Source: the real output folder from MSBuild, else the classic layout
set "SOURCE=%~3"
if "%SOURCE%"=="" set "SOURCE=%~dp0bin\x64\%CONFIG%\%~2"

REM Target: adjust this line to your new main app folder
set "PLUGINDIR=%~dp0..\..\AdiFindInFiles\AdiFindInFiles\PlugIns"

for %%i in ("%~dp0.") do set "PROJECTNAME=%%~nxi"
set "DEST=%PLUGINDIR%\%PROJECTNAME%"

REM A trailing backslash would break the quoted robocopy arguments
if "%SOURCE:~-1%"=="\" set "SOURCE=%SOURCE:~0,-1%"

if not exist "%SOURCE%" (
    echo [ERROR] source missing: %SOURCE%
    exit /b 1
)

echo [INFO] %SOURCE%
echo [INFO]   -^> %DEST%

REM PlugInBase belongs to the main app, pdb files only in debug
set "XF=PlugInBase.*"
if /I "%CONFIG%"=="Release" set "XF=%XF% *.pdb"

robocopy "%SOURCE%" "%DEST%" /E /XF %XF% /NFL /NDL /NJH /NJS /NP
REM robocopy returns 0-7 for success, 8 and more for errors
if errorlevel 8 (
    echo [ERROR] copy failed
    exit /b 1
)

echo [DONE] Copy complete.
exit /b 0
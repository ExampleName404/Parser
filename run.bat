@echo off
setlocal
cd /d "%~dp0"

set "EXE=src\Parser.UI\bin\Debug\net472\Parser.UI.exe"
set "MSBUILD=C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe"

if not exist "%EXE%" (
    if not exist "%MSBUILD%" (
        echo [run.bat] Parser.UI.exe not found and MSBuild not found at:
        echo   %MSBUILD%
        echo Build Parser.sln in Visual Studio 2022 first.
        pause
        exit /b 1
    )
    echo [run.bat] Building Parser.sln...
    "%MSBUILD%" Parser.sln /p:Configuration=Debug /v:minimal /nologo
    if errorlevel 1 (
        echo [run.bat] Build failed.
        pause
        exit /b 1
    )
)

start "" "%EXE%"
endlocal

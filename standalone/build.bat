@echo off
setlocal
cd /d "%~dp0"

where g++ >nul 2>nul
if %errorlevel% neq 0 (
    if exist "C:\msys64\ucrt64\bin\g++.exe" (
        set "PATH=C:\msys64\ucrt64\bin;%PATH%"
    ) else if exist "C:\msys64\mingw64\bin\g++.exe" (
        set "PATH=C:\msys64\mingw64\bin;%PATH%"
    ) else (
        echo Error: g++ not found in PATH or C:\msys64\ucrt64\bin.
        pause
        exit /b 1
    )
)

echo Compiling resources...
windres src\resource.rc -O coff -o src\resource.o
if %errorlevel% neq 0 (
    echo Resource compilation failed.
    pause
    exit /b %errorlevel%
)

echo Building SGL_Tools_Suite.exe...
taskkill /f /im SGL_Tools_Suite.exe >nul 2>nul
g++ -std=c++17 -O2 -Wall -Wextra -mwindows -municode -static -static-libgcc -static-libstdc++ ^
    src\xlsx.cpp src\engines.cpp src\module_registry.cpp src\main.cpp src\resource.o ^
    -o SGL_Tools_Suite.exe ^
    -lz -lcomctl32 -lcomdlg32 -lgdi32 -luser32 -lshell32
if %errorlevel% neq 0 (
    echo Build failed.
    pause
    exit /b %errorlevel%
)

echo Built SGL_Tools_Suite.exe successfully.

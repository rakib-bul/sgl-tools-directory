@echo off
setlocal

where g++ >nul 2>nul
if %errorlevel% neq 0 (
    if exist "C:\msys64\ucrt64\bin\g++.exe" (
        set "PATH=C:\msys64\ucrt64\bin;%PATH%"
    ) else (
        echo Error: g++ not found in PATH or C:\msys64\ucrt64\bin.
        exit /b 1
    )
)

pushd "%~dp0standalone"
if %errorlevel% neq 0 exit /b 1

windres src\resource.rc -O coff -o src\resource.o
if %errorlevel% neq 0 (
    popd
    exit /b %errorlevel%
)

g++ -std=c++17 -O2 -Wall -Wextra -mwindows -municode -static -static-libgcc -static-libstdc++ ^
    src\xlsx.cpp src\engines.cpp src\main.cpp src\resource.o ^
    -o SGL_Tools_Suite.exe ^
    -lz -lcomctl32 -lcomdlg32 -lgdi32 -luser32 -lshell32
set "ERR=%errorlevel%"
popd
if %ERR% neq 0 exit /b %ERR%

echo Built standalone\SGL_Tools_Suite.exe successfully.

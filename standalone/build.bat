@echo off
setlocal
windres src\resource.rc -O coff -o src\resource.o
if %errorlevel% neq 0 exit /b %errorlevel%
g++ -std=c++17 -O2 -Wall -Wextra -mwindows -municode -static -static-libgcc -static-libstdc++ ^
    src\xlsx.cpp src\engines.cpp src\main.cpp src\resource.o ^
    -o SGL_Tools_Suite.exe ^
    -lz -lcomctl32 -lcomdlg32 -lgdi32 -luser32 -lshell32
if %errorlevel% neq 0 exit /b %errorlevel%
echo Built SGL_Tools_Suite.exe successfully.

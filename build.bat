@echo off
cd /d "%~dp0"
windres app.rc -O coff -o app.res || goto :fail
g++ -std=c++17 -O2 -Wall -municode -mwindows main.cpp app.res -o inventory.exe -lcomctl32 -ldwmapi -luxtheme -lgdi32 -lcomdlg32 -lshell32 || goto :fail
echo BUILD OK
exit /b 0
:fail
echo BUILD FAILED
exit /b 1

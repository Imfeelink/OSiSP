@echo off
setlocal
set "CC=C:\msys64\ucrt64\bin\g++.exe"
if not exist "%CC%" (
  echo Compiler not found: %CC%
  echo Edit CC in build.bat to point to g++.exe
  exit /b 1
)
"%CC%" -std=c++17 -O2 -Wall -Wextra -o lab4.exe src\main.cpp -lwinmm
if errorlevel 1 (
  echo BUILD FAILED
  exit /b 1
)
echo BUILD OK: lab4.exe
endlocal

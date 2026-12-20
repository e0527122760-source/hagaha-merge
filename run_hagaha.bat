@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PYEXE="
for /d %%D in ("%LOCALAPPDATA%\Python\pythoncore-*") do if exist "%%D\python.exe" set "PYEXE=%%D\python.exe"
if not defined PYEXE for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do if exist "%%D\python.exe" set "PYEXE=%%D\python.exe"
if not defined PYEXE for /d %%D in ("%ProgramFiles%\Python3*") do if exist "%%D\python.exe" set "PYEXE=%%D\python.exe"
if not defined PYEXE (
  py -3 --version >nul 2>nul && set "PYEXE=py"
)
if not defined PYEXE (
  echo.
  echo Python was not found on this computer.
  echo Please install it from https://www.python.org/downloads and run this file again.
  echo.
  pause
  exit /b 1
)
echo Using: %PYEXE%
"%PYEXE%" hagaha_merge.py %*
pause

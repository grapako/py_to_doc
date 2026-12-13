@echo off
setlocal EnableExtensions
title py_to_doc - Python to Word

rem ======================================================================
rem  py_to_doc.bat - launcher for py_to_doc.py
rem
rem  Finds Python and starts the guided mode of py_to_doc.py (--interactive),
rem  which explains how the tool works and asks for the .py file, the .docx
rem  file and the theme (light or dark). You can also drag a .py file onto
rem  this .bat.
rem
rem  This file and py_to_doc.py must be in the same folder.
rem
rem  If Python is not found automatically, set the path to python.exe below:
rem      set "PYTHON_EXE=C:\Users\YourName\miniconda3\python.exe"
rem
rem  Author: Juan Ignacio Peralta - Support: Sonnet 5.5 Extra
rem  Last edited: 2026-12-13
rem ======================================================================
set "PYTHON_EXE="

set "SCRIPT=%~dp0py_to_doc.py"
set "PYEXE="
set "PYARG="

if not exist "%SCRIPT%" goto no_script

if not defined PYTHON_EXE goto try_launcher
if not exist "%PYTHON_EXE%" goto try_launcher
set "PYEXE=%PYTHON_EXE%"
goto run

:try_launcher
py -3 --version >nul 2>nul
if errorlevel 1 goto try_path
set "PYEXE=py"
set "PYARG=-3"
goto run

:try_path
python --version >nul 2>nul
if errorlevel 1 goto try_conda
set "PYEXE=python"
goto run

:try_conda
for %%P in ("%USERPROFILE%\miniconda3\python.exe" "%USERPROFILE%\anaconda3\python.exe" "%LOCALAPPDATA%\miniconda3\python.exe" "%LOCALAPPDATA%\anaconda3\python.exe" "%ProgramData%\miniconda3\python.exe" "%ProgramData%\anaconda3\python.exe") do if not defined PYEXE if exist "%%~P" set "PYEXE=%%~P"
if defined PYEXE goto run
goto no_python

:run
cls
if "%~1"=="" goto run_guided
"%PYEXE%" %PYARG% "%SCRIPT%" --interactive "%~1"
goto fin

:run_guided
"%PYEXE%" %PYARG% "%SCRIPT%" --interactive
goto fin

:no_script
echo.
echo   [!] py_to_doc.py was not found next to this .bat file.
echo       Both files must be in the same folder.
goto fin

:no_python
echo.
echo   [!] Python was not found on this computer.
echo       1) Install it from https://www.python.org/downloads/
echo          (in the installer, check "Add python.exe to PATH"), or
echo       2) open this .bat in a text editor and set the
echo          PYTHON_EXE line to the path of your python.exe.
goto fin

:fin
echo.
echo   Press any key to close this window...
pause >nul
endlocal
exit /b 0

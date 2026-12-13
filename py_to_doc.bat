@echo off
setlocal EnableExtensions
title py_to_doc - Python a Word

rem ======================================================================
rem  py_to_doc.bat - lanzador de py_to_doc.py
rem
rem  Busca Python y abre el asistente de py_to_doc.py (modo --interactive),
rem  que explica como funciona y pide la ruta del .py, la del .docx y el
rem  modo (claro u oscuro). Tambien podes arrastrar un .py sobre este .bat.
rem
rem  Este archivo y py_to_doc.py tienen que estar en la misma carpeta.
rem
rem  Si no encuentra Python solo, escribi abajo la ruta de tu python.exe:
rem      set "PYTHON_EXE=C:\Users\TuUsuario\miniconda3\python.exe"
rem
rem  Autor: Juan Ignacio Peralta - Soporte: Sonnet 5.5 Extra
rem  Ultima edicion: 2026-12-12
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
if "%~1"=="" goto run_asistente
"%PYEXE%" %PYARG% "%SCRIPT%" --interactive "%~1"
goto fin

:run_asistente
"%PYEXE%" %PYARG% "%SCRIPT%" --interactive
goto fin

:no_script
echo.
echo   [!] No encuentro py_to_doc.py junto a este archivo .bat.
echo       Los dos archivos tienen que estar en la misma carpeta.
goto fin

:no_python
echo.
echo   [!] No encontre Python en esta computadora.
echo       1) Instalalo desde https://www.python.org/downloads/
echo          (en el instalador, tilda "Add python.exe to PATH"), o bien
echo       2) abri este .bat con el Bloc de notas y completa la linea
echo          set "PYTHON_EXE=" con la ruta de tu python.exe.
goto fin

:fin
echo.
echo   Presiona una tecla para cerrar esta ventana...
pause >nul
endlocal
exit /b 0

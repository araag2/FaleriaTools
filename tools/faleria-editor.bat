@echo off
rem Opens the Faleria Editor: double-click this file. It needs Python, and offers to install it if it isn't there.
setlocal
title Faleria Editor
set "PYTHON="
call :find
if defined PYTHON goto run

echo.
echo   The Faleria Editor needs Python, a free program that this computer doesn't have yet.
echo.
where /q winget
if errorlevel 1 goto manual
echo   It can be installed for you now, from python.org. That takes a minute or two.
echo.
choice /c yn /n /m "  Install Python? Press Y for yes or N for no: "
if errorlevel 2 goto manual
echo.
winget install --exact --id Python.Python.3.13 --scope user --accept-package-agreements --accept-source-agreements
call :find
if defined PYTHON goto run
echo.
echo   Python isn't ready yet. If the installation worked, restart the computer and open this file again.

:manual
echo.
echo   To install Python yourself: open https://www.python.org/downloads/ and choose the big download button.
echo   Afterwards, open this file again.
echo.
pause
exit /b 1

:run
start "" "%PYTHON%" "%~dp0server.py" %*
exit /b 0

rem Sets PYTHON to a Python that works without a black window.
:find
call :try "%LocalAppData%\Programs\Python\Launcher\pyw.exe"
call :try "%WINDIR%\pyw.exe"
call :try "pyw.exe"
call :try "pythonw.exe"
for /d %%D in ("%LocalAppData%\Programs\Python\Python3*") do call :try "%%D\pythonw.exe"
exit /b

:try
if defined PYTHON exit /b
%1 -c "import sys; sys.exit(sys.version_info < (3, 9))" >nul 2>nul
if not errorlevel 1 set "PYTHON=%~1"
exit /b

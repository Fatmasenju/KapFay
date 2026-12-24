@echo off
cd /d "%~dp0"
title KapFay
set "PYW="
if exist "%~dp0.pythonw_chemin" set /p PYW=<"%~dp0.pythonw_chemin"
if defined PYW if exist "%PYW%" if exist "%~dp0.dependances_ok" goto run
set "PYW="
for /f "delims=" %%i in ('py -3 -c "import sys,os;print(os.path.join(os.path.dirname(sys.executable),'pythonw.exe'))" 2^>nul') do set "PYW=%%i"
if not defined PYW for /f "delims=" %%i in ('python -c "import sys,os;print(os.path.join(os.path.dirname(sys.executable),'pythonw.exe'))" 2^>nul') do set "PYW=%%i"
if not defined PYW goto no_python
if not exist "%PYW%" goto no_python
set "PYC=%PYW:pythonw.exe=python.exe%"
if exist "%~dp0.dependances_ok" goto run
echo Premiere utilisation : verification des bibliotheques, patiente...
"%PYC%" -m pip install --user -q -r requirements.txt
"%PYC%" -c "import flask, pandas, openpyxl, docx" >nul 2>&1
if errorlevel 1 goto pip_fail
echo ok> "%~dp0.dependances_ok"
:run
>"%~dp0.pythonw_chemin" echo %PYW%
start "" "%PYW%" "%~dp0kapfay.pyw"
exit /b

:no_python
echo PYTHON EST INTROUVABLE SUR CE PC.
echo Installe Python 3 depuis https://www.python.org/downloads/ puis relance ce fichier.
pause
exit /b

:pip_fail
echo L'installation des bibliotheques a echoue - voir le message ci-dessus.
pause
exit /b

@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "ELEVADO="
whoami /groups | findstr /C:"S-1-16-12288" >nul && set "ELEVADO=1"
whoami /groups | findstr /C:"S-1-16-16384" >nul && set "ELEVADO=1"
if not defined ELEVADO (
    echo Solicitando privilegios de administrador...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs -WorkingDirectory '%~dp0'"
    exit /b
)

set "PYTHONW=%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe"
if exist "%PYTHONW%" (
    start "" "%PYTHONW%" "%~dp0painel.py"
    exit /b
)
set "PYTHONW=pythonw"
where pythonw >nul 2>nul
if not errorlevel 1 (
    start "" pythonw "%~dp0painel.py"
    exit /b
)
echo Python nao encontrado. Rode o executar.bat uma vez.
pause

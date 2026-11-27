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

set "PYTHON=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if exist "%PYTHON%" goto :rodar
where python >nul 2>nul && set "PYTHON=python" && goto :rodar
where py >nul 2>nul && set "PYTHON=py" && goto :rodar
echo.
echo Python nao encontrado. Instale o Python 3.12 e rode de novo.
echo Sugestao: winget install --id Python.Python.3.12 --scope user
echo.
pause
exit /b 1

:rodar
"%PYTHON%" baixar_xml.py

echo.
pause

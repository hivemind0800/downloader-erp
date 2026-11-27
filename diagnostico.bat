@echo off
chcp 65001 >nul
cd /d "%~dp0"

if exist "%~dp0baixar_xml.py" goto :python
if exist "%~dp0BaixadorXML.exe" goto :exe

echo Nao encontrei baixar_xml.py nem BaixadorXML.exe nesta pasta.
pause
exit /b 1

:python
set "PYTHON=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if exist "%PYTHON%" goto :rodar
where python >nul 2>nul && set "PYTHON=python" && goto :rodar
where py >nul 2>nul && set "PYTHON=py" && goto :rodar
echo Python nao encontrado. Instale o Python 3.12 ou use o BaixadorXML.exe.
pause
exit /b 1

:rodar
"%PYTHON%" baixar_xml.py --diagnostico
goto :fim

:exe
"%~dp0BaixadorXML.exe" --diagnostico

:fim
echo.
echo Envie o arquivo ZIP gerado na pasta "diagnosticos" para o suporte.
pause

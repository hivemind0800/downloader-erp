@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PYTHON=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if not exist "%PYTHON%" set "PYTHON=python"

echo Instalando/atualizando PyInstaller...
"%PYTHON%" -m pip install --upgrade pyinstaller
if errorlevel 1 goto :erro

rem --- Versao: lida de versao.py (fonte unica) ---
for /f "usebackq delims=" %%v in (`"%PYTHON%" -c "import versao;print(versao.VERSAO)"`) do set "VERSAO=%%v"
if not defined VERSAO set "VERSAO=0.0.0"
echo Versao do build: %VERSAO%

echo.
echo Gerando BaixadorXML.exe (pelo BaixadorXML.spec)...
"%PYTHON%" -m PyInstaller --noconfirm --clean BaixadorXML.spec
if errorlevel 1 goto :erro

if exist "dist\BaixadorXML.exe" (
    copy /y "dist\BaixadorXML.exe" "BaixadorXML.exe" >nul
    echo.
    echo OK: BaixadorXML.exe gerado nesta pasta e em dist\ (versao %VERSAO%).
    echo Os dados (config, trabalhos, logs) ficam em dados-baixador\ ao lado do exe.
    echo.
    echo Para publicar a atualizacao: crie uma release no GitHub com a tag
    echo v%VERSAO% e anexe dist\BaixadorXML.exe como asset.
) else (
    echo.
    echo ERRO: nao encontrei dist\BaixadorXML.exe.
    goto :erro
)
echo.
pause
exit /b 0

:erro
echo.
echo Falhou. Veja as mensagens acima.
pause
exit /b 1

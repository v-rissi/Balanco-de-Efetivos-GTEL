@echo off
echo ============================================
echo  Compilacao - Balanco de Efetivos GTEL
echo ============================================
echo.

echo [1/2] Verificando/instalando PyInstaller...
pip install pyinstaller --quiet
if errorlevel 1 (
    echo ERRO: Falha ao instalar PyInstaller.
    pause
    exit /b 1
)

echo [2/2] Gerando executavel...
pyinstaller ^
    --onefile ^
    --windowed ^
    --icon=iconegtel.ico ^
    --add-data "iconegtel.ico;." ^
    --name="Balanco de Efetivos" ^
    tratar_planilha.py

echo.
if exist "dist\Balanco de Efetivos.exe" (
    echo ============================================
    echo  Compilacao concluida com sucesso!
    echo  Executavel: dist\Balanco de Efetivos.exe
    echo ============================================
) else (
    echo ERRO: Executavel nao foi gerado.
    echo Verifique o log acima para detalhes.
)

pause

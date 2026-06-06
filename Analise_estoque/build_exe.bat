@echo off
REM Script para gerar executável da aplicação de Análise de Estoque PRO
REM Desenvolvido por: Diego Bernardes & Yahiko - DBSolutions Lab

echo ========================================
echo  Gerando Executavel - Analise Estoque PRO
echo ========================================
echo.

REM Limpar builds anteriores
echo [1/4] Limpando builds anteriores...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist *.spec del /q *.spec
echo OK!
echo.

REM Gerar executável
echo [2/4] Gerando executavel (isso pode demorar alguns minutos)...
pyinstaller --onefile --windowed --name="AnaliseEstoquePRO" --icon=NONE --add-data="analise_estoque.xlsx;." interface_tkinter_pro.py

if %errorlevel% neq 0 (
    echo.
    echo ERRO ao gerar executavel!
    pause
    exit /b 1
)
echo OK!
echo.

REM Criar pasta de distribuição
echo [3/4] Criando pasta de distribuicao...
if not exist "Distribuicao" mkdir Distribuicao
copy dist\AnaliseEstoquePRO.exe Distribuicao\
copy analise_estoque.xlsx Distribuicao\
echo OK!
echo.

REM Criar README para distribuição
echo [4/4] Criando documentacao...
(
echo ========================================
echo  ANALISE DE ESTOQUE PRO v2.0
echo  DBSolutions Lab
echo ========================================
echo.
echo COMO USAR:
echo.
echo 1. Execute o arquivo "AnaliseEstoquePRO.exe"
echo 2. Clique em "Abrir" e selecione sua planilha Excel
echo 3. Explore as abas: Dashboard, Tabelas, Graficos, Analise
echo 4. Use Ctrl+T para alternar entre tema claro/escuro
echo.
echo REQUISITOS:
echo - Windows 7 ou superior
echo - Nenhuma instalacao adicional necessaria
echo.
echo ATALHOS:
echo - Ctrl+O: Abrir planilha
echo - F5: Recarregar
echo - Ctrl+T: Alternar tema
echo - Ctrl+L: Limpar filtros
echo - Ctrl+Q: Sair
echo.
echo SUPORTE:
echo Diego Bernardes - DBSolutions Lab
echo.
) > Distribuicao\LEIA-ME.txt
echo OK!
echo.

echo ========================================
echo  CONCLUIDO COM SUCESSO!
echo ========================================
echo.
echo O executavel esta em: Distribuicao\AnaliseEstoquePRO.exe
echo Tamanho aproximado: ~50-100 MB
echo.
echo Voce pode distribuir a pasta "Distribuicao" completa
echo para qualquer pessoa usar sem precisar de Python!
echo.
pause

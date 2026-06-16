@echo off
REM ============================================================
REM  LC Ajuste Tributario - lancador com memoria ampliada
REM  Usa 2GB de heap, necessario para importar planilhas .xlsx
REM  grandes (dezenas de milhares de produtos).
REM
REM  USO LOCAL: rode este .bat a partir da raiz do projeto.
REM  DISTRIBUICAO: leve a pasta 'dist' ao cliente e, dentro dela,
REM  crie um atalho/.bat com:  java -Xmx2g -jar LC_TRIBUTACAO.jar
REM ============================================================
cd /d "%~dp0"
java -Xmx2g -jar "dist\LC_TRIBUTACAO.jar"
if errorlevel 1 (
    echo.
    echo Ocorreu um erro ao iniciar. Verifique se o Java esta instalado.
    pause
)

@echo off
echo Iniciando Automatizador de Traducoes Juramentadas v3...
python app.py
if %errorlevel% neq 0 (
    echo.
    echo ERRO: Verifique se Python esta instalado e as dependencias foram instaladas.
    echo Execute: pip install python-docx pikepdf cryptography pypdf
    pause
)

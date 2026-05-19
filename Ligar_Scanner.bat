@echo off
title Vigiador de Fotos Elétricas - Ativo
cls
echo =======================================================
echo     A LIGAR O SCANNER AUTOMATICO DE FOTOS DO CARRO
echo =======================================================
echo.

:: 1. Entra na pasta correta do projeto
cd "C:\Users\andre.ribeiro\Desktop\Nova pasta (4)"

:: 2. Executa o vigiador de pasta usando o Python do sistema
"c:\Users\andre.ribeiro\AppData\Local\Python\pythoncore-3.14-64\python.exe" vigiar_pasta.py

echo.
echo =======================================================
echo     A AVISAR: O Vigiador foi desligado.
echo =======================================================
pause

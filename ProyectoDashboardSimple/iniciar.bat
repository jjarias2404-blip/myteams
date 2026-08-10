@echo off
TITLE Servidor de Operaciones - Velbus
color 0A
cd /d "%~dp0"
echo Instalando dependencias necesarias...
python -m pip install fastapi uvicorn pandas openpyxl python-multipart
echo.
echo Iniciando servidor en http://localhost:8000 ...
python app.py
pause
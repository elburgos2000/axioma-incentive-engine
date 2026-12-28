@echo off
title AXIOMA 2.0 &bull; Enterprise Bonus Suite
color 0B
chcp 65001 > nul

echo ==============================================================================
echo                      AXIOMA 2.0 ENTERPRISE SUITE
echo       Motor Unificado de Liquidacion, Web Novedades y Despacho BonusEngine
echo ==============================================================================
echo.

set PYTHON_EXE=C:\Users\YOUR_USER\.gemini\antigravity\scratch\.venv\Scripts\python.exe

if not exist "%PYTHON_EXE%" (
    echo [ERROR] No se encontro el interprete de Python en .venv
    echo Ruta esperada: %PYTHON_EXE%
    pause
    exit /b 1
)

echo [1/3] Verificando dependencias corporativas...
"%PYTHON_EXE%" -c "import fastapi, uvicorn, openpyxl, pandas; print(' -> Modulos Corporativos OK')"

echo [2/3] Iniciando Servidor AXIOMA 2.0 (FastAPI en http://127.0.0.1:8000)...
start "" cmd /c ""%PYTHON_EXE%" -m uvicorn app:app --app-dir "%~dp0backend" --host 127.0.0.1 --port 8000 --reload"

timeout /t 3 /nobreak > nul

echo [3/3] Abriendo el navegador en la Suite AXIOMA 2.0...
start http://127.0.0.1:8000

echo.
echo ==============================================================================
echo  AXIOMA 2.0 esta en ejecucion en http://127.0.0.1:8000
echo  Para detener la aplicacion, cierra la ventana del servidor Uvicorn.
echo ==============================================================================
pause

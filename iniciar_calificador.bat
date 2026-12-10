@echo off
title Calificador Visual Moodle
cd /d "%~dp0"
set CALIFICADOR_AUTO_SHUTDOWN=1
echo ==========================================================
echo   Calificador Visual Moodle - Iniciando servidor local...
echo   Se cerrara automaticamente al cerrar el navegador.
echo ==========================================================
start "" /b cmd /c "timeout /t 2 /nobreak >nul && start http://127.0.0.1:8000"
python -m uvicorn app:app --host 127.0.0.1 --port 8000 --log-level warning
if errorlevel 1 (
    echo.
    echo [ERROR] El servidor termino con un error. Revisa el mensaje arriba.
    pause
)
exit /b 0

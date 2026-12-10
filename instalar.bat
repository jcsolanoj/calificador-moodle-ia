@echo off
chcp 65001 >nul
title Instalador - Calificador Visual Moodle
cd /d "%~dp0"

echo ============================================================
echo   Instalador del Calificador Visual Moodle (Windows)
echo ============================================================
echo.

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] No se encontro Python instalado en tu PC.
    echo Descargalo gratis desde https://www.python.org/downloads/
    echo IMPORTANTE: Marca la casilla "Add Python to PATH" al instalar.
    echo.
    pause
    exit /b 1
)

echo [1/3] Instalando librerias de Python...
python -m pip install --upgrade pip >nul 2>&1
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo [ERROR] No se pudieron instalar las dependencias.
    pause
    exit /b 1
)

echo.
echo [2/3] Configurando clave de Gemini API...
if not "%GEMINI_API_KEY%"=="" (
    echo   ✓ Ya tienes GEMINI_API_KEY configurada en Windows.
) else if exist ".env" (
    echo   ✓ Ya existe un archivo .env en esta carpeta.
) else (
    echo   Necesitas una clave de Google AI Studio (https://aistudio.google.com/apikey).
    set /p USER_KEY=  Pega tu GEMINI_API_KEY aqui (o presiona Enter para configurarla despues): 
    if not "%USER_KEY%"=="" (
        echo GEMINI_API_KEY=%USER_KEY%> .env
        echo   ✓ Clave guardada de forma local y privada en .env
    ) else (
        echo   [AVISO] Puedes pegarla luego creando un archivo .env a partir de .env.example.
    )
)

echo.
echo [3/3] Creando acceso directo "Calificador Moodle" en tu Escritorio...
powershell -NoProfile -Command "$d = [Environment]::GetFolderPath('Desktop'); $ws = New-Object -ComObject WScript.Shell; $lnk = $ws.CreateShortcut((Join-Path $d 'Calificador Moodle.lnk')); $lnk.TargetPath = (Join-Path '%~dp0' 'iniciar_calificador.bat'); $lnk.WorkingDirectory = '%~dp0'; $lnk.Description = 'Abrir Calificador Visual Moodle'; $lnk.IconLocation = 'shell32.dll,70'; $lnk.Save()"

echo.
echo ============================================================
echo   INSTALACION COMPLETA
echo   Ya puedes abrir "Calificador Moodle" desde tu Escritorio.
echo ============================================================
echo.
pause

# AGENTS.md — Calificador Visual Moodle

## Resumen
Aplicación web local (`FastAPI` + HTML/JS nativo) para calificar lotes de entregas de Moodle (`.zip` con `.pdf`, imágenes en `onlinetext` y `.docx`) usando procesamiento determinista local + `gemini-3.8-flash` (SDK `google-genai`, Interactions API), exportando Excel de 3 pestañas y `notas_moodle_*.json` (`schema_version: "1.0"`) para el Marcador Permanente Universal de Moodle.

## Arquitectura y Archivos Clave
- `app.py`: servidor local FastAPI en `http://127.0.0.1:8000` (carga `.env` local, selector nativo de carpetas/archivos con Tkinter, escaneo previo sin tokens, gestión de perfiles de rúbrica, trabajos cancelables en segundo plano, exportación parcial y apagado automático por heartbeat al cerrar el navegador).
- `grader_engine.py`: motor híbrido determinista + multimodal (`load_rosters`, `scan_folder`, `extract_activity_submissions`, `detect_copy_candidates`, `GradingSession` con caché atómica por `sha256` + `rubric_hash`, `export_outputs` a Excel 3 pestañas + JSON v1.0).
- `static/index.html`: interfaz visual responsiva y accesible (HTML/CSS/JS sin compilación).
- `rubricas.json`: 4 perfiles de rúbrica precargados y editables desde la UI.
- `Marcador_Universal_Moodle.html`: instalador del marcador permanente universal de Chrome (sin datos incrustados, compatible con `schema_version: "1.0"`).
- `instalar.bat` / `iniciar_calificador.bat`: instalador guiado para Windows y lanzador portable (`cd /d "%~dp0"`).
- `requirements.txt` y `.env.example`: dependencias Python y plantilla de clave API.

## Comandos Útiles
- Instalar dependencias: `pip install -r requirements.txt`
- Iniciar servidor local: `python -m uvicorn app:app --host 127.0.0.1 --port 8000`
- Verificar sintaxis: `python -m py_compile app.py grader_engine.py`

## Reglas de Seguridad y Privacidad
- Nunca subir a Git archivos `.env`, `config_usuario.json`, listas `.xls`/`.xlsx`/`.csv`, entregas `.zip`/`.pdf`/`.docx`, cachés `calificador_cache.json` ni salidas `notas_moodle_*.json` / `Calificaciones_*.xlsx`.

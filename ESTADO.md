# ESTADO.md — Calificador Visual Moodle

- **Estado actual:** Versión 1.0 operativa, portable, verificada E2E y lista para publicación en GitHub (repositorio privado y repositorio público para docentes).
- **Cambios recientes (2026-12-10):**
  - Creada la aplicación local completa (`app.py`, `grader_engine.py`, `static/index.html`, `rubricas.json`).
  - Implementado soporte para `.pdf` (digitales/escaneados + fusión de imágenes en `onlinetext`) y `.docx` (texto, tablas e imágenes embebidas), caché atómica por `sha256` + `rubric_hash`, cancelación segura (`threading.Event`) con reanudación/exportación parcial, y salida dual (`Calificaciones_*.xlsx` + `notas_moodle_*.json` v1.0).
  - Añadido apagado automático limpio al cerrar el navegador (heartbeat cada 5s + beacon `pagehide` + botón `⏻ Apagar`), verificado en vivo (`exit_code=0`).
  - Hecho 100% portable para otros docentes: soporte automático de `.env`, `requirements.txt`, `.env.example`, `instalar.bat` (crea acceso directo en Escritorio), `iniciar_calificador.bat` portable (`%~dp0`), `Marcador_Universal_Moodle.html`, `README.md`, `LICENSE` y `.gitignore` estricto.
- **Pendientes / Próximas mejoras opcionales:**
  - Soporte para entregas de código fuente (`.py`, `.c`, `.ino`) si se requiere en asignaturas de programación.
  - Selector de `base_url` de Moodle editable directamente desde la UI para docentes de otras universidades.

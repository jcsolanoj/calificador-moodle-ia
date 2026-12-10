# Calificador Visual Moodle (PDF y DOCX con IA)

Herramienta local de escritorio (web en `localhost`) diseñada para que docentes universitarios puedan **auditar y calificar lotes completos de entregas descargadas en `.zip` desde Moodle** (prácticas de laboratorio con texto/capturas/fotos, tareas manuscritas escaneadas o informes en Word `.docx`), con un costo mínimo de API y **subida en 1 clic a Moodle** mediante un marcador permanente de Chrome.

> **100% local y privado:** La aplicación corre en tu propia computadora. No requiere servidores externos y los archivos de tus estudiantes solo se envían directamente a la API de Gemini usando tu propia clave.

---

## Qué hace por ti

1. **Procesamiento local determinista (`$0` / 0 tokens):**
   * Lee tus listas oficiales en `.xls`, `.xlsx` o `.csv` (soporta múltiples paralelos ordenados alfabéticamente por apellido, o modo respaldo usando los nombres de las carpetas del `.zip`).
   * Descomprime múltiples `.zip` descargados de Moodle y detecta automáticamente los IDs de cada actividad (`-<ID>.zip`).
   * Fusiona automáticamente imágenes `.jpg`/`.png` subidas dentro de *"Texto en línea"* de Moodle al PDF del estudiante para evitar falsos `0`.
   * Detecta entregas faltantes (con opción de **Plazo abierto** para dejar celdas vacías en lugar de `0`) y archivos corruptos.
   * Pre-detecta posibles **copias entre compañeros** (respetando fotos grupales de laboratorio si activas esa casilla, o usando hash perceptual `dHash` por página + similitud textual en tareas individuales).
2. **Evaluación multimodal con `gemini-3.8-flash`:**
   * Lee texto digital, **letra manuscrita escaneada**, circuitos, tablas, capturas de simulación e imágenes embebidas en `.pdf` y `.docx`.
   * Aplica la **rúbrica exacta que tú elijas** (incluye 4 perfiles editables y te permite guardar los tuyos con cualquier escala: sobre 10, sobre 20, discreta o continua).
   * Redacta retroalimentación breve en español natural y cercano, lista para el estudiante.
   * **Caché incremental (`calificador_cache.json`):** si cancelas a mitad del lote o si luego cierras una práctica que tenía plazo abierto, **nunca vuelves a pagar tokens** por los estudiantes ya evaluados.
   * **Modo Piloto (3 entregas):** prueba tu rúbrica por ~$0.01 USD antes de calificar todo el curso.
   * **Cancelación segura (`🛑 Cancelar`):** detiene la cola al instante, conserva todo lo avanzado en caché y te permite reanudar o exportar un resultado parcial.
3. **Salidas automáticas listas para usar:**
   * **`Calificaciones_<lote>.xlsx`** con 3 pestañas: `Calificaciones`, `Retroalimentación` y `Auditoría y Copias`.
   * **`notas_moodle_<lote>.json`** (`schema_version: "1.0"`) para rellenar **Calificación rápida** en Moodle con 1 clic usando el marcador incluido (`Marcador_Universal_Moodle.html`).

---

## Instalación rápida en Windows (5 minutos)

### Requisitos previos
1. **Python 3.10 o superior:** descárgalo desde [python.org/downloads](https://www.python.org/downloads/).
   * *Importante:* durante la instalación, marca la casilla **"Add Python to PATH"**.
2. **Clave de API de Gemini (`GEMINI_API_KEY`):**
   * Crea o copia tu clave en [Google AI Studio (aistudio.google.com/apikey)](https://aistudio.google.com/apikey).
   * *Costo de referencia:* calificar ~100 informes PDF suele costar entre **\$0.25 y \$0.45 USD** en total con `gemini-3.8-flash`.

### Pasos de instalación
1. Descarga este repositorio (botón verde **`<> Code` → `Download ZIP`**) y descomprímelo en una carpeta fija de tu PC, por ejemplo `C:\CalificadorMoodle\`.
2. Haz **doble clic en `instalar.bat`**. El instalador hará 3 cosas automáticamente:
   * Instalará todas las librerías necesarias (`requirements.txt`).
   * Te pedirá tu `GEMINI_API_KEY` y la guardará de forma privada en un archivo `.env` local (si prefieres, puedes crearla luego copiando `.env.example` a `.env`).
   * Creará un acceso directo llamado **`Calificador Moodle`** en tu **Escritorio**.

---

## Cómo usar la aplicación

1. **Prepara la carpeta de tu curso:**
   * Crea una carpeta (ej. `C:\Docencia\Circuitos_U1\`) y coloca dentro:
     * Tus listas oficiales de estudiantes (`.xls`, `.xlsx` o `.csv`).
     * Los archivos `.zip` descargados desde Moodle (*Acciones → Descargar todas las entregas*).
     * *(Opcional)* Las guías `.docx` o `.pdf` de las prácticas/tareas.
2. **Abre el calificador:**
   * Haz **doble clic en `Calificador Moodle`** en tu Escritorio. Se abrirá tu navegador en `http://127.0.0.1:8000`.
   * *(Al cerrar la pestaña del navegador, el servidor local y la terminal se cierran solos después de 5 segundos; también tienes un botón `⏻ Apagar` arriba a la derecha).*
3. **Configura y califica:**
   * Presiona **`📁 Examinar carpeta...`** y selecciona la carpeta de tu curso.
   * Revisa el semáforo de verificación previa (si falta la lista oficial o guías, la app te permite buscarlas o activar el modo desde `.zip`).
   * Elige o personaliza tu **rúbrica** (puedes marcar qué actividades tienen **plazo abierto** y si permiten **fotos grupales**).
   * Ejecuta **`🧪 Probar Piloto (3 entregas)`** para confirmar que las notas y el tono de retroalimentación coinciden con tu criterio.
   * Presiona **`🚀 Calificar Todo`**. Al finalizar, haz clic en **`📂 Abrir carpeta de resultados`**.

---

## Cómo subir las notas y retroalimentación a Moodle en 1 clic

El proyecto incluye el **Marcador Permanente Universal** (`Marcador_Universal_Moodle.html`):

1. Abre `Marcador_Universal_Moodle.html` en Chrome (**solo se instala una vez**).
2. Presiona `Ctrl + Shift + B` para ver tu barra de marcadores y **arrastra el botón azul `📌 Cargar Notas Moodle`** hacia ella.
3. En Moodle, entra a cualquier tarea en **Calificación rápida** (abajo selecciona *Tareas por página: Todos*).
4. Haz clic en **`📌 Cargar Notas Moodle`**, arrastra el archivo `notas_moodle_<lote>.json` generado por la app, presiona **`⚡ Rellenar esta página`**, revisa las casillas resaltadas en verde y haz clic en **"Guardar todos los cambios de calificación rápida"** en Moodle.
5. Cuando termines con ese curso, presiona **`🗑️ Resetear lote`** dentro del panel flotante.

---

## Licencia

Distribuido bajo licencia [MIT](LICENSE). Libre para uso, adaptación y distribución entre docentes.

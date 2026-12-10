#!/usr/bin/env python3
"""
Backend local FastAPI para el Calificador Visual de Moodle (UNL).
Corre en http://127.0.0.1:8000 sin subir archivos a la nube.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import threading
import time
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from grader_engine import export_outputs, run_grading_job, scan_folder

APP_DIR = Path(__file__).resolve().parent


def _load_local_env() -> None:
    """Carga variables desde .env local sin sobrescribir variables ya definidas en el sistema."""
    env_file = APP_DIR / ".env"
    if not env_file.exists():
        return
    for raw_line in env_file.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        k = k.strip()
        v = v.strip().strip('"').strip("'")
        if k and v and not os.environ.get(k):
            os.environ[k] = v


_load_local_env()

RUBRICAS_PATH = APP_DIR / "rubricas.json"
USER_CFG_PATH = APP_DIR / "config_usuario.json"
STATIC_DIR = APP_DIR / "static"

app = FastAPI(title="Calificador Visual Moodle")
STATIC_DIR.mkdir(exist_ok=True)
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

JOBS: Dict[str, Dict[str, Any]] = {}
JOB_EVENTS: Dict[str, threading.Event] = {}

_HEARTBEAT_LOCK = threading.Lock()
_CLIENT_CONNECTED = False
_LAST_HEARTBEAT = time.monotonic()
_CLOSE_SIGNAL_AT: Optional[float] = None


def _touch_heartbeat() -> None:
    global _CLIENT_CONNECTED, _LAST_HEARTBEAT, _CLOSE_SIGNAL_AT
    with _HEARTBEAT_LOCK:
        _CLIENT_CONNECTED = True
        _LAST_HEARTBEAT = time.monotonic()
        _CLOSE_SIGNAL_AT = None


def _has_running_job() -> bool:
    return any(j.get("state") == "running" for j in JOBS.values())


def _auto_shutdown_watchdog() -> None:
    """Apaga el servidor limpio cuando se cierra el navegador (con margen para F5)."""
    while True:
        time.sleep(2.0)
        if _has_running_job():
            continue
        now = time.monotonic()
        with _HEARTBEAT_LOCK:
            if not _CLIENT_CONNECTED:
                continue
            close_at = _CLOSE_SIGNAL_AT
            last_hb = _LAST_HEARTBEAT
        # Si el navegador avisó cierre y pasaron 5s sin reconexión (no fue F5), salir
        if close_at is not None and (now - close_at) >= 5.0:
            os._exit(0)
        # Respaldo: si pasaron 30s sin ningún heartbeat del navegador, salir
        if (now - last_hb) >= 30.0:
            os._exit(0)


if os.environ.get("CALIFICADOR_AUTO_SHUTDOWN") == "1":
    threading.Thread(target=_auto_shutdown_watchdog, daemon=True).start()


# ---------------------------------------------------------------------------
# Helpers de configuración local
# ---------------------------------------------------------------------------


def _load_json(path: Path, default: Any) -> Any:
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            pass
    return default


def _save_json(path: Path, data: Any) -> None:
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def _add_recent_folder(folder: str) -> None:
    cfg = _load_json(USER_CFG_PATH, {"recent_folders": []})
    recents: List[str] = [f for f in cfg.get("recent_folders", []) if f.lower() != folder.lower()]
    recents.insert(0, folder)
    cfg["recent_folders"] = recents[:8]
    _save_json(USER_CFG_PATH, cfg)


def _pick_dialog_subprocess(mode: str, title: str, initial_dir: str = "") -> List[str]:
    """Abre el selector nativo de Windows en un subproceso limpio de Tkinter."""
    code = (
        "import json, sys, tkinter as tk; from tkinter import filedialog; "
        "root = tk.Tk(); root.withdraw(); root.attributes('-topmost', True); "
        f"init = {json.dumps(initial_dir)}; "
    )
    if mode == "folder":
        code += f"res = filedialog.askdirectory(title={json.dumps(title)}, initialdir=init or None); print(json.dumps([res] if res else []))"
    else:
        code += (
            f"res = filedialog.askopenfilenames(title={json.dumps(title)}, initialdir=init or None, "
            "filetypes=[('Listas Excel/CSV', '*.xls *.xlsx *.csv'), ('Todos', '*.*')]); "
            "print(json.dumps(list(res)))"
        )
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, timeout=180)
    if proc.returncode != 0 or not proc.stdout.strip():
        return []
    try:
        return json.loads(proc.stdout.strip().splitlines()[-1])
    except Exception:
        return []


# ---------------------------------------------------------------------------
# Modelos de Request
# ---------------------------------------------------------------------------


class BrowseRequest(BaseModel):
    initial_dir: str = ""
    title: str = "Seleccionar carpeta"


class ScanRequest(BaseModel):
    folder: str
    extra_roster_paths: List[str] = []
    guides_folder: str = ""


class RubricProfile(BaseModel):
    id: str
    nombre: str
    escala_max: float = 10
    notas_permitidas: List[float] = []
    nota_copia: float = 5
    fotos_grupales: bool = False
    inferir_temario: bool = False
    rubrica_texto: str


class StartJobRequest(BaseModel):
    folder: str
    lote_name: str = ""
    mode: str = "pilot"  # "pilot" | "full"
    activities: List[Dict[str, Any]]
    rubric: Dict[str, Any]
    roster_paths: List[str] = []
    guides_folder: str = ""
    guides_paths: List[str] = []
    use_zip_names_fallback: bool = False
    max_workers: int = 4


class OpenFolderRequest(BaseModel):
    path: str


# ---------------------------------------------------------------------------
# Endpoints
# ---------------------------------------------------------------------------


@app.get("/")
def serve_index():
    _touch_heartbeat()
    return FileResponse(str(STATIC_DIR / "index.html"))


@app.post("/api/heartbeat")
def api_heartbeat():
    _touch_heartbeat()
    return {"ok": True}


@app.post("/api/client-closing")
def api_client_closing():
    global _CLOSE_SIGNAL_AT
    with _HEARTBEAT_LOCK:
        _CLOSE_SIGNAL_AT = time.monotonic()
    return {"ok": True}


@app.post("/api/shutdown")
def api_shutdown():
    for ev in JOB_EVENTS.values():
        ev.set()
    threading.Timer(0.4, lambda: os._exit(0)).start()
    return {"ok": True}


@app.get("/api/config")
def get_config():
    rubricas = _load_json(RUBRICAS_PATH, [])
    cfg = _load_json(USER_CFG_PATH, {"recent_folders": []})
    recents = [f for f in cfg.get("recent_folders", []) if Path(f).is_dir()]
    return {
        "api_key_configured": bool(os.environ.get("GEMINI_API_KEY")),
        "rubricas": rubricas,
        "recent_folders": recents,
        "app_dir": str(APP_DIR),
    }


@app.post("/api/browse-folder")
def browse_folder(req: BrowseRequest):
    paths = _pick_dialog_subprocess("folder", req.title, req.initial_dir)
    return {"path": paths[0] if paths else ""}


@app.post("/api/browse-rosters")
def browse_rosters(req: BrowseRequest):
    paths = _pick_dialog_subprocess("files", req.title or "Seleccionar lista(s) oficial(es)", req.initial_dir)
    return {"paths": paths}


@app.post("/api/scan")
def api_scan(req: ScanRequest):
    try:
        result = scan_folder(
            req.folder.strip(),
            extra_roster_paths=req.extra_roster_paths or None,
            guides_folder=req.guides_folder.strip() or None,
        )
        _add_recent_folder(result["folder"])
        return result
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/rubricas")
def save_rubric(profile: RubricProfile):
    rubricas = _load_json(RUBRICAS_PATH, [])
    updated = False
    for idx, r in enumerate(rubricas):
        if r.get("id") == profile.id:
            rubricas[idx] = profile.model_dump()
            updated = True
            break
    if not updated:
        rubricas.append(profile.model_dump())
    _save_json(RUBRICAS_PATH, rubricas)
    return {"ok": True, "rubricas": rubricas}


@app.delete("/api/rubricas/{rubric_id}")
def delete_rubric(rubric_id: str):
    rubricas = [r for r in _load_json(RUBRICAS_PATH, []) if r.get("id") != rubric_id]
    _save_json(RUBRICAS_PATH, rubricas)
    return {"ok": True, "rubricas": rubricas}


@app.post("/api/jobs/start")
def start_job(req: StartJobRequest):
    if not os.environ.get("GEMINI_API_KEY"):
        raise HTTPException(status_code=400, detail="No se detectó GEMINI_API_KEY en el entorno de Windows.")
    if not (req.rubric.get("rubrica_texto") or "").strip():
        raise HTTPException(status_code=400, detail="Debes definir una rúbrica antes de iniciar.")
    selected = [a for a in req.activities if a.get("selected", True)]
    if not selected:
        raise HTTPException(status_code=400, detail="Selecciona al menos una actividad para calificar.")

    # Evitar dos jobs simultáneos
    for jid, j in JOBS.items():
        if j["state"] == "running":
            raise HTTPException(status_code=409, detail=f"Ya hay un proceso en ejecución ({jid}). Cancélalo primero.")

    job_id = uuid.uuid4().hex[:10]
    cancel_event = threading.Event()
    job_state: Dict[str, Any] = {
        "job_id": job_id,
        "mode": req.mode,
        "state": "running",
        "done": 0,
        "total": 0,
        "current_item": "Iniciando...",
        "input_tokens": 0,
        "output_tokens": 0,
        "cost_usd": 0.0,
        "logs": [],
        "pilot_results": [],
        "copy_alerts": [],
        "outputs": None,
        "error": "",
        "folder": req.folder,
    }
    JOBS[job_id] = job_state
    JOB_EVENTS[job_id] = cancel_event

    t = threading.Thread(
        target=run_grading_job,
        args=(job_state, cancel_event, req.model_dump()),
        daemon=True,
    )
    t.start()
    return {"job_id": job_id}


@app.get("/api/jobs/{job_id}")
def get_job_status(job_id: str):
    j = JOBS.get(job_id)
    if not j:
        raise HTTPException(status_code=404, detail="Trabajo no encontrado.")
    return {
        k: v
        for k, v in j.items()
        if k not in ("records_ref", "students_ref", "activities_ref", "rubric_cfg")
    }


@app.post("/api/jobs/{job_id}/cancel")
def cancel_job(job_id: str):
    ev = JOB_EVENTS.get(job_id)
    j = JOBS.get(job_id)
    if not ev or not j:
        raise HTTPException(status_code=404, detail="Trabajo no encontrado.")
    ev.set()
    j["logs"].append("[Sistema] Señal de cancelación recibida. Deteniendo de forma segura...")
    return {"ok": True, "state": j["state"]}


@app.post("/api/jobs/{job_id}/export-partial")
def export_partial(job_id: str):
    j = JOBS.get(job_id)
    if not j:
        raise HTTPException(status_code=404, detail="Trabajo no encontrado.")
    records = j.get("records_ref")
    students = j.get("students_ref")
    activities = j.get("activities_ref")
    if not records or not students or not activities:
        raise HTTPException(status_code=400, detail="No hay evaluaciones parciales disponibles para exportar.")
    rubric_cfg = j.get("rubric_cfg") or {}
    excel_path, json_path = export_outputs(
        Path(j["folder"]),
        (j.get("lote_name") or "Lote") + "_parcial",
        students,
        activities,
        records,
        escala_max=float(rubric_cfg.get("escala_max", 10)),
        nota_copia=float(rubric_cfg.get("nota_copia", 5)),
    )
    j["outputs"] = {"excel_path": str(excel_path), "json_path": str(json_path)}
    return {"ok": True, "outputs": j["outputs"]}


@app.post("/api/open-folder")
def open_folder(req: OpenFolderRequest):
    p = Path(req.path)
    target = p if p.is_dir() else p.parent
    if not target.exists():
        raise HTTPException(status_code=404, detail="Ruta no encontrada.")
    os.startfile(str(target))
    return {"ok": True}

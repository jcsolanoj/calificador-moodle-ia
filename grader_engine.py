#!/usr/bin/env python3
"""
Motor híbrido determinista + multimodal (Gemini 3.8 Flash) para calificar
entregas de Moodle (.zip con PDF, imágenes en onlinetext o DOCX) con soporte
para rúbricas personalizadas, detección de copias, caché incremental por sha256,
cancelación segura y exportación a Excel (3 pestañas) + JSON Moodle (v1.0).
"""

from __future__ import annotations

import base64
import datetime
import difflib
import hashlib
import html
import io
import json
import os
import re
import threading
import time
import unicodedata
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

import docx
import fitz  # PyMuPDF
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from PIL import Image
from google import genai
from pydantic import BaseModel, Field

MODEL_ID = "gemini-3.8-flash"
PRICE_STD_IN = 0.75
PRICE_STD_OUT = 3.75
INLINE_PDF_MAX_BYTES = 14 * 1024 * 1024

# ---------------------------------------------------------------------------
# Modelos Pydantic
# ---------------------------------------------------------------------------


class TemarioActividad(BaseModel):
    titulo_tema: str = Field(description="Tema principal de la actividad.")
    requisitos: List[str] = Field(description="Lista concisa de ejercicios o apartados requeridos.")
    resumen_criterio: str = Field(description="Resumen breve de lo que debe contener una entrega completa.")


class EvaluacionEntrega(BaseModel):
    nota: float = Field(description="Nota numérica dentro de la escala y valores permitidos por la rúbrica.")
    corresponde_al_tema: bool = Field(description="True si corresponde a la actividad/asignatura; False si es ajeno.")
    nombre_en_documento: str = Field(description="Nombre del estudiante visible en el documento o 'No visible'.")
    presentacion_buena: bool = Field(description="True si tiene orden, limpieza y legibilidad adecuada.")
    completo: bool = Field(description="True si completó todos los pasos/ejercicios requeridos.")
    procedimiento_correcto: bool = Field(description="True si el desarrollo técnico/cálculos/argumentación es correcto.")
    evidencia_suficiente: bool = Field(description="True si incluye capturas, fotos, gráficos o respaldos necesarios.")
    conclusiones_buenas: bool = Field(description="True si incluye conclusiones o cierre adecuado (o True si no aplica).")
    retroalimentacion: str = Field(
        description=(
            "1 o 2 oraciones breves en español (15-40 palabras), en tono humano, cercano y constructivo de docente "
            "hacia el estudiante, explicando qué estuvo bien o qué faltó concretamente. Sin muletillas robóticas."
        )
    )
    observacion_docente: str = Field(description="Nota técnica breve (máx. 25 palabras) para auditoría interna.")


class DictamenCopia(BaseModel):
    es_copia: bool = Field(description="True solo si hay copia evidente según la regla indicada.")
    parte_copiada: str = Field(description="Sección o motivo de la copia, o 'Ninguna'.")
    justificacion: str = Field(description="Explicación breve (máx. 30 palabras).")


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------


def strip_accents(text: str) -> str:
    return unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode("ascii")


def norm_name_key(name: str) -> str:
    cleaned = re.sub(r"[^A-Z0-9\s]", " ", strip_accents(name).upper())
    return " ".join(sorted(cleaned.split()))


def clean_slug(name: str) -> str:
    s = strip_accents(name).strip()
    s = re.sub(r"\s+", "_", s)
    return re.sub(r"[^A-Za-z0-9_\-]", "", s) or "item"


def normalize_line(line: str) -> str:
    s = strip_accents(line).lower().strip()
    return re.sub(r"\s+", " ", s)


def html_to_text(raw_html: str) -> str:
    txt = re.sub(r"<[^>]+>", " ", raw_html)
    txt = html.unescape(txt)
    return re.sub(r"\s+", " ", txt).strip()


def compute_dhash(pil_img: Image.Image, hash_size: int = 8) -> int:
    resized = pil_img.convert("L").resize((hash_size + 1, hash_size), Image.Resampling.LANCZOS)
    if hasattr(resized, "get_flattened_data"):
        pixels = list(resized.get_flattened_data())
    else:
        pixels = list(resized.getdata())
    diff = 0
    bit = 0
    for row in range(hash_size):
        row_start = row * (hash_size + 1)
        for col in range(hash_size):
            if pixels[row_start + col] > pixels[row_start + col + 1]:
                diff |= 1 << bit
            bit += 1
    return diff


def hamming_dist(h1: int, h2: int) -> int:
    return (h1 ^ h2).bit_count()


def images_to_pdf_bytes(image_entries: List[Tuple[str, bytes]]) -> bytes:
    pil_images: List[Image.Image] = []
    for _, raw in sorted(image_entries, key=lambda x: x[0]):
        img = Image.open(io.BytesIO(raw)).convert("RGB")
        pil_images.append(img)
    buf = io.BytesIO()
    pil_images[0].save(buf, format="PDF", save_all=True, append_images=pil_images[1:])
    for im in pil_images:
        im.close()
    return buf.getvalue()


def extract_docx_content(data: bytes) -> Tuple[str, List[Tuple[str, bytes]]]:
    """Extrae texto, tablas e imágenes embebidas (máx. 6) de un archivo .docx."""
    doc = docx.Document(io.BytesIO(data))
    parts: List[str] = []
    for p in doc.paragraphs:
        if p.text.strip():
            parts.append(p.text.strip())
    for ti, t in enumerate(doc.tables, start=1):
        parts.append(f"[Tabla {ti}]")
        for r in t.rows:
            row_txt = " | ".join(c.text.strip().replace("\n", " ") for c in r.cells)
            if row_txt.strip():
                parts.append(row_txt)
    images: List[Tuple[str, bytes]] = []
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as z:
            for info in z.infolist():
                low = info.filename.lower()
                if low.startswith("word/media/") and low.endswith((".png", ".jpg", ".jpeg")):
                    raw_img = z.read(info)
                    if len(raw_img) <= 3 * 1024 * 1024:
                        mime = "image/png" if low.endswith(".png") else "image/jpeg"
                        images.append((mime, raw_img))
                    if len(images) >= 6:
                        break
    except Exception:
        pass
    return "\n".join(parts), images


def compute_rubric_hash(rubric_cfg: Dict[str, Any]) -> str:
    payload = {
        "escala_max": rubric_cfg.get("escala_max", 10),
        "notas_permitidas": rubric_cfg.get("notas_permitidas", []),
        "rubrica_texto": (rubric_cfg.get("rubrica_texto") or "").strip(),
        "fotos_grupales": bool(rubric_cfg.get("fotos_grupales", False)),
    }
    raw = json.dumps(payload, sort_keys=True, ensure_ascii=False).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:12]


# ---------------------------------------------------------------------------
# Carga de listas oficiales (.xls / .xlsx / .csv)
# ---------------------------------------------------------------------------


def _read_single_roster(path: Path) -> List[Dict[str, str]]:
    ext = path.suffix.lower()
    if ext == ".csv":
        df_raw = pd.read_csv(path, header=None, dtype=str)
    else:
        df_raw = pd.read_excel(path, header=None, dtype=str)

    header_row = None
    name_col = None
    email_col = None
    nro_col = None

    for r_idx in range(min(25, len(df_raw))):
        vals = [strip_accents(str(v or "")).lower().strip() for v in df_raw.iloc[r_idx].tolist()]
        for c_idx, val in enumerate(vals):
            if any(k in val for k in ("apellidos y nombres", "nombre completo", "estudiante", "alumno")):
                name_col = c_idx
                header_row = r_idx
            elif val in ("nombres", "nombre") and name_col is None:
                name_col = c_idx
                header_row = r_idx
            if any(k in val for k in ("correo institucional", "correo", "email", "e-mail")):
                if email_col is None or "institucional" in val:
                    email_col = c_idx
            if val in ("nro.", "nro", "no.", "no", "#", "numero"):
                nro_col = c_idx
        if header_row is not None and name_col is not None:
            break

    if header_row is None or name_col is None:
        return []

    label_match = re.search(r"(ciclo[_\s]*\d+[_\s]*[A-Za-z]?|paralelo[_\s]*[A-Za-z0-9]+)", path.stem, re.IGNORECASE)
    paralelo = label_match.group(1).replace("_", " ").title() if label_match else path.stem[:24]

    rows: List[Dict[str, str]] = []
    for r_idx in range(header_row + 1, len(df_raw)):
        raw_name = df_raw.iloc[r_idx, name_col]
        if pd.isna(raw_name):
            continue
        name_str = re.sub(r"\s+", " ", str(raw_name).strip())
        low = name_str.lower()
        if not name_str or low in ("nan", "firma", "docente") or name_str.startswith("."):
            continue
        if nro_col is not None:
            nro_val = df_raw.iloc[r_idx, nro_col]
            if pd.isna(nro_val) or not re.search(r"\d+", str(nro_val)):
                continue
        email = ""
        if email_col is not None and email_col < df_raw.shape[1]:
            ev = df_raw.iloc[r_idx, email_col]
            if pd.notna(ev) and "@" in str(ev):
                email = str(ev).strip().lower()
        rows.append(
            {
                "paralelo": paralelo,
                "nombre": name_str,
                "key": norm_name_key(name_str),
                "email": email,
                "source_file": path.name,
            }
        )

    rows.sort(key=lambda x: strip_accents(x["nombre"]).upper())
    return rows


def load_rosters(roster_paths: List[Path]) -> List[Dict[str, Any]]:
    students: List[Dict[str, Any]] = []
    seen_keys: Set[str] = set()
    for path in sorted(roster_paths, key=lambda p: p.name.lower()):
        try:
            grupo = _read_single_roster(path)
        except Exception:
            continue
        for st in grupo:
            if st["key"] not in seen_keys:
                seen_keys.add(st["key"])
                students.append(st)
    for idx, st in enumerate(students, start=1):
        st["nro"] = idx
    return students


def build_students_from_zips(zip_paths: List[Path]) -> List[Dict[str, Any]]:
    """Fallback si no hay lista oficial: extrae nombres desde las carpetas de los .zip."""
    found: Dict[str, str] = {}
    for zp in zip_paths:
        try:
            with zipfile.ZipFile(zp, "r") as z:
                for info in z.infolist():
                    if info.is_dir():
                        continue
                    folder = info.filename.split("/")[0]
                    raw_st = folder.split("_")[0].strip()
                    if raw_st:
                        k = norm_name_key(raw_st)
                        if k and k not in found:
                            found[k] = raw_st
        except Exception:
            continue
    students = []
    for k, name in sorted(found.items(), key=lambda kv: strip_accents(kv[1]).upper()):
        students.append({"paralelo": "ZIP", "nombre": name, "key": k, "email": "", "source_file": "ZIP"})
    for idx, st in enumerate(students, start=1):
        st["nro"] = idx
    return students


# ---------------------------------------------------------------------------
# Escaneo rápido de carpeta (0 tokens)
# ---------------------------------------------------------------------------


def _label_from_zip(zpath: Path) -> Tuple[str, str]:
    m_id = re.search(r"-(\d{5,})\.zip$", zpath.name)
    moodle_id = m_id.group(1) if m_id else ""
    m_act = re.search(
        r"(Pr[aá]ctica|Tarea|Taller|Laboratorio|Actividad|Informe|Deber)\s*(\d+)",
        zpath.name,
        re.IGNORECASE,
    )
    if m_act:
        kind = m_act.group(1).capitalize()
        if kind.lower().startswith("pr"):
            kind = "Práctica"
        label = f"{kind} {m_act.group(2)}"
    else:
        stem = re.sub(r"-\d{5,}$", "", zpath.stem)
        label = stem.strip()[:36]
    return label, moodle_id


def scan_folder(
    folder_path: str,
    extra_roster_paths: Optional[List[str]] = None,
    guides_folder: Optional[str] = None,
) -> Dict[str, Any]:
    folder = Path(folder_path)
    if not folder.exists() or not folder.is_dir():
        raise FileNotFoundError(f"La carpeta no existe: {folder_path}")

    # 1. Listas oficiales (.xls, .xlsx excluyendo Calificaciones_*.xlsx, .csv)
    roster_candidates: List[Path] = []
    if extra_roster_paths:
        roster_candidates.extend(Path(p) for p in extra_roster_paths if Path(p).exists())
    for p in sorted(folder.iterdir()):
        if not p.is_file():
            continue
        low = p.name.lower()
        if low.startswith("~$") or low.startswith("calificaciones_"):
            continue
        if p.suffix.lower() in (".xls", ".xlsx", ".csv") and p not in roster_candidates:
            roster_candidates.append(p)

    students = load_rosters(roster_candidates)
    valid_roster_files = sorted({s["source_file"] for s in students})

    # 2. Archivos .zip (en raíz y 1 nivel de subcarpeta, omitiendo staging_*)
    zip_paths: List[Path] = []
    for p in sorted(folder.glob("*.zip")):
        zip_paths.append(p)
    for sub in sorted(folder.iterdir()):
        if sub.is_dir() and not sub.name.lower().startswith(("staging", ".", "__")):
            for p in sorted(sub.glob("*.zip")):
                zip_paths.append(p)

    activities: List[Dict[str, Any]] = []
    used_labels: Dict[str, int] = {}
    for idx, zp in enumerate(zip_paths):
        label, moodle_id = _label_from_zip(zp)
        if label in used_labels:
            used_labels[label] += 1
            label = f"{label} ({used_labels[label]})"
        else:
            used_labels[label] = 1
        pdf_cnt = docx_cnt = img_cnt = 0
        student_folders: Set[str] = set()
        try:
            with zipfile.ZipFile(zp, "r") as z:
                for info in z.infolist():
                    if info.is_dir():
                        continue
                    folder_name = info.filename.split("/")[0].split("_")[0].strip()
                    low_f = info.filename.lower()
                    if low_f.endswith(".pdf"):
                        pdf_cnt += 1
                        student_folders.add(folder_name)
                    elif low_f.endswith(".docx"):
                        docx_cnt += 1
                        student_folders.add(folder_name)
                    elif low_f.endswith((".jpg", ".jpeg", ".png")):
                        img_cnt += 1
                        student_folders.add(folder_name)
        except Exception:
            pass
        activities.append(
            {
                "id": f"act_{idx+1}",
                "label": label,
                "moodle_id": moodle_id,
                "zip_path": str(zp),
                "rel_path": str(zp.relative_to(folder)),
                "submissions_count": len(student_folders),
                "pdf_count": pdf_cnt,
                "docx_count": docx_cnt,
                "img_count": img_cnt,
                "is_open": False,
                "selected": True,
            }
        )

    # 3. Guías opcionales (.docx / .pdf)
    guides_found: List[str] = []
    g_dirs = [folder]
    if guides_folder and Path(guides_folder).is_dir():
        g_dirs.insert(0, Path(guides_folder))
    for gd in g_dirs:
        for p in sorted(gd.iterdir()):
            if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in (".docx", ".pdf"):
                if str(p) not in guides_found:
                    guides_found.append(str(p))

    # 4. Caché existente
    cache_path = folder / "calificador_cache.json"
    cached_evals = 0
    if cache_path.exists():
        try:
            cdata = json.loads(cache_path.read_text(encoding="utf-8"))
            cached_evals = len(cdata.get("evaluations", {}))
        except Exception:
            pass

    missing: List[str] = []
    if not students:
        missing.append("No se encontró lista oficial (.xls/.xlsx/.csv) en la carpeta.")
    if not activities:
        missing.append("No se encontraron archivos .zip de Moodle en la carpeta.")

    paralelos: Dict[str, int] = {}
    for st in students:
        paralelos[st["paralelo"]] = paralelos.get(st["paralelo"], 0) + 1

    return {
        "folder": str(folder),
        "lote_sugerido": folder.name,
        "rosters_found": valid_roster_files,
        "students_count": len(students),
        "paralelos": paralelos,
        "activities": activities,
        "guides_found": [Path(g).name for g in guides_found[:15]],
        "guides_paths": guides_found,
        "cached_evaluations": cached_evals,
        "missing": missing,
    }


# ---------------------------------------------------------------------------
# Extracción de entregas (PDF, imágenes onlinetext y DOCX)
# ---------------------------------------------------------------------------


def extract_activity_submissions(
    folder: Path,
    activity: Dict[str, Any],
    students_by_key: Dict[str, Dict[str, Any]],
) -> Dict[str, Dict[str, Any]]:
    zip_path = Path(activity["zip_path"])
    out_dir = folder / "staging_calificador" / clean_slug(activity["label"])
    out_dir.mkdir(parents=True, exist_ok=True)

    raw_by_student: Dict[str, Dict[str, Any]] = {}
    with zipfile.ZipFile(zip_path, "r") as z:
        for info in z.infolist():
            if info.is_dir():
                continue
            st_raw = info.filename.split("/")[0].split("_")[0].strip()
            st = students_by_key.get(norm_name_key(st_raw))
            if not st:
                continue
            nombre = st["nombre"]
            bucket = raw_by_student.setdefault(
                nombre, {"pdfs": [], "docxs": [], "images": [], "onlinetext": ""}
            )
            data = z.read(info)
            low = info.filename.lower()
            if low.endswith(".html"):
                bucket["onlinetext"] = html_to_text(data.decode("utf-8", errors="replace"))
            elif low.endswith(".pdf"):
                bucket["pdfs"].append((Path(info.filename).name, data))
            elif low.endswith(".docx"):
                bucket["docxs"].append((Path(info.filename).name, data))
            elif low.endswith((".jpg", ".jpeg", ".png")):
                bucket["images"].append((Path(info.filename).name, data))

    submissions: Dict[str, Dict[str, Any]] = {}
    for nombre, bucket in raw_by_student.items():
        entry: Dict[str, Any] = {
            "file_path": None,
            "file_type": "",  # "pdf" | "docx"
            "original_filename": "",
            "sha256": "",
            "pages": 0,
            "text_raw": "",
            "docx_images": [],
            "dhashes": [],
            "onlinetext": bucket["onlinetext"],
            "entregado_como_imagenes": False,
            "corrupt": False,
            "error_msg": "",
        }
        if bucket["pdfs"] or bucket["images"]:
            entry["file_type"] = "pdf"
            pdf_bytes: Optional[bytes] = None
            if bucket["pdfs"] and bucket["images"]:
                orig_name, base_pdf = bucket["pdfs"][0]
                img_names = ", ".join(n for n, _ in bucket["images"])
                entry["original_filename"] = f"{orig_name} + {img_names}"
                entry["entregado_como_imagenes"] = True
                try:
                    d1 = fitz.open(stream=base_pdf, filetype="pdf")
                    d2 = fitz.open(stream=images_to_pdf_bytes(bucket["images"]), filetype="pdf")
                    d1.insert_pdf(d2)
                    pdf_bytes = d1.tobytes()
                    d1.close()
                    d2.close()
                except Exception:
                    pdf_bytes = base_pdf
            elif bucket["pdfs"]:
                orig_name, pdf_bytes = bucket["pdfs"][0]
                entry["original_filename"] = orig_name
            else:
                try:
                    pdf_bytes = images_to_pdf_bytes(bucket["images"])
                    entry["original_filename"] = ", ".join(n for n, _ in bucket["images"])
                    entry["entregado_como_imagenes"] = True
                except Exception as exc:
                    entry["corrupt"] = True
                    entry["error_msg"] = f"Error convirtiendo imágenes: {exc}"
                    submissions[nombre] = entry
                    continue

            if not pdf_bytes:
                entry["corrupt"] = True
                entry["error_msg"] = "Archivo PDF vacío (0 bytes)."
                submissions[nombre] = entry
                continue

            clean_out = out_dir / f"{clean_slug(nombre)}.pdf"
            clean_out.write_bytes(pdf_bytes)
            entry["file_path"] = clean_out
            entry["sha256"] = hashlib.sha256(pdf_bytes).hexdigest()
            try:
                doc = fitz.open(stream=pdf_bytes, filetype="pdf")
                entry["pages"] = len(doc)
                texts, dhashes = [], []
                for page in doc:
                    texts.append(page.get_text("text"))
                    pix = page.get_pixmap(dpi=60, alpha=False)
                    pil_p = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    dhashes.append(compute_dhash(pil_p))
                doc.close()
                entry["text_raw"] = "\n".join(texts)
                entry["dhashes"] = dhashes
                if entry["pages"] == 0:
                    entry["corrupt"] = True
                    entry["error_msg"] = "PDF sin páginas legibles."
            except Exception as exc:
                entry["corrupt"] = True
                entry["error_msg"] = f"PDF corrupto: {exc}"

        elif bucket["docxs"]:
            entry["file_type"] = "docx"
            orig_name, docx_bytes = bucket["docxs"][0]
            entry["original_filename"] = orig_name
            if not docx_bytes:
                entry["corrupt"] = True
                entry["error_msg"] = "Archivo DOCX vacío (0 bytes)."
                submissions[nombre] = entry
                continue
            clean_out = out_dir / f"{clean_slug(nombre)}.docx"
            clean_out.write_bytes(docx_bytes)
            entry["file_path"] = clean_out
            entry["sha256"] = hashlib.sha256(docx_bytes).hexdigest()
            try:
                txt, imgs = extract_docx_content(docx_bytes)
                entry["text_raw"] = txt
                entry["docx_images"] = imgs
                entry["pages"] = max(1, len(txt) // 1800)
                if not txt.strip() and not imgs:
                    entry["corrupt"] = True
                    entry["error_msg"] = "DOCX sin contenido legible."
            except Exception as exc:
                entry["corrupt"] = True
                entry["error_msg"] = f"DOCX corrupto: {exc}"
        else:
            continue

        submissions[nombre] = entry
    return submissions


# ---------------------------------------------------------------------------
# Guías y pre-detección local de copias (0 tokens)
# ---------------------------------------------------------------------------


def find_matching_guide(activity_label: str, guides_paths: List[str]) -> Optional[Path]:
    m_num = re.search(r"(\d+)", activity_label)
    if not m_num:
        return None
    num = m_num.group(1)
    kind_tok = "practica" if "pr" in strip_accents(activity_label).lower() else "tarea"
    for gp in guides_paths:
        p = Path(gp)
        low = strip_accents(p.name).lower()
        if re.search(rf"{kind_tok}\s*{num}\b", low):
            return p
    return None


def load_guide_text_and_boilerplate(guide_path: Optional[Path]) -> Tuple[str, Set[str]]:
    if not guide_path or not guide_path.exists():
        return "", set()
    lines: Set[str] = set()
    raw_parts: List[str] = []
    try:
        if guide_path.suffix.lower() == ".docx":
            doc = docx.Document(str(guide_path))
            for p in doc.paragraphs:
                if p.text.strip():
                    raw_parts.append(p.text.strip())
                    nl = normalize_line(p.text)
                    if len(nl) >= 12:
                        lines.add(nl)
            for t in doc.tables:
                for r in t.rows:
                    for c in r.cells:
                        nl = normalize_line(c.text)
                        if len(nl) >= 12:
                            lines.add(nl)
        elif guide_path.suffix.lower() == ".pdf":
            doc = fitz.open(str(guide_path))
            for page in doc:
                txt = page.get_text("text")
                raw_parts.append(txt)
                for ln in txt.splitlines():
                    nl = normalize_line(ln)
                    if len(nl) >= 12:
                        lines.add(nl)
            doc.close()
    except Exception:
        pass
    return "\n".join(raw_parts)[:4500], lines


def extract_conclusions(text: str) -> str:
    norm_lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    joined = "\n".join(norm_lines)
    m = re.search(r"(?im)^\s*(?:\d+\.?\s*)?conclusiones\b", joined)
    if not m:
        return ""
    tail = joined[m.end() :]
    end_m = re.search(r"(?im)^\s*(?:\d+\.?\s*)?(?:anexos|bibliograf[ií]a|referencias)\b", tail)
    if end_m:
        tail = tail[: end_m.start()]
    clean = []
    for ln in tail.splitlines():
        nl = normalize_line(ln)
        if len(nl) < 15:
            continue
        if any(
            q in nl
            for q in (
                "se cumplio con los objetivos",
                "resulto facil o complicada",
                "que recomendaria a otro estudiante",
                "anadir cualquier otra conclusion",
                "las conclusiones se deben basar",
            )
        ):
            continue
        clean.append(nl)
    return " ".join(clean)


def detect_copy_candidates(
    submissions: Dict[str, Dict[str, Any]],
    guide_lines: Set[str],
    fotos_grupales: bool,
) -> Tuple[List[Dict[str, Any]], Dict[str, Tuple[float, str]], Dict[str, Dict[str, Any]]]:
    valid_names = sorted(n for n, s in submissions.items() if s["file_path"] and not s["corrupt"])
    max_sim: Dict[str, Tuple[float, str]] = {n: (0.0, "") for n in valid_names}
    candidates: List[Dict[str, Any]] = []

    # Construir texto propio filtrando plantilla y líneas comunes >35%
    student_lines: Dict[str, List[str]] = {}
    doc_freq: Dict[str, int] = {}
    for n in valid_names:
        seen: Set[str] = set()
        kept: List[str] = []
        for ln in submissions[n]["text_raw"].splitlines():
            nl = normalize_line(ln)
            if len(nl) < 20 or nl in guide_lines:
                continue
            if any(h in nl for h in ("universidad nacional de loja", "facultad de la energia")):
                continue
            kept.append(nl)
            if nl not in seen:
                seen.add(nl)
                doc_freq[nl] = doc_freq.get(nl, 0) + 1
        student_lines[n] = kept

    freq_thresh = max(2, int(len(valid_names) * 0.35))
    text_features: Dict[str, Dict[str, Any]] = {}
    for n in valid_names:
        filtered = [ln for ln in student_lines[n] if doc_freq.get(ln, 0) <= freq_thresh]
        own_text = " ".join(filtered)
        words = own_text.split()
        shingles = {" ".join(words[i : i + 5]) for i in range(len(words) - 4)} if len(words) >= 5 else set()
        text_features[n] = {
            "own_text": own_text,
            "shingles": shingles,
            "conclusions": extract_conclusions(submissions[n]["text_raw"]),
        }

    for i in range(len(valid_names)):
        for j in range(i + 1, len(valid_names)):
            a, b = valid_names[i], valid_names[j]
            sa, sb = submissions[a], submissions[b]
            fa, fb = text_features[a], text_features[b]

            same_sha = sa["sha256"] == sb["sha256"]
            jacc = len(fa["shingles"] & fb["shingles"]) / len(fa["shingles"] | fb["shingles"]) if (fa["shingles"] and fb["shingles"]) else 0.0
            seq_own = (
                difflib.SequenceMatcher(None, fa["own_text"][:5000], fb["own_text"][:5000]).ratio()
                if len(fa["own_text"]) >= 300 and len(fb["own_text"]) >= 300
                else 0.0
            )
            sim_concl = (
                difflib.SequenceMatcher(None, fa["conclusions"][:2500], fb["conclusions"][:2500]).ratio()
                if len(fa["conclusions"]) >= 120 and len(fb["conclusions"]) >= 120
                else 0.0
            )

            img_pages = 0
            img_ratio = 0.0
            if not fotos_grupales and sa["dhashes"] and sb["dhashes"]:
                for ha in sa["dhashes"]:
                    for hb in sb["dhashes"]:
                        if hamming_dist(ha, hb) <= 6:
                            img_pages += 1
                            break
                img_ratio = img_pages / max(1, min(sa["pages"], sb["pages"]))

            score = 1.0 if same_sha else max(jacc, seq_own, sim_concl, img_ratio)
            if score > max_sim[a][0]:
                max_sim[a] = (score, b)
            if score > max_sim[b][0]:
                max_sim[b] = (score, a)

            is_cand = False
            reason = ""
            if same_sha:
                is_cand, reason = True, "archivo_identico"
            elif not fotos_grupales and img_pages >= 1:
                is_cand, reason = True, f"paginas_escaneadas_similares({img_pages})"
            elif len(fa["conclusions"]) >= 120 and len(fb["conclusions"]) >= 120 and sim_concl >= 0.68:
                is_cand, reason = True, f"conclusiones_similares({sim_concl:.2f})"
            elif len(fa["own_text"]) >= 400 and len(fb["own_text"]) >= 400 and (jacc >= 0.35 or seq_own >= 0.62):
                is_cand, reason = True, f"texto_similar({max(jacc, seq_own):.2f})"

            if is_cand:
                candidates.append({"a": a, "b": b, "score": round(score, 3), "reason": reason})

    return candidates, max_sim, text_features


# ---------------------------------------------------------------------------
# Cliente Gemini 3.8 Flash con Caché Atómica y Cancelación
# ---------------------------------------------------------------------------


class CancelledError(Exception):
    pass


class GradingSession:
    def __init__(self, cache_path: Path, cancel_event: threading.Event, log_cb: Callable[[str], None]):
        self.client = genai.Client()
        self.cache_path = cache_path
        self.cancel_event = cancel_event
        self.log = log_cb
        self.lock = threading.Lock()
        self.cache = self._load_cache()
        self.run_in_tokens = 0
        self.run_out_tokens = 0

    def _load_cache(self) -> Dict[str, Any]:
        if self.cache_path.exists():
            try:
                return json.loads(self.cache_path.read_text(encoding="utf-8"))
            except Exception:
                pass
        return {
            "specs": {},
            "evaluations": {},
            "copy_checks": {},
            "stats": {"input_tokens": 0, "output_tokens": 0, "total_tokens": 0},
        }

    def _save_cache(self) -> None:
        with self.lock:
            tmp = self.cache_path.with_suffix(".tmp")
            tmp.write_text(json.dumps(self.cache, ensure_ascii=False, indent=2), encoding="utf-8")
            tmp.replace(self.cache_path)

    def _check_cancel(self) -> None:
        if self.cancel_event.is_set():
            raise CancelledError("Operación cancelada por el usuario.")

    def _build_submission_parts(self, sub: Dict[str, Any]) -> List[Dict[str, Any]]:
        parts: List[Dict[str, Any]] = []
        if sub["file_type"] == "pdf":
            raw = sub["file_path"].read_bytes()
            if len(raw) <= INLINE_PDF_MAX_BYTES:
                b64 = base64.b64encode(raw).decode("ascii")
                parts.append({"type": "document", "data": b64, "mime_type": "application/pdf"})
            else:
                uploaded = self.client.files.upload(file=str(sub["file_path"]))
                parts.append({"type": "document", "uri": uploaded.uri, "mime_type": "application/pdf"})
        elif sub["file_type"] == "docx":
            parts.append({"type": "text", "text": f"--- CONTENIDO DEL DOCUMENTO DOCX ---\n{sub['text_raw'][:22000]}"})
            for mime, img_bytes in sub.get("docx_images", [])[:6]:
                b64_img = base64.b64encode(img_bytes).decode("ascii")
                parts.append({"type": "image", "data": b64_img, "mime_type": mime})
        return parts

    def _call(self, input_payload: Any, schema_dict: dict, max_out: int = 2048) -> Tuple[str, Tuple[int, int, int]]:
        self._check_cancel()
        last_err = None
        for attempt in range(5):
            self._check_cancel()
            try:
                resp = self.client.interactions.create(
                    model=MODEL_ID,
                    input=input_payload,
                    store=False,
                    timeout=60.0,
                    generation_config={
                        "temperature": 0.2,
                        "thinking_level": "low",
                        "max_output_tokens": max_out,
                    },
                    response_format={
                        "type": "text",
                        "mime_type": "application/json",
                        "schema": schema_dict,
                    },
                )
                u = getattr(resp, "usage", None)
                in_t = int(getattr(u, "total_input_tokens", 0) or getattr(u, "input_tokens", 0) or 0) if u else 0
                out_t = int(getattr(u, "total_output_tokens", 0) or getattr(u, "output_tokens", 0) or 0) if u else 0
                tot_t = int(getattr(u, "total_tokens", 0) or (in_t + out_t)) if u else 0
                with self.lock:
                    self.run_in_tokens += in_t
                    self.run_out_tokens += out_t
                    self.cache["stats"]["input_tokens"] += in_t
                    self.cache["stats"]["output_tokens"] += out_t
                    self.cache["stats"]["total_tokens"] += tot_t
                return resp.output_text, (in_t, out_t, tot_t)
            except CancelledError:
                raise
            except Exception as exc:
                msg = str(exc)
                last_err = exc
                if any(k in msg.lower() for k in ("429", "503", "resource_exhausted", "timeout")):
                    wait = min(30, 3 * (2**attempt))
                    self.log(f"[Reintento] Esperando {wait}s por límite de API...")
                    for _ in range(wait * 2):
                        self._check_cancel()
                        time.sleep(0.5)
                    continue
                raise
        raise RuntimeError(f"Error tras 5 reintentos: {last_err}")

    def infer_syllabus(self, act_label: str, submissions: Dict[str, Dict[str, Any]]) -> str:
        cache_key = f"SPEC::{act_label}"
        with self.lock:
            if cache_key in self.cache["specs"]:
                return self.cache["specs"][cache_key]

        valid = [s for s in submissions.values() if s["file_path"] and not s["corrupt"]]
        if not valid:
            return ""
        valid.sort(key=lambda x: x["pages"])
        i1 = min(len(valid) - 1, int(len(valid) * 0.70))
        i2 = min(len(valid) - 1, int(len(valid) * 0.85))
        samples = [valid[i1]] if i1 == i2 else [valid[i1], valid[i2]]

        payload: List[Dict[str, Any]] = []
        for s in samples:
            payload.extend(self._build_submission_parts(s))
        payload.append(
            {
                "type": "text",
                "text": (
                    f"Estas entregas corresponden a '{act_label}'. Extrae un temario canónico claro con el tema "
                    "y la lista exacta de ejercicios/apartados que pedía esta actividad."
                ),
            }
        )
        raw, _ = self._call(payload, TemarioActividad.model_json_schema(), max_out=1024)
        spec = TemarioActividad.model_validate_json(raw)
        txt = f"Tema: {spec.titulo_tema}\nRequisitos:\n" + "\n".join(f"- {r}" for r in spec.requisitos) + f"\nCriterio: {spec.resumen_criterio}"
        with self.lock:
            self.cache["specs"][cache_key] = txt
        self._save_cache()
        return txt

    def evaluate_submission(
        self,
        act_label: str,
        student_name: str,
        sub: Dict[str, Any],
        rubric_cfg: Dict[str, Any],
        rubric_hash: str,
        guide_context: str,
    ) -> Dict[str, Any]:
        cache_key = f"{act_label}::{student_name}::{sub['sha256']}::{rubric_hash}"
        with self.lock:
            if cache_key in self.cache["evaluations"]:
                return self.cache["evaluations"][cache_key]

        self._check_cancel()
        escala_max = rubric_cfg.get("escala_max", 10)
        notas_perm = rubric_cfg.get("notas_permitidas") or []
        nota_copia = rubric_cfg.get("nota_copia", 5)
        notas_indiv = [n for n in notas_perm if n != nota_copia]
        escala_str = (
            f"Asigna EXCLUSIVAMENTE uno de estos valores numéricos: {notas_indiv}."
            if notas_indiv
            else f"Asigna una nota numérica entre 0 y {escala_max}."
        )

        extra = ""
        if sub.get("entregado_como_imagenes"):
            extra += "\nNOTA DE ENTREGA: El estudiante subió imágenes sueltas en Moodle en lugar de un PDF consolidado (penaliza solo presentación si la rúbrica lo contempla)."
        if sub.get("onlinetext"):
            extra += f"\nComentario del estudiante en Moodle: \"{sub['onlinetext']}\""

        guide_block = f"\nREQUISITOS / GUÍA DE LA ACTIVIDAD:\n{guide_context}\n" if guide_context else ""

        prompt = (
            f"Eres un docente universitario calificando '{act_label}' del estudiante '{student_name}'.\n"
            f"Archivo entregado: '{sub['original_filename']}'.{extra}\n"
            f"{guide_block}\n"
            f"RÚBRICA DEL DOCENTE ({escala_str}):\n{rubric_cfg['rubrica_texto']}\n\n"
            "INSTRUCCIONES DE RETROALIMENTACIÓN:\n"
            "- Redacta 'retroalimentacion' en español natural, tono humano, cercano y amable de docente hacia estudiante (1-2 oraciones, 15-40 palabras).\n"
            "- Evita muletillas robóticas ('Cabe destacar', 'Se evidencia un sólido dominio').\n"
            "- Indica concretamente qué estuvo bien o qué faltó para mejorar."
        )

        payload = self._build_submission_parts(sub) + [{"type": "text", "text": prompt}]
        raw, usage = self._call(payload, EvaluacionEntrega.model_json_schema(), max_out=2048)
        parsed = EvaluacionEntrega.model_validate_json(raw).model_dump()

        # Ajustar nota a la escala permitida por seguridad
        nota = float(parsed["nota"])
        if notas_indiv:
            nota = min(notas_indiv, key=lambda x: abs(x - nota))
        else:
            nota = max(0.0, min(float(escala_max), round(nota, 2)))
            if nota.is_integer():
                nota = int(nota)
        parsed["nota"] = nota
        parsed["usage"] = {"input": usage[0], "output": usage[1], "total": usage[2]}

        with self.lock:
            self.cache["evaluations"][cache_key] = parsed
        self._save_cache()
        return parsed

    def confirm_copy(
        self,
        act_label: str,
        cand: Dict[str, Any],
        sub_a: Dict[str, Any],
        sub_b: Dict[str, Any],
        feat_a: Dict[str, Any],
        feat_b: Dict[str, Any],
        fotos_grupales: bool,
    ) -> Dict[str, Any]:
        a, b = cand["a"], cand["b"]
        cache_key = f"COPY::{act_label}::{a}||{b}::{sub_a['sha256'][:8]}::{sub_b['sha256'][:8]}"
        with self.lock:
            if cache_key in self.cache["copy_checks"]:
                return self.cache["copy_checks"][cache_key]

        self._check_cancel()
        if fotos_grupales:
            regla = (
                "Los estudiantes trabajan en grupo en el laboratorio, por lo que compartir fotos o mediciones "
                "es NORMAL y NO es copia. Dictamina es_copia=True ÚNICAMENTE si copiaron textualmente "
                "conclusiones, respuestas o desarrollo redactado."
            )
            payload: Any = (
                f"Compara estos dos informes de '{act_label}'.\nREGLA: {regla}\n\n"
                f"--- A: {a} ---\n[Conclusiones]: {feat_a['conclusions'][:1800]}\n[Texto propio]: {feat_a['own_text'][:2200]}\n\n"
                f"--- B: {b} ---\n[Conclusiones]: {feat_b['conclusions'][:1800]}\n[Texto propio]: {feat_b['own_text'][:2200]}"
            )
        else:
            regla = (
                "La actividad es estrictamente individual. Dictamina es_copia=True si subieron las mismas fotos/hojas "
                "escaneadas, misma caligrafía exacta o desarrollo textual copiado. Coincidir en el resultado matemático "
                "con desarrollo propio NO es copia."
            )
            payload = (
                self._build_submission_parts(sub_a)
                + self._build_submission_parts(sub_b)
                + [
                    {
                        "type": "text",
                        "text": f"Compara las entregas de A ({a}) y B ({b}) para '{act_label}' (señal: {cand['reason']}).\nREGLA: {regla}",
                    }
                ]
            )

        raw, _ = self._call(payload, DictamenCopia.model_json_schema(), max_out=1024)
        parsed = DictamenCopia.model_validate_json(raw).model_dump()
        with self.lock:
            self.cache["copy_checks"][cache_key] = parsed
        self._save_cache()
        return parsed


# ---------------------------------------------------------------------------
# Exportación a Excel (3 pestañas) y JSON Moodle (schema_version 1.0)
# ---------------------------------------------------------------------------


def export_outputs(
    folder: Path,
    lote_name: str,
    students: List[Dict[str, Any]],
    activities: List[Dict[str, Any]],
    records: Dict[Tuple[str, str], Dict[str, Any]],
    escala_max: float = 10,
    nota_copia: float = 5,
) -> Tuple[Path, Path]:
    slug = clean_slug(lote_name)
    excel_path = folder / f"Calificaciones_{slug}.xlsx"
    json_path = folder / f"notas_moodle_{slug}.json"

    # --- Excel ---
    wb = openpyxl.Workbook()
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10.5)
    bold_font = Font(name="Calibri", size=10.5, bold=True)
    thin = Side(style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def fill_for_grade(val: Any):
        if val is None or val == "":
            return None
        try:
            v = float(val)
        except Exception:
            return None
        if v == 0:
            return PatternFill("solid", fgColor="F4CCCC")
        if v == float(nota_copia):
            return PatternFill("solid", fgColor="F8CBAD")
        ratio = v / max(1.0, float(escala_max))
        if ratio >= 0.95:
            return PatternFill("solid", fgColor="E2EFDA")
        if ratio >= 0.85:
            return PatternFill("solid", fgColor="EAF4E2")
        if ratio >= 0.75:
            return PatternFill("solid", fgColor="FFF2CC")
        return PatternFill("solid", fgColor="FCE4D6")

    act_labels = [a["label"] for a in activities]
    cols = ["Nro.", "Apellidos y Nombres"] + act_labels

    # Pestaña 1: Calificaciones
    ws1 = wb.active
    ws1.title = "Calificaciones"
    ws1.append(cols)
    for c_idx in range(1, len(cols) + 1):
        c = ws1.cell(row=1, column=c_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws1.row_dimensions[1].height = 26

    for st in students:
        row_vals = [st["nro"], st["nombre"]] + [
            records.get((a["label"], st["nombre"]), {}).get("nota_final") for a in activities
        ]
        ws1.append(row_vals)
        r = ws1.max_row
        ws1.row_dimensions[r].height = 20
        for c_idx in range(1, len(cols) + 1):
            c = ws1.cell(row=r, column=c_idx)
            c.font = bold_font if c_idx >= 3 else body_font
            c.border = border
            c.alignment = Alignment(horizontal="left" if c_idx == 2 else "center", vertical="center")
            if c_idx >= 3:
                f = fill_for_grade(c.value)
                if f:
                    c.fill = f

    ws1.column_dimensions["A"].width = 7
    ws1.column_dimensions["B"].width = 42
    for idx in range(3, len(cols) + 1):
        ws1.column_dimensions[get_column_letter(idx)].width = 14
    ws1.freeze_panes = "C2"

    # Pestaña 2: Retroalimentación
    ws2 = wb.create_sheet("Retroalimentación")
    ws2.append(cols)
    for c_idx in range(1, len(cols) + 1):
        c = ws2.cell(row=1, column=c_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws2.row_dimensions[1].height = 26

    for st in students:
        row_vals = [st["nro"], st["nombre"]] + [
            records.get((a["label"], st["nombre"]), {}).get("retroalimentacion", "") for a in activities
        ]
        ws2.append(row_vals)
        r = ws2.max_row
        ws2.row_dimensions[r].height = 46
        for c_idx in range(1, len(cols) + 1):
            c = ws2.cell(row=r, column=c_idx)
            c.font = body_font
            c.border = border
            if c_idx == 1:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 2:
                c.alignment = Alignment(horizontal="left", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    ws2.column_dimensions["A"].width = 7
    ws2.column_dimensions["B"].width = 40
    for idx in range(3, len(cols) + 1):
        ws2.column_dimensions[get_column_letter(idx)].width = 44
    ws2.freeze_panes = "C2"

    # Pestaña 3: Auditoría y Copias
    ws3 = wb.create_sheet("Auditoría y Copias")
    cols3 = [
        "Actividad",
        "Nro.",
        "Paralelo",
        "Apellidos y Nombres",
        "Estado",
        "Archivo",
        "Nota IA",
        "Similitud Máx (%)",
        "Compañero Similar",
        "Copia Confirmada",
        "Nota Final",
        "Presentación",
        "Completo",
        "Procedimiento",
        "Evidencia",
        "Conclusiones",
        "Nombre Carátula",
        "Observación Docente",
        "Comentario Moodle",
    ]
    ws3.append(cols3)
    for c_idx in range(1, len(cols3) + 1):
        c = ws3.cell(row=1, column=c_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws3.row_dimensions[1].height = 28

    for a in activities:
        for st in students:
            rec = records.get((a["label"], st["nombre"]))
            if not rec:
                continue
            ws3.append(
                [
                    a["label"],
                    st["nro"],
                    st["paralelo"],
                    st["nombre"],
                    rec["estado"],
                    rec["archivo"],
                    rec["nota_ia"],
                    round(rec["sim_max"] * 100, 1),
                    rec["sim_peer"],
                    "SÍ" if rec["copia_confirmada"] else "No",
                    rec["nota_final"],
                    rec["presentacion"],
                    rec["completo"],
                    rec["procedimiento"],
                    rec["evidencia"],
                    rec["conclusiones"],
                    rec["nombre_caratula"],
                    rec["observacion_docente"],
                    rec["onlinetext"],
                ]
            )
            r = ws3.max_row
            for c_idx in range(1, len(cols3) + 1):
                c = ws3.cell(row=r, column=c_idx)
                c.font = body_font
                c.border = border
                c.alignment = Alignment(
                    horizontal="center" if c_idx in (1, 2, 7, 8, 10, 11, 12, 13, 14, 15, 16) else "left",
                    vertical="center",
                    wrap_text=True,
                )
            f = fill_for_grade(rec["nota_final"])
            if f:
                ws3.cell(row=r, column=11).fill = f

    ws3.auto_filter.ref = f"A1:{get_column_letter(len(cols3))}{ws3.max_row}"
    ws3.freeze_panes = "E2"
    widths3 = [14, 6, 12, 36, 16, 28, 10, 12, 32, 12, 11, 12, 11, 13, 11, 12, 26, 42, 32]
    for idx, w in enumerate(widths3, start=1):
        ws3.column_dimensions[get_column_letter(idx)].width = w

    wb.save(excel_path)

    # --- JSON estándar Moodle (schema_version 1.0) ---
    json_activities: Dict[str, Any] = {}
    for idx, a in enumerate(activities, start=1):
        aid = a.get("moodle_id") or f"sin_id_{idx}"
        rows_json = []
        for st in students:
            rec = records.get((a["label"], st["nombre"]), {})
            rows_json.append(
                {
                    "n": st["nombre"],
                    "k": st["key"],
                    "e": st.get("email", ""),
                    "g": rec.get("nota_final"),
                    "r": rec.get("retroalimentacion", ""),
                }
            )
        json_activities[aid] = {"label": a["label"], "rows": rows_json}

    payload = {
        "schema_version": "1.0",
        "lote": lote_name,
        "generado": datetime.date.today().isoformat(),
        "base_url": "https://eva.unl.edu.ec",
        "activities": json_activities,
    }
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return excel_path, json_path


# ---------------------------------------------------------------------------
# Orquestador de trabajos (Piloto / Completo / Cancelable)
# ---------------------------------------------------------------------------


def run_grading_job(
    job_state: Dict[str, Any],
    cancel_event: threading.Event,
    params: Dict[str, Any],
) -> None:
    def log(msg: str) -> None:
        ts = datetime.datetime.now().strftime("%H:%M:%S")
        job_state["logs"].append(f"[{ts}] {msg}")
        if len(job_state["logs"]) > 120:
            job_state["logs"] = job_state["logs"][-120:]

    folder = Path(params["folder"])
    lote_name = params.get("lote_name") or folder.name
    rubric_cfg = params["rubric"]
    rubric_hash = compute_rubric_hash(rubric_cfg)
    mode = params.get("mode", "full")  # "pilot" | "full"
    max_workers = int(params.get("max_workers", 4))
    selected_activities = [a for a in params["activities"] if a.get("selected", True)]
    guides_paths = params.get("guides_paths") or []
    roster_paths = [Path(p) for p in params.get("roster_paths", []) if Path(p).exists()]

    # Cargar estudiantes (o fallback desde ZIPs si el usuario lo aprobó)
    if roster_paths:
        students = load_rosters(roster_paths)
    else:
        scan = scan_folder(str(folder), guides_folder=params.get("guides_folder"))
        students = load_rosters([folder / r for r in scan["rosters_found"]])
    if not students and params.get("use_zip_names_fallback"):
        students = build_students_from_zips([Path(a["zip_path"]) for a in selected_activities])
    if not students:
        job_state["state"] = "error"
        job_state["error"] = "No hay lista de estudiantes. Selecciona un archivo .xls/.xlsx/.csv o activa el modo desde ZIP."
        return

    students_by_key = {s["key"]: s for s in students}
    cache_path = folder / "calificador_cache.json"
    session = GradingSession(cache_path, cancel_event, log)

    records: Dict[Tuple[str, str], Dict[str, Any]] = {}
    job_state["records_ref"] = records
    job_state["students_ref"] = students
    job_state["activities_ref"] = selected_activities
    job_state["lote_name"] = lote_name
    job_state["rubric_cfg"] = rubric_cfg

    try:
        # Extracción previa
        extracted: Dict[str, Dict[str, Any]] = {}
        total_to_eval = 0
        for act in selected_activities:
            if cancel_event.is_set():
                raise CancelledError("Cancelado antes de extraer.")
            subs = extract_activity_submissions(folder, act, students_by_key)
            extracted[act["label"]] = subs
            valid_cnt = sum(1 for s in subs.values() if s["file_path"] and not s["corrupt"])
            total_to_eval += valid_cnt
            log(f"Extraído {act['label']}: {len(subs)}/{len(students)} entregas.")

        if mode == "pilot":
            # Seleccionar hasta 3 entregas representativas
            pilot_items: List[Tuple[Dict[str, Any], str, Dict[str, Any]]] = []
            for act in selected_activities:
                subs = extracted[act["label"]]
                for st in students:
                    sub = subs.get(st["nombre"])
                    if sub and sub["file_path"] and not sub["corrupt"]:
                        pilot_items.append((act, st["nombre"], sub))
                        break
                if len(pilot_items) >= 3:
                    break
            if len(pilot_items) < 3 and selected_activities:
                act0 = selected_activities[0]
                subs0 = extracted[act0["label"]]
                already = {n for _, n, _ in pilot_items}
                for st in students:
                    sub = subs0.get(st["nombre"])
                    if sub and sub["file_path"] and not sub["corrupt"] and st["nombre"] not in already:
                        pilot_items.append((act0, st["nombre"], sub))
                        if len(pilot_items) >= 3:
                            break

            job_state["total"] = len(pilot_items)
            job_state["done"] = 0
            for act, st_name, sub in pilot_items:
                if cancel_event.is_set():
                    raise CancelledError("Piloto cancelado.")
                job_state["current_item"] = f"{act['label']} — {st_name}"
                gpath = find_matching_guide(act["label"], guides_paths)
                g_text, _ = load_guide_text_and_boilerplate(gpath)
                if not g_text and rubric_cfg.get("inferir_temario"):
                    log(f"Infiriendo temario de {act['label']}...")
                    g_text = session.infer_syllabus(act["label"], extracted[act["label"]])
                ev = session.evaluate_submission(act["label"], st_name, sub, rubric_cfg, rubric_hash, g_text)
                job_state["pilot_results"].append(
                    {
                        "actividad": act["label"],
                        "estudiante": st_name,
                        "archivo": sub["original_filename"],
                        "nota": ev["nota"],
                        "retroalimentacion": ev["retroalimentacion"],
                        "observacion": ev["observacion_docente"],
                    }
                )
                job_state["done"] += 1
                job_state["input_tokens"] = session.run_in_tokens
                job_state["output_tokens"] = session.run_out_tokens
                job_state["cost_usd"] = round(
                    (session.run_in_tokens / 1e6) * PRICE_STD_IN + (session.run_out_tokens / 1e6) * PRICE_STD_OUT,
                    4,
                )
                log(f"[Piloto] {act['label']} | {st_name} -> Nota {ev['nota']}")
            job_state["state"] = "completed"
            job_state["current_item"] = "Piloto completado"
            return

        # --- Modo completo ---
        job_state["total"] = max(1, total_to_eval)
        job_state["done"] = 0

        for act in selected_activities:
            if cancel_event.is_set():
                raise CancelledError("Cancelado por el usuario.")
            label = act["label"]
            is_open = bool(act.get("is_open", False))
            subs = extracted[label]

            gpath = find_matching_guide(label, guides_paths)
            g_text, g_lines = load_guide_text_and_boilerplate(gpath)
            if not g_text and rubric_cfg.get("inferir_temario"):
                log(f"Infiriendo temario canónico de {label}...")
                g_text = session.infer_syllabus(label, subs)

            cands, max_sim, text_feats = detect_copy_candidates(
                subs, g_lines, bool(rubric_cfg.get("fotos_grupales", False))
            )
            log(f"{label}: evaluando entregas válidas (candidatos copia local: {len(cands)})...")

            eval_results: Dict[str, Dict[str, Any]] = {}
            with ThreadPoolExecutor(max_workers=max_workers) as pool:
                fut_map = {}
                for st in students:
                    name = st["nombre"]
                    sub = subs.get(name)
                    if sub and sub["file_path"] and not sub["corrupt"]:
                        fut = pool.submit(
                            session.evaluate_submission,
                            label,
                            name,
                            sub,
                            rubric_cfg,
                            rubric_hash,
                            g_text,
                        )
                        fut_map[fut] = name

                for fut in as_completed(fut_map):
                    name = fut_map[fut]
                    if cancel_event.is_set():
                        for f in fut_map:
                            f.cancel()
                        break
                    try:
                        ev = fut.result()
                        eval_results[name] = ev
                        job_state["done"] += 1
                        job_state["current_item"] = f"{label} — {name}"
                        job_state["input_tokens"] = session.run_in_tokens
                        job_state["output_tokens"] = session.run_out_tokens
                        job_state["cost_usd"] = round(
                            (session.run_in_tokens / 1e6) * PRICE_STD_IN
                            + (session.run_out_tokens / 1e6) * PRICE_STD_OUT,
                            4,
                        )
                    except CancelledError:
                        for f in fut_map:
                            f.cancel()
                        break

            # Guardar parcial en records incluso si se canceló a mitad de actividad
            copied_students: Dict[str, Tuple[str, str]] = {}
            if not cancel_event.is_set():
                for cand in cands:
                    if cancel_event.is_set():
                        break
                    a, b = cand["a"], cand["b"]
                    if a not in eval_results or b not in eval_results:
                        continue
                    if float(eval_results[a]["nota"]) == 0 or float(eval_results[b]["nota"]) == 0:
                        continue
                    verdict = session.confirm_copy(
                        label,
                        cand,
                        subs[a],
                        subs[b],
                        text_feats[a],
                        text_feats[b],
                        bool(rubric_cfg.get("fotos_grupales", False)),
                    )
                    if verdict["es_copia"]:
                        log(f"[COPIA CONFIRMADA] {label}: {a} <-> {b} ({verdict['parte_copiada']})")
                        job_state["copy_alerts"].append(
                            {"actividad": label, "a": a, "b": b, "motivo": verdict["parte_copiada"]}
                        )
                        copied_students[a] = (b, verdict["parte_copiada"])
                        copied_students[b] = (a, verdict["parte_copiada"])

            nota_copia = rubric_cfg.get("nota_copia", 5)
            for st in students:
                name = st["nombre"]
                sub = subs.get(name)
                sim_val, sim_peer = max_sim.get(name, (0.0, ""))

                if not sub or not sub["file_path"]:
                    records[(label, name)] = {
                        "estado": "Pendiente" if is_open else "No entregó",
                        "archivo": "-",
                        "nota_ia": "" if is_open else 0,
                        "sim_max": 0.0,
                        "sim_peer": "",
                        "copia_confirmada": False,
                        "nota_final": None if is_open else 0,
                        "presentacion": "-",
                        "completo": "-",
                        "procedimiento": "-",
                        "evidencia": "-",
                        "conclusiones": "-",
                        "nombre_caratula": "-",
                        "retroalimentacion": "Pendiente de entrega (plazo abierto)." if is_open else "No se registra entrega para esta actividad.",
                        "observacion_docente": "Plazo aún abierto." if is_open else "Sin entrega en Moodle.",
                        "onlinetext": sub["onlinetext"] if sub else "",
                    }
                    continue

                if sub["corrupt"]:
                    records[(label, name)] = {
                        "estado": "Archivo inválido",
                        "archivo": sub["original_filename"],
                        "nota_ia": 0,
                        "sim_max": 0.0,
                        "sim_peer": "",
                        "copia_confirmada": False,
                        "nota_final": 0,
                        "presentacion": "No",
                        "completo": "No",
                        "procedimiento": "No",
                        "evidencia": "No",
                        "conclusiones": "No",
                        "nombre_caratula": "-",
                        "retroalimentacion": "El archivo subido no se pudo abrir o está vacío; por favor verifícalo antes de enviarlo.",
                        "observacion_docente": sub["error_msg"],
                        "onlinetext": sub["onlinetext"],
                    }
                    continue

                if name not in eval_results:
                    # Quedó pendiente por cancelación
                    records[(label, name)] = {
                        "estado": "Cancelado (sin evaluar)",
                        "archivo": sub["original_filename"],
                        "nota_ia": "",
                        "sim_max": sim_val,
                        "sim_peer": sim_peer,
                        "copia_confirmada": False,
                        "nota_final": None,
                        "presentacion": "-",
                        "completo": "-",
                        "procedimiento": "-",
                        "evidencia": "-",
                        "conclusiones": "-",
                        "nombre_caratula": "-",
                        "retroalimentacion": "",
                        "observacion_docente": "Proceso cancelado antes de evaluar esta entrega.",
                        "onlinetext": sub["onlinetext"],
                    }
                    continue

                ev = eval_results[name]
                nota_ia = ev["nota"]
                copia_info = copied_students.get(name)
                if copia_info:
                    peer_name, parte = copia_info
                    nota_final = nota_copia
                    retro = (
                        f"Se detectó copia en {parte} con otro informe; recuerda que la redacción "
                        "y desarrollo del trabajo entregado deben ser individuales."
                    )
                    obs = f"COPIA con {peer_name} ({parte}). Nota previa: {nota_ia}."
                else:
                    nota_final = nota_ia
                    retro = ev["retroalimentacion"]
                    obs = ev["observacion_docente"]

                records[(label, name)] = {
                    "estado": "Entregado" if float(nota_ia) > 0 else "Fuera de tema",
                    "archivo": sub["original_filename"],
                    "nota_ia": nota_ia,
                    "sim_max": sim_val,
                    "sim_peer": sim_peer,
                    "copia_confirmada": bool(copia_info),
                    "nota_final": nota_final,
                    "presentacion": "Sí" if ev["presentacion_buena"] else "No",
                    "completo": "Sí" if ev["completo"] else "No",
                    "procedimiento": "Sí" if ev["procedimiento_correcto"] else "No",
                    "evidencia": "Sí" if ev["evidencia_suficiente"] else "No",
                    "conclusiones": "Sí" if ev["conclusiones_buenas"] else "No",
                    "nombre_caratula": ev["nombre_en_documento"],
                    "retroalimentacion": retro,
                    "observacion_docente": obs,
                    "onlinetext": sub["onlinetext"],
                }

            if cancel_event.is_set():
                raise CancelledError("Cancelado por el usuario.")

        excel_path, json_path = export_outputs(
            folder,
            lote_name,
            students,
            selected_activities,
            records,
            escala_max=float(rubric_cfg.get("escala_max", 10)),
            nota_copia=float(rubric_cfg.get("nota_copia", 5)),
        )
        job_state["outputs"] = {"excel_path": str(excel_path), "json_path": str(json_path)}
        job_state["state"] = "completed"
        job_state["current_item"] = "Completado"
        log(f"Listo: {excel_path.name} y {json_path.name} generados.")

    except CancelledError:
        job_state["state"] = "cancelled"
        job_state["current_item"] = f"Cancelado ({job_state['done']}/{job_state['total']} guardados en caché)"
        log("Proceso cancelado de forma segura. Todo lo evaluado quedó guardado en caché.")
    except Exception as exc:
        job_state["state"] = "error"
        job_state["error"] = str(exc)
        log(f"[ERROR] {exc}")

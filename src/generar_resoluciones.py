#!/usr/bin/env python3
"""Genera resoluciones (DOCX y PDF) desde consolidados Excel + plantillas DOCX.

Flujo:
- Lee config desde config.json del proyecto (sección "resoluciones")
- Por job, recorre filas del Excel y reemplaza {{placeholder}} por valores
- Escribe DOCX por fila y opcionalmente lo convierte a PDF usando LibreOffice

Notas:
- Normaliza placeholders fragmentados por Word en múltiples runs XML.
- Reemplaza en todos los XML bajo word/*.xml para cubrir headers/footers.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

import openpyxl


PLACEHOLDER_RE = re.compile(r"\{\{([^{}<>]+)\}\}")

# Field constants matching consolidado columns and template placeholders
ESTABLECIMIENTO_FIELD = "establecimiento"
TOTAL_HORAS_CONTRATA_FIELD = "total_a_contrata"
PIE_AC_BASICA_FIELD = "pie_ac_basica"
PIE_AC_MEDIA_FIELD = "pie_ac_media"
SEP_AC_BASICA_FIELD = "sep_ac_basica"
SEP_AC_MEDIA_FIELD = "sep_ac_media"

# Hour fields that should show empty string when value is 0
ZERO_AS_EMPTY_FIELDS = {
    "general_ac_basica",
    "general_ac_media",
    PIE_AC_BASICA_FIELD,
    PIE_AC_MEDIA_FIELD,
    SEP_AC_BASICA_FIELD,
    SEP_AC_MEDIA_FIELD,
}

# Fields that get conditional "hrs." suffixes
CONDITIONAL_HRS_FIELDS = {
    "general_ac_basica": "hrs. Básica",
    "general_ac_media": "hrs. Media",
    PIE_AC_BASICA_FIELD: "hrs. Básica",
    PIE_AC_MEDIA_FIELD: "hrs. Media",
    SEP_AC_BASICA_FIELD: "hrs. Básica",
    SEP_AC_MEDIA_FIELD: "hrs. Media",
}

PROJECT_ROOT = Path(__file__).resolve().parent.parent


@dataclass(frozen=True)
class Job:
    id: str
    excel_path: Path
    sheet_name: str
    template_path: Path
    filename_fields: List[str]
    min_required_fields: List[str]


def _now_stamp() -> str:
    t = dt.datetime.now()
    return t.strftime("%Y%m%d_%H%M%S") + f"_{int(t.microsecond/1000):03d}_p{os.getpid()}"


def _ascii_slug(s: str, max_len: int = 120) -> str:
    s = s.strip()
    if not s:
        return ""
    s = unicodedata.normalize("NFKD", s)
    s = s.encode("ascii", "ignore").decode("ascii")
    s = s.lower()
    s = re.sub(r"\s+", "_", s)
    s = re.sub(r"[^a-z0-9._-]+", "", s)
    s = re.sub(r"_+", "_", s).strip("_")
    return s[:max_len]


def _format_cell(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "SI" if v else "NO"
    if isinstance(v, (dt.datetime, dt.date)):
        if isinstance(v, dt.datetime):
            v = v.date()
        return v.isoformat()
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return str(v)
    return str(v).strip()


def _parse_numeric(v: Any) -> Optional[float]:
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)

    s = str(v).strip()
    if not s:
        return None
    s = s.replace(" ", "")

    try:
        return float(s)
    except ValueError:
        pass

    normalized = s
    if "," in normalized and "." in normalized:
        if normalized.rfind(",") > normalized.rfind("."):
            normalized = normalized.replace(".", "").replace(",", ".")
        else:
            normalized = normalized.replace(",", "")
    elif "," in normalized:
        normalized = normalized.replace(".", "").replace(",", ".")
    else:
        parts = normalized.split(".")
        if len(parts) > 2 and all(p.isdigit() for p in parts):
            normalized = "".join(parts)

    try:
        return float(normalized)
    except ValueError:
        return None


def _load_config(config_path: Path) -> Tuple[Path, Path, List[Job]]:
    """Load config from project config.json, reading the 'resoluciones' section."""
    cfg = json.loads(config_path.read_text(encoding="utf-8"))
    base = config_path.parent

    rutas = cfg.get("rutas", {})
    resoluciones_dir = base / rutas.get("resoluciones", "output/resoluciones")
    logs_dir = base / rutas.get("logs", "logs")
    contracts_dir = resoluciones_dir / "contratos"

    res_cfg = cfg.get("resoluciones", {})
    jobs: List[Job] = []
    for j in res_cfg.get("jobs", []):
        jobs.append(
            Job(
                id=j["id"],
                excel_path=base / j["excel_path"],
                sheet_name=j["sheet_name"],
                template_path=base / j["template_path"],
                filename_fields=list(j.get("filename_fields", ["rut", "nombre"])),
                min_required_fields=list(j.get("min_required_fields", ["rut", "nombre"])),
            )
        )

    return contracts_dir, logs_dir, jobs


def _resolve_config_path(config_arg: Optional[str]) -> Path:
    """Resolve config.json location.

    Defaults to project root config.json (auto-detected from script location).
    """
    if config_arg:
        raw = Path(config_arg)
        candidates = [raw]
        if not raw.is_absolute():
            candidates.append(Path.cwd() / raw)
        for c in candidates:
            if c.exists():
                return c
        raise FileNotFoundError(f"Config no encontrado: {config_arg}")

    candidates = [
        PROJECT_ROOT / "config.json",
        Path.cwd() / "config.json",
    ]

    for c in candidates:
        if c.exists():
            return c

    expected = ", ".join(str(p) for p in candidates)
    raise FileNotFoundError(f"No se encontro config.json. Rutas probadas: {expected}")


def _safe_is_relative_to(p: Path, base: Path) -> bool:
    try:
        p.resolve().relative_to(base.resolve())
        return True
    except Exception:
        return False


def _safe_rmtree(p: Path, base: Path) -> None:
    if not p.exists():
        return
    if not _safe_is_relative_to(p, base):
        raise ValueError(f"Ruta fuera de base segura, no se borra: {p}")
    shutil.rmtree(p)


def _safe_unlink(p: Path, base: Path) -> None:
    if not p.exists():
        return
    if not _safe_is_relative_to(p, base):
        raise ValueError(f"Ruta fuera de base segura, no se borra: {p}")
    p.unlink()


def _normalize_fragmented_placeholders(xml: str) -> str:
    """Collapse placeholders that Word split across multiple <w:r>/<w:t> elements.

    Word often fragments text like {{placeholder}} into separate runs:
      <w:t>{{</w:t> ... <w:t>placeholder</w:t> ... <w:t>}}</w:t>
    or even more fragments. This function finds such patterns and collapses
    them into a single <w:t>{{placeholder}}</w:t>, preserving the formatting
    of the first run and removing the intermediate runs.
    """
    # Pattern: find <w:t...>{{ followed by any text across runs until }}
    # We look for sequences where {{ and }} are in different <w:t> elements
    # with run markup in between.
    #
    # Strategy: find all <w:t> content, detect partial placeholder patterns,
    # and merge them.

    # Match a run: <w:r ...>...<w:t ...>TEXT</w:t>...</w:r>
    run_re = re.compile(
        r"(<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:t[^>]*>)(.*?)(</w:t>(?:(?!</w:r>).)*?</w:r>)",
        re.DOTALL,
    )

    runs = list(run_re.finditer(xml))
    if not runs:
        return xml

    # Find sequences of runs that together form a placeholder
    i = 0
    replacements = []  # (start_pos, end_pos, replacement_text)
    while i < len(runs):
        # Check if this run's text starts a fragmented placeholder
        text_i = runs[i].group(2)
        if "{{" not in text_i or "}}" in text_i:
            # Either no placeholder start, or complete placeholder — skip
            i += 1
            continue

        # Accumulate text from consecutive runs until we find }}
        accumulated = text_i
        j = i + 1
        found_end = False
        while j < len(runs) and j - i < 20:  # safety limit
            accumulated += runs[j].group(2)
            if "}}" in accumulated:
                found_end = True
                break
            j += 1

        if not found_end:
            i += 1
            continue

        # Verify we have a valid placeholder pattern
        match = re.search(r"\{\{([^{}<>]+)\}\}", accumulated)
        if not match:
            i += 1
            continue

        # Build replacement: keep first run's formatting, put full placeholder text,
        # remove intermediate runs
        full_placeholder = "{{" + match.group(1) + "}}"
        # Text before {{ in first run
        pre = text_i[: text_i.index("{{")]
        # Text after }} in last run
        last_text = runs[j].group(2)
        post_in_accumulated = accumulated[accumulated.index("}}") + 2 :]
        # post_in_accumulated is the text after }} in the last run's contribution
        post = last_text[len(last_text) - len(post_in_accumulated) :] if post_in_accumulated else ""

        # Rebuild: first run with full text, remove runs i+1..j
        new_first_run = runs[i].group(1) + pre + full_placeholder + post + runs[i].group(3)
        start_pos = runs[i].start()
        end_pos = runs[j].end()
        replacements.append((start_pos, end_pos, new_first_run))
        i = j + 1

    # Apply replacements in reverse order to preserve positions
    for start_pos, end_pos, replacement in reversed(replacements):
        xml = xml[:start_pos] + replacement + xml[end_pos:]

    return xml


def _extract_placeholders(docx_path: Path) -> List[str]:
    keys: set[str] = set()
    with zipfile.ZipFile(docx_path) as z:
        for name in z.namelist():
            if not (name.startswith("word/") and name.endswith(".xml")):
                continue
            xml = z.read(name).decode("utf-8", errors="ignore")
            xml = _normalize_fragmented_placeholders(xml)
            for k in PLACEHOLDER_RE.findall(xml):
                keys.add(k)
    return sorted(keys)


def _open_sheet(excel_path: Path, sheet_name: str):
    wb = openpyxl.load_workbook(excel_path, read_only=False, data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Hoja no existe: {sheet_name}. Disponibles: {wb.sheetnames}")
    return wb, wb[sheet_name]


def _find_header_row(ws, scan_rows: int = 30, scan_cols: int = 80) -> int:
    for r in range(1, scan_rows + 1):
        vals = [ws.cell(r, c).value for c in range(1, scan_cols + 1)]
        if any(v not in (None, "") for v in vals):
            return r
    return 1


def _read_headers(ws, header_row: int, max_cols: int = 200) -> Dict[str, int]:
    headers: Dict[str, int] = {}
    for c in range(1, max_cols + 1):
        v = ws.cell(header_row, c).value
        if v is None or str(v).strip() == "":
            continue
        name = str(v).strip()
        headers.setdefault(name, c)
    return headers


def _row_values(ws, row: int, headers: Dict[str, int]) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    for h, c in headers.items():
        out[h] = ws.cell(row, c).value
    return out


def _build_replacements(placeholders: Iterable[str], row_map: Dict[str, Any]) -> Dict[str, str]:
    rep: Dict[str, str] = {}
    for k in placeholders:
        val = row_map.get(k)
        formatted = _format_cell(val)
        # Hour fields: show empty instead of "0"
        if k in ZERO_AS_EMPTY_FIELDS:
            n = _parse_numeric(val)
            if n is None or n <= 0:
                formatted = ""
        rep[k] = formatted
    return rep


def _is_field_positive(replacements: Dict[str, str], field: str) -> bool:
    v = _parse_numeric(replacements.get(field))
    return v is not None and v > 0


# Columns used to compute tipo_subvencion for job anexos_asistentes
_PIE_COLS = [
    "pie_ind_basica", "pie_pf_basica", "pie_ind_media", "pie_pf_media",
]
_SEP_COLS = [
    "sep_ind_basica", "sep_pf_basica", "sep_ind_media", "sep_pf_media",
]
_GENERAL_COLS = [
    "general_ind_basica", "general_pf_basica", "general_ind_media", "general_pf_media",
]


def _compute_tipo_subvencion(row_map: Dict[str, Any]) -> str:
    """Determina el tipo de subvención dominante para el job anexos_asistentes.

    Suma las horas por fuente (PIE / SEP / General) y retorna el nombre de la
    fuente con mayor total.  Empates: PIE > SEP > General.
    """
    def _sum(cols: List[str]) -> float:
        return sum((_parse_numeric(row_map.get(c)) or 0.0) for c in cols)

    pie = _sum(_PIE_COLS)
    sep = _sum(_SEP_COLS)
    general = _sum(_GENERAL_COLS)

    if pie >= sep and pie >= general and pie > 0:
        return "Subvención PIE"
    if sep >= general and sep > 0:
        return "Subvención SEP"
    if general > 0:
        return "Subvención Normal"
    return ""


# Jobs that require computed fields injected into row_map before replacement.
# These fields are not columns in the Excel; they are derived at generation time.
_COMPUTED_FIELDS_JOBS = {"anexos_asistentes"}
_COMPUTED_FIELDS_BY_JOB: Dict[str, set] = {
    "anexos_asistentes": {"tipo_subvencion"},
}


# Pairs of fields that share a table cell (basica on top, media on bottom)
HOUR_FIELD_PAIRS = [
    ("general_ac_basica", "general_ac_media"),
    (PIE_AC_BASICA_FIELD, PIE_AC_MEDIA_FIELD),
    (SEP_AC_BASICA_FIELD, SEP_AC_MEDIA_FIELD),
]


def _remove_zero_hour_paragraphs(xml: str, replacements: Dict[str, str]) -> str:
    """Remove <w:p> paragraphs for zero-value hour fields to eliminate line breaks.

    Each hour pair (basica/media) shares a table cell with two paragraphs.
    - If one is zero and the other has value: remove the zero paragraph.
    - If both are zero: keep one empty paragraph (strip its runs) so the
      cell stays valid, and remove the other.
    """
    for basica, media in HOUR_FIELD_PAIRS:
        has_basica = _is_field_positive(replacements, basica)
        has_media = _is_field_positive(replacements, media)

        if has_basica and has_media:
            # Both have values, keep both paragraphs
            continue

        placeholder_basica = "{{" + basica + "}}"
        placeholder_media = "{{" + media + "}}"
        p_pattern_basica = re.compile(
            r"<w:p\b(?:(?!</w:p>).)*?" + re.escape(placeholder_basica) + r"(?:(?!</w:p>).)*?</w:p>",
            re.DOTALL,
        )
        p_pattern_media = re.compile(
            r"<w:p\b(?:(?!</w:p>).)*?" + re.escape(placeholder_media) + r"(?:(?!</w:p>).)*?</w:p>",
            re.DOTALL,
        )

        if has_basica and not has_media:
            # Remove media paragraph, keep basica
            xml = p_pattern_media.sub("", xml)
        elif has_media and not has_basica:
            # Remove basica paragraph, keep media
            xml = p_pattern_basica.sub("", xml)
        else:
            # Both zero: remove one paragraph, strip runs from the other
            # Remove media paragraph entirely
            xml = p_pattern_media.sub("", xml)
            # Strip <w:r>...</w:r> runs from basica paragraph (keep <w:p> with <w:pPr>)
            def _strip_runs(m: re.Match) -> str:
                p = m.group(0)
                p = re.sub(r"<w:r\b.*?</w:r>", "", p, flags=re.DOTALL)
                return p
            xml = p_pattern_basica.sub(_strip_runs, xml)

    return xml


# Map: if both hour fields in a pair are zero, hide tipo_funcion/funcion_pie in that row
HIDE_FUNCION_WHEN_ZERO = [
    (("general_ac_basica", "general_ac_media"), "tipo_funcion"),
    ((SEP_AC_BASICA_FIELD, SEP_AC_MEDIA_FIELD), "tipo_funcion"),
    ((PIE_AC_BASICA_FIELD, PIE_AC_MEDIA_FIELD), "funcion_pie"),
]


def _hide_funcion_in_zero_rows(xml: str, replacements: Dict[str, str]) -> str:
    """Clear {{tipo_funcion}} or {{funcion_pie}} in rows where both hour fields are zero."""
    for (field_a, field_b), funcion_field in HIDE_FUNCION_WHEN_ZERO:
        if _is_field_positive(replacements, field_a) or _is_field_positive(replacements, field_b):
            continue
        placeholder = "{{" + funcion_field + "}}"
        # Find <w:tr> rows containing both a hour field placeholder and the funcion placeholder
        # Since hour placeholders may already be removed/emptied, match by the funcion placeholder
        # in rows that also contain the hour field name or the row label
        # Strategy: find each <w:tr> containing this funcion placeholder AND one of the hour fields
        hour_marker = "{{" + field_a + "}}"
        for tr_match in re.finditer(r"<w:tr\b.*?</w:tr>", xml, re.DOTALL):
            tr = tr_match.group(0)
            if placeholder not in tr:
                continue
            if hour_marker not in tr and "{{" + field_b + "}}" not in tr:
                continue
            # This is the right row — empty the funcion placeholder in this row only
            new_tr = tr.replace(placeholder, "")
            xml = xml[:tr_match.start()] + new_tr + xml[tr_match.end():]
            break  # only one row per pair
    return xml


def _apply_conditional_hrs_suffixes(xml: str, replacements: Dict[str, str]) -> str:
    """Add 'hrs. Básica' or 'hrs. Media' suffixes after PIE/SEP fields when value > 0."""
    for field, suffix in CONDITIONAL_HRS_FIELDS.items():
        placeholder = "{{" + field + "}}"
        if placeholder not in xml:
            continue
        value = _parse_numeric(replacements.get(field))
        has_value = value is not None and value > 0
        if has_value:
            xml = xml.replace(placeholder, placeholder + " " + suffix)
    return xml


def _docx_replace_to_file(template_path: Path, out_docx_path: Path, replacements: Dict[str, str]) -> None:
    out_docx_path.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(template_path, "r") as zin:
        with zipfile.ZipFile(out_docx_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                    xml = data.decode("utf-8", errors="ignore")
                    xml = _normalize_fragmented_placeholders(xml)
                    xml = _hide_funcion_in_zero_rows(xml, replacements)
                    xml = _remove_zero_hour_paragraphs(xml, replacements)
                    xml = _apply_conditional_hrs_suffixes(xml, replacements)
                    for k, v in replacements.items():
                        xml = xml.replace("{{" + k + "}}", v)
                    data = xml.encode("utf-8")
                zout.writestr(item, data)


def _unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    parent = path.parent
    for i in range(2, 10_000):
        p = parent / f"{stem}_{i}{suffix}"
        if not p.exists():
            return p
    raise RuntimeError(f"No se pudo encontrar nombre unico para: {path}")


def _build_output_basename(row_map: Dict[str, Any], fields: List[str], fallback: str) -> str:
    parts: List[str] = []
    for f in fields:
        val = _format_cell(row_map.get(f))
        slug = _ascii_slug(val, max_len=60)
        if slug:
            parts.append(slug)
    if not parts:
        return fallback
    name = "_".join(parts)
    return name[:180]


def _build_establecimiento_dirname(row_map: Dict[str, Any]) -> str:
    raw = _format_cell(row_map.get(ESTABLECIMIENTO_FIELD))
    slug = _ascii_slug(raw, max_len=80)
    return slug or "sin_establecimiento"


def _soffice_convert_to_pdf(docx_path: Path, pdf_dir: Path, timeout_s: int = 120) -> Tuple[int, str]:
    pdf_dir.mkdir(parents=True, exist_ok=True)

    tmp_parent = Path(os.environ.get("TMPDIR", "/tmp"))
    tmp_base = Path(tempfile.mkdtemp(prefix="lo_headless_", dir=str(tmp_parent)))
    user_install = tmp_base / "user"
    xdg_runtime = tmp_base / "run"
    xdg_config = tmp_base / "config"
    xdg_cache = tmp_base / "cache"
    for d in (user_install, xdg_runtime, xdg_config, xdg_cache):
        d.mkdir(parents=True, exist_ok=True)
    try:
        os.chmod(xdg_runtime, 0o700)
    except PermissionError:
        pass

    cmd = [
        "soffice",
        f"-env:UserInstallation={user_install.resolve().as_uri()}",
        "--headless",
        "--nologo",
        "--nolockcheck",
        "--nodefault",
        "--nofirststartwizard",
        "--convert-to",
        "pdf",
        "--outdir",
        str(pdf_dir),
        str(docx_path),
    ]

    env = dict(os.environ)
    env.update(
        {
            "HOME": str(tmp_base),
            "XDG_RUNTIME_DIR": str(xdg_runtime),
            "XDG_CONFIG_HOME": str(xdg_config),
            "XDG_CACHE_HOME": str(xdg_cache),
        }
    )

    try:
        proc = subprocess.run(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            env=env,
            timeout=timeout_s,
        )
        return proc.returncode, proc.stdout
    finally:
        shutil.rmtree(tmp_base, ignore_errors=True)


def _pandoc_convert_to_pdf(docx_path: Path, out_pdf_path: Path, timeout_s: int = 300) -> Tuple[int, str]:
    out_pdf_path.parent.mkdir(parents=True, exist_ok=True)
    cmd = [
        "pandoc",
        str(docx_path),
        "-o",
        str(out_pdf_path),
        "--pdf-engine=xelatex",
    ]
    proc = subprocess.run(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        timeout=timeout_s,
    )
    return proc.returncode, proc.stdout


def _print_progress(job_id: str, current: int, total: int, name: str, status: str = "") -> None:
    """Print a progress bar on the current line (overwrites with \\r)."""
    if total <= 0:
        return
    pct = current * 100 // total
    bar_width = 20
    filled = bar_width * current // total
    bar = "\u2588" * filled + "\u2591" * (bar_width - filled)
    # Truncate name to fit
    name_trunc = name[:28] + "..." if len(name) > 31 else name
    suffix = f" {status}" if status else ""
    line = f"\r  [{job_id}] {current}/{total} ({pct:>3}%) {bar} {name_trunc}{suffix}"
    # Pad to clear previous longer lines
    print(f"{line:<100}", end="", flush=True)


def _finish_progress() -> None:
    """Move to next line after progress bar is done."""
    print()


def _is_row_effectively_empty(row_map: Dict[str, Any], placeholders: List[str], min_required: List[str]) -> bool:
    for f in min_required:
        if _format_cell(row_map.get(f)):
            return False
    for k in placeholders:
        if _format_cell(row_map.get(k)):
            return False
    return True


def clean_outputs(
    *,
    base_dir: Path,
    contracts_dir: Path,
    logs_dir: Path,
    jobs: List[Job],
    selected_job_ids: Optional[set[str]],
    what: str,
    yes: bool,
) -> int:
    base_dir = base_dir.resolve()
    contracts_dir = contracts_dir.resolve()
    logs_dir = logs_dir.resolve()

    job_ids = [j.id for j in jobs]
    if selected_job_ids:
        job_ids = [jid for jid in job_ids if jid in selected_job_ids]

    targets: List[Path] = []

    if what == "all":
        if selected_job_ids:
            # Con --job: borrar solo los directorios de los jobs seleccionados
            for jid in job_ids:
                targets.append(contracts_dir / jid)
        else:
            # Sin --job: borrar el directorio completo de contratos
            targets.append(contracts_dir)
    elif what == "logs":
        targets.append(logs_dir)
    else:
        for jid in job_ids:
            job_root = contracts_dir / jid
            if what == "docx":
                # Nuevo layout: contratos/<job>/<establecimiento>/docx
                targets.extend(job_root.glob("*/docx"))
                # Compatibilidad con layout antiguo: contratos/<job>/docx/<establecimiento>
                targets.append(job_root / "docx")
            if what == "pdf":
                # Nuevo layout: contratos/<job>/<establecimiento>/pdf
                targets.extend(job_root.glob("*/pdf"))
                # Compatibilidad con layout antiguo: contratos/<job>/pdf/<establecimiento>
                targets.append(job_root / "pdf")

    existing: List[Path] = []
    seen: set[Path] = set()
    for t in targets:
        if not t.exists():
            continue
        resolved = t.resolve()
        if resolved in seen:
            continue
        seen.add(resolved)
        existing.append(t)

    if not existing:
        print("Nada que limpiar (no existen rutas objetivo).")
        return 0

    print("Limpieza solicitada:")
    for t in existing:
        rel = t.relative_to(base_dir) if _safe_is_relative_to(t, base_dir) else t
        print(f"- {rel}")

    if not yes:
        print("No se borro nada. Re-ejecuta con --yes para confirmar.")
        return 0

    # La safety guard usa contracts_dir o logs_dir como base mínima segura,
    # nunca el project root, para evitar borrar archivos fuera de output/.
    safe_bases = [contracts_dir, logs_dir]
    for t in existing:
        safe_base = next((b for b in safe_bases if _safe_is_relative_to(t, b)), None)
        if safe_base is None:
            print(f"WARN: {t} fuera de directorios seguros, omitido.", file=sys.stderr)
            continue
        if t.is_dir():
            _safe_rmtree(t, safe_base)
        else:
            _safe_unlink(t, safe_base)

    print("Limpieza completada.")
    return 0


def run_job(
    job: Job,
    contracts_dir: Path,
    logs_dir: Path,
    dry_run: bool,
    limit: Optional[int],
    start_row: Optional[int],
    end_row: Optional[int],
    skip_existing: bool,
    keep_docx: bool,
    pdf_only: bool,
    pdf_backend: str,
    report_rows: List[Dict[str, str]],
) -> None:
    placeholders = _extract_placeholders(job.template_path)

    wb, ws = _open_sheet(job.excel_path, job.sheet_name)
    try:
        header_row = _find_header_row(ws)
        headers = _read_headers(ws, header_row)

        computed_fields = _COMPUTED_FIELDS_BY_JOB.get(job.id, set())
        missing_cols = [k for k in placeholders if k not in headers and k not in computed_fields]
        if missing_cols:
            raise ValueError(
                f"Faltan columnas en {job.excel_path.name} hoja {job.sheet_name}: {missing_cols}"
            )

        first_data_row = header_row + 1
        max_row = ws.max_row
        if max_row is None:
            max_row = first_data_row
            scan_cols = [headers[k] for k in set(job.min_required_fields + placeholders) if k in headers]
            if not scan_cols:
                scan_cols = list(headers.values())
            for r in range(first_data_row, first_data_row + 20000):
                if all(ws.cell(r, c).value in (None, "") for c in scan_cols):
                    max_row = r - 1
                    break
                max_row = r
            if max_row < first_data_row:
                max_row = first_data_row

        r0 = start_row if start_row is not None else first_data_row
        r1 = end_row if end_row is not None else max_row
        if r0 < first_data_row:
            r0 = first_data_row
        if r1 > max_row:
            r1 = max_row

        job_root = contracts_dir / job.id

        # Pre-scan: count eligible rows for progress reporting
        eligible_rows: List[int] = []
        for r in range(r0, r1 + 1):
            row_map = _row_values(ws, r, headers)
            if _is_row_effectively_empty(row_map, placeholders, job.min_required_fields):
                continue
            verificacion = _format_cell(row_map.get("verificacion")).strip()
            if verificacion.lower() == "termino de contrata":
                continue
            if TOTAL_HORAS_CONTRATA_FIELD in headers:
                total_horas = _parse_numeric(row_map.get(TOTAL_HORAS_CONTRATA_FIELD))
                if total_horas is None or total_horas <= 0:
                    continue
            eligible_rows.append(r)

        if limit is not None:
            eligible_rows = eligible_rows[:limit]

        total_eligible = len(eligible_rows)
        print(f"  [{job.id}] {total_eligible} filas elegibles")

        produced = 0
        for r in eligible_rows:
            row_map = _row_values(ws, r, headers)
            produced += 1
            nombre_display = _format_cell(row_map.get("nombre"))
            _print_progress(job.id, produced, total_eligible, nombre_display)

            base = _build_output_basename(row_map, job.filename_fields, fallback=f"{job.id}_fila_{r}")
            establecimiento_dir = _build_establecimiento_dirname(row_map)
            out_docx = job_root / establecimiento_dir / "docx" / f"{base}.docx"
            out_pdf = job_root / establecimiento_dir / "pdf" / f"{base}.pdf"

            if skip_existing and pdf_backend != "none" and out_pdf.exists():
                report_rows.append(
                    {
                        "job": job.id,
                        "excel": job.excel_path.name,
                        "sheet": job.sheet_name,
                        "row": str(r),
                        "rut": _format_cell(row_map.get("rut")),
                        "nombre": _format_cell(row_map.get("nombre")),
                        "docx": str(out_docx),
                        "pdf": str(out_pdf),
                        "status": "SKIP_EXISTING",
                        "error": "",
                    }
                )
                continue

            if dry_run:
                dry_pdf_path = "" if pdf_backend == "none" else str(out_pdf)
                report_rows.append(
                    {
                        "job": job.id,
                        "excel": job.excel_path.name,
                        "sheet": job.sheet_name,
                        "row": str(r),
                        "rut": _format_cell(row_map.get("rut")),
                        "nombre": _format_cell(row_map.get("nombre")),
                        "docx": str(out_docx),
                        "pdf": dry_pdf_path,
                        "status": "DRY_RUN",
                        "error": "",
                    }
                )
            else:
                out_docx.parent.mkdir(parents=True, exist_ok=True)
                out_pdf.parent.mkdir(parents=True, exist_ok=True)

                out_docx_u = _unique_path(out_docx)
                out_pdf_u = out_pdf
                if out_docx_u != out_docx:
                    out_pdf_u = out_pdf.with_name(out_docx_u.stem + ".pdf")

                try:
                    if job.id in _COMPUTED_FIELDS_JOBS:
                        row_map = dict(row_map)
                        row_map["tipo_subvencion"] = _compute_tipo_subvencion(row_map)
                    rep = _build_replacements(placeholders, row_map)
                    _docx_replace_to_file(job.template_path, out_docx_u, rep)

                    if pdf_backend == "libreoffice":
                        code, out = _soffice_convert_to_pdf(out_docx_u, out_pdf_u.parent)
                        if code != 0:
                            raise RuntimeError(f"LibreOffice fallo (code={code}): {out.strip()[:800]}")
                        produced_pdf = out_pdf_u.parent / (out_docx_u.stem + ".pdf")
                        if produced_pdf != out_pdf_u:
                            if produced_pdf.exists():
                                produced_pdf.replace(out_pdf_u)
                        if not out_pdf_u.exists():
                            raise RuntimeError("LibreOffice no genero PDF (archivo no existe).")
                    elif pdf_backend == "pandoc":
                        code, out = _pandoc_convert_to_pdf(out_docx_u, out_pdf_u)
                        if code != 0:
                            raise RuntimeError(f"Pandoc fallo (code={code}): {out.strip()[:800]}")
                        if not out_pdf_u.exists():
                            raise RuntimeError("Pandoc no genero PDF (archivo no existe).")
                    elif pdf_backend == "none":
                        pass
                    else:
                        raise ValueError(f"pdf_backend invalido: {pdf_backend}")

                    if not keep_docx:
                        try:
                            out_docx_u.unlink(missing_ok=True)
                        except TypeError:
                            if out_docx_u.exists():
                                out_docx_u.unlink()

                    report_rows.append(
                        {
                            "job": job.id,
                            "excel": job.excel_path.name,
                            "sheet": job.sheet_name,
                            "row": str(r),
                            "rut": _format_cell(row_map.get("rut")),
                            "nombre": _format_cell(row_map.get("nombre")),
                            "docx": str(out_docx_u),
                            "pdf": "" if pdf_backend == "none" else str(out_pdf_u),
                            "status": "OK",
                            "error": "",
                        }
                    )
                except Exception as e:
                    report_rows.append(
                        {
                            "job": job.id,
                            "excel": job.excel_path.name,
                            "sheet": job.sheet_name,
                            "row": str(r),
                            "rut": _format_cell(row_map.get("rut")),
                            "nombre": _format_cell(row_map.get("nombre")),
                            "docx": str(out_docx),
                            "pdf": "" if pdf_backend == "none" else str(out_pdf),
                            "status": "ERROR",
                            "error": str(e),
                        }
                    )

        if total_eligible > 0:
            _finish_progress()

    finally:
        wb.close()


def main(argv: List[str]) -> int:
    ap = argparse.ArgumentParser(description="Genera resoluciones PDF desde consolidados Excel.")
    ap.add_argument("--config", default=None, help="Ruta a config JSON. Si se omite, auto-detecta.")
    ap.add_argument("--job", action="append", help="ID de job a ejecutar (puede repetirse). Si se omite, ejecuta todos")
    ap.add_argument("--dry-run", action="store_true", help="Valida y lista salidas, sin escribir archivos")
    ap.add_argument("--limit", type=int, default=None, help="Procesa max N filas por job")
    ap.add_argument("--start-row", type=int, default=None, help="Fila inicial (1-based, en el Excel)")
    ap.add_argument("--end-row", type=int, default=None, help="Fila final (1-based, en el Excel)")
    ap.add_argument("--skip-existing", action="store_true", help="Si existe el PDF destino, omite")
    ap.add_argument("--keep-docx", action="store_true", help="Mantiene DOCX generado (por defecto se borra tras PDF)")
    ap.add_argument("--pdf-only", action="store_true", help="No deja DOCX final (igual genera un DOCX temporal para convertir)")
    ap.add_argument(
        "--pdf-backend",
        choices=["libreoffice", "pandoc", "none"],
        default="libreoffice",
        help="Motor de conversion a PDF. 'none' genera solo DOCX.",
    )
    ap.add_argument(
        "--clean",
        choices=["pdf", "docx", "all", "logs"],
        default=None,
        help="Limpia salidas generadas. Usa --job para limitar a un job. Requiere --yes para borrar.",
    )
    ap.add_argument("--yes", action="store_true", help="Confirmacion para operaciones destructivas (ej: --clean)")

    args = ap.parse_args(argv)

    config_path = _resolve_config_path(args.config)
    contracts_dir, logs_dir, jobs = _load_config(config_path)
    base_dir = config_path.parent

    contracts_dir.mkdir(parents=True, exist_ok=True)
    logs_dir.mkdir(parents=True, exist_ok=True)

    selected = {j for j in (args.job or [])}
    if selected:
        missing = selected - {j.id for j in jobs}
        if missing:
            print(f"Jobs no encontrados en config: {sorted(missing)}", file=sys.stderr)
            return 2

    if args.clean:
        return clean_outputs(
            base_dir=base_dir,
            contracts_dir=contracts_dir,
            logs_dir=logs_dir,
            jobs=jobs,
            selected_job_ids=selected or None,
            what=str(args.clean),
            yes=bool(args.yes),
        )

    keep_docx = bool(args.keep_docx)
    if str(args.pdf_backend) == "none":
        keep_docx = True

    run_id = _now_stamp()
    report_path = logs_dir / f"resumen_{run_id}.csv"

    if selected:
        jobs = [j for j in jobs if j.id in selected]

    if not jobs:
        print("No hay jobs configurados en resoluciones.jobs de config.json", file=sys.stderr)
        return 2

    report_rows: List[Dict[str, str]] = []

    for job in jobs:
        if not job.excel_path.exists():
            print(f"Excel no existe: {job.excel_path}", file=sys.stderr)
            return 2
        if not job.template_path.exists():
            print(f"Plantilla no existe: {job.template_path}", file=sys.stderr)
            return 2

        run_job(
            job=job,
            contracts_dir=contracts_dir,
            logs_dir=logs_dir,
            dry_run=bool(args.dry_run),
            limit=args.limit,
            start_row=args.start_row,
            end_row=args.end_row,
            skip_existing=bool(args.skip_existing),
            keep_docx=keep_docx,
            pdf_only=bool(args.pdf_only),
            pdf_backend=str(args.pdf_backend),
            report_rows=report_rows,
        )

    # Write report
    fieldnames = ["job", "excel", "sheet", "row", "rut", "nombre", "docx", "pdf", "status", "error"]
    with report_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        for row in report_rows:
            w.writerow({k: row.get(k, "") for k in fieldnames})

    # Console summary
    counts: Dict[str, int] = {}
    for r in report_rows:
        counts[r["status"]] = counts.get(r["status"], 0) + 1

    summary = " ".join(f"{k}={v}" for k, v in sorted(counts.items()))
    print(f"Reporte: {report_path}")
    print(f"Resumen: {summary}")

    if counts.get("ERROR"):
        return 1
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main(sys.argv[1:]))
    except KeyboardInterrupt:
        print("\n\nInterrumpido por el usuario.")
        raise SystemExit(130)

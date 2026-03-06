"""Utilidades compartidas para los generadores de consolidados.

Funciones puras y constantes reutilizadas por:
  - generador_consolidado_docentes.py
  - generador_consolidado_asistentes.py
"""

from __future__ import annotations

import unicodedata
from pathlib import Path
from typing import Optional

# ---------------------------------------------------------------------------
# Constantes de columnas (1-indexed, comunes a todas las hojas)
# ---------------------------------------------------------------------------

COL_RUT = 2       # B: RUT
COL_NAME = 3      # C: nombre completo
COL_TIPO_FN = 5   # E: tipo función / función

SHEET_RESUMEN = "1.Resumen 2025"


# ---------------------------------------------------------------------------
# Funciones de limpieza y parseo
# ---------------------------------------------------------------------------


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip().lower()
    return "".join(
        ch for ch in unicodedata.normalize("NFD", text) if unicodedata.category(ch) != "Mn"
    )


def clean_rut(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip().replace(".", "").replace(" ", "")


def parse_number(value: object) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "")
    if not text:
        return None
    try:
        return float(text.replace(",", "."))
    except ValueError:
        return None


def safe_int(value: Optional[float]) -> int:
    """Convierte a int si es entero, 0 si es None."""
    if value is None:
        return 0
    return int(value) if value == int(value) else value


def is_vacancy(rut: str) -> bool:
    """Detecta si el RUT corresponde a una vacante (NN, sin asignar, etc.)."""
    upper = rut.upper()
    return upper.startswith("NN") or upper.startswith("S/") or not any(c.isdigit() for c in upper)


# ---------------------------------------------------------------------------
# Funciones de establecimiento
# ---------------------------------------------------------------------------


def get_establecimiento(wb) -> str:
    """Lee el nombre del establecimiento desde la hoja '1.Resumen 2025', celda C5."""
    if SHEET_RESUMEN not in wb.sheetnames:
        return ""
    ws = wb[SHEET_RESUMEN]
    value = ws.cell(row=5, column=3).value
    text = str(value).strip() if value else ""
    # Eliminar prefijo numérico: "29-Escuela América" → "Escuela América"
    if "-" in text:
        text = text.split("-", 1)[1].strip()
    return text


def establecimiento_from_path(file_path: Path) -> str:
    """Deriva el nombre del establecimiento desde el nombre de la carpeta contenedora.

    Ejemplo: 'OCTAVIO_PALMA_DOTACIÓN' → 'Octavio Palma'
    """
    folder = file_path.parent.name
    for suffix in ("_DOTACIÓN", "_DOTACION", "_DOT"):
        if folder.upper().endswith(suffix.upper()):
            folder = folder[: len(folder) - len(suffix)]
            break
    return folder.replace("_", " ").strip().title()


# ---------------------------------------------------------------------------
# Cálculos de negocio
# ---------------------------------------------------------------------------


def calcular_modalidad(hours: dict) -> str:
    """Determina la modalidad de enseñanza según las horas asignadas."""
    basica = sum(
        hours.get(k, 0) or 0
        for k in (
            "pie_tit_basica", "pie_ac_basica", "sep_tit_basica",
            "sep_ac_basica", "general_tit_basica", "general_ac_basica",
            # nombres alternativos (asistentes usa ind/pf)
            "pie_ind_basica", "pie_pf_basica", "sep_ind_basica",
            "sep_pf_basica", "general_ind_basica", "general_pf_basica",
        )
    )
    media = sum(
        hours.get(k, 0) or 0
        for k in (
            "pie_tit_media", "pie_ac_media", "sep_tit_media",
            "sep_ac_media", "general_tit_media", "general_ac_media",
            "pie_ind_media", "pie_pf_media", "sep_ind_media",
            "sep_pf_media", "general_ind_media", "general_pf_media",
        )
    )
    pie_total = sum(
        hours.get(k, 0) or 0
        for k in (
            "pie_tit_basica", "pie_ac_basica", "pie_tit_media", "pie_ac_media",
            "pie_ind_basica", "pie_pf_basica", "pie_ind_media", "pie_pf_media",
        )
    )

    if pie_total > 9:
        return "Educación Especial"
    if basica > 0 and media > 0:
        return "Enseñanza Básica y Media"
    if basica > 0:
        return "Enseñanza Básica"
    if media > 0:
        return "Enseñanza Media"
    return ""


def calcular_funcion_pie(hours: dict) -> str:
    """Determina la función PIE según las horas PIE asignadas (docentes)."""
    pie_total = sum(
        hours.get(k, 0) or 0
        for k in (
            "pie_tit_basica", "pie_ac_basica", "pie_tit_media", "pie_ac_media",
        )
    )
    if pie_total <= 0:
        return ""
    if pie_total <= 3:
        return "Horas Colaborativas"
    return "Profesor Especialista"

#!/usr/bin/env python3
"""Genera un consolidado de docentes desde las planillas de establecimientos.

Lee la hoja de docentes ("4.Docentes" o "3.Docentes") de cada archivo Excel
en data/establecimientos/ y data/rurales_unidocente/, extrae horas por fuente
de financiamiento (PIE, SEP, General) y tipo (titular / a contrata) para
enseñanza básica y media, y genera un único archivo consolidado.

Uso (desde la raíz del proyecto):
  python3 src/generador_consolidado_docentes.py --anio 2026
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import Workbook, load_workbook

from utils_consolidado import (
    COL_NAME,
    COL_RUT,
    COL_TIPO_FN,
    SHEET_RESUMEN,
    calcular_funcion_pie,
    calcular_modalidad,
    clean_rut,
    establecimiento_from_path,
    get_establecimiento,
    is_vacancy,
    normalize_text,
    parse_number,
    safe_int,
)

PROJECT_ROOT = Path(__file__).resolve().parent.parent

SHEET_DOCENTES_CANDIDATES = ["4.Docentes", "3.Docentes"]
SHEET_DIRECTIVO_KEYWORD = "equipo directivo"
SHEET_PARVULARIA_KEYWORD = "parvularia"
OUTPUT_PATTERN = "CONSOLIDADO_DOCENTES_{anio}.xlsx"

# Cada docente ocupa 10 filas; los datos están en la primera fila del bloque.
# La fila de inicio se detecta dinámicamente (puede ser 10 u 11 según el archivo).
ROW_STRIDE = 10

# Offsets relativos a la columna donde comienza "HORAS E. BÁSICA"
# Enseñanza Básica: offsets 0..5 (PIE Tit/AC, SEP Tit/AC, GENERAL Tit/AC)
# Enseñanza Media:  offsets 6..11
# Total:            offset 12
HOUR_OFFSETS = {
    "pie_tit_basica":     0,
    "pie_ac_basica":      1,
    "sep_tit_basica":     2,
    "sep_ac_basica":      3,
    "general_tit_basica": 4,
    "general_ac_basica":  5,
    "pie_tit_media":      6,
    "pie_ac_media":       7,
    "sep_tit_media":      8,
    "sep_ac_media":       9,
    "general_tit_media":  10,
    "general_ac_media":   11,
    "total_horas":        12,
}

# Columnas de gestión buscadas dinámicamente en fila 8 por texto normalizado.
# Clave: nombre snake_case para el consolidado. Valor: texto a buscar (normalizado).
GESTION_COLUMNS = {
    "estado_anio_2026":              "estado ano 2026",
    "verificacion":                  "verificacion",
    "observaciones_comision":        "observaciones comision",
    "establecimiento_destinacion":   "establecimiento de destinacion",
    "propuesta_proveer_cargo":       "propuesta para proveer",
    "horas_2025":                    "horas 2025",
    "establecimiento_origen":        "establecimiento origen",
}

HEADERS = [
    "rut",
    "nombre",
    "establecimiento",
    "tipo_funcion",
    "pie_tit_basica",
    "pie_ac_basica",
    "sep_tit_basica",
    "sep_ac_basica",
    "general_tit_basica",
    "general_ac_basica",
    "pie_tit_media",
    "pie_ac_media",
    "sep_tit_media",
    "sep_ac_media",
    "general_tit_media",
    "general_ac_media",
    "total_titular",
    "total_a_contrata",
    "total_horas",
    "modalidad",
    "funcion_pie",
    "discrepancia",
    "estado_anio_2026",
    "verificacion",
    "observaciones_comision",
    "establecimiento_destinacion",
    "propuesta_proveer_cargo",
    "horas_2025",
    "establecimiento_origen",
]



def find_docentes_sheet(wb):
    """Busca la hoja de docentes por nombre ('4.Docentes' o '3.Docentes')."""
    for name in SHEET_DOCENTES_CANDIDATES:
        if name in wb.sheetnames:
            return wb[name], name
    return None, None


def find_gestion_columns(ws) -> Dict[str, int]:
    """Busca dinámicamente las columnas de gestión en fila 8 por texto normalizado.

    Retorna dict {nombre_snake_case: col_number_1indexed}.
    Para 'horas_2025' toma la última coincidencia (la del bloque de decisiones,
    no la de TOTAL horas 2025 en columna T).
    """
    row8 = list(ws.iter_rows(min_row=8, max_row=8, min_col=1, values_only=True))[0]
    found: Dict[str, int] = {}
    for idx, value in enumerate(row8):
        normalized = normalize_text(value)
        if not normalized:
            continue
        for key, search_text in GESTION_COLUMNS.items():
            if search_text in normalized:
                # Para horas_2025 siempre sobreescribimos para quedarnos con la última
                if key == "horas_2025" or key not in found:
                    found[key] = idx + 1  # 1-indexed
    return found


def find_first_data_row(ws) -> int:
    """Detecta la primera fila con datos de docentes (RUT en columna B).

    Busca entre las filas 10 y 12 la primera que tenga un valor numérico
    en columna B (RUT), para distinguir encabezados de datos.
    """
    for row_num in (10, 11, 12):
        value = ws.cell(row=row_num, column=COL_RUT).value
        if value is not None:
            rut = clean_rut(value)
            if rut and any(c.isdigit() for c in rut):
                return row_num
    return 10  # fallback


def find_hours_start_col(ws) -> Optional[int]:
    """Busca dinámicamente la columna donde empieza 'HORAS E. BÁSICA 2026' en fila 7.

    Busca primero con '2026'; si no encuentra, busca solo 'horas' + 'basica'
    tomando la última coincidencia (la de 2026 suele estar después de la de 2025).
    """
    row7 = list(ws.iter_rows(min_row=7, max_row=7, min_col=1, values_only=True))[0]
    # Buscar con año 2026 explícito
    for idx, value in enumerate(row7):
        normalized = normalize_text(value)
        if "horas" in normalized and "basica" in normalized and "2026" in normalized:
            return idx + 1
    # Fallback: tomar la última coincidencia de "horas" + "basica"
    last_match = None
    for idx, value in enumerate(row7):
        normalized = normalize_text(value)
        if "horas" in normalized and "basica" in normalized:
            last_match = idx + 1
    return last_match



def find_parvularia_sheet(wb):
    """Busca la hoja de parvularia por nombre (puede ser '6.Parvularia', '5.Parvularia', etc.)."""
    for name in wb.sheetnames:
        if SHEET_PARVULARIA_KEYWORD in name.lower():
            return wb[name], name
    return None, None


def find_parvularia_hours_col(ws) -> Optional[int]:
    """Busca la columna donde empieza 'HORAS E. PRE-BASICA 2026' en fila 5."""
    row5 = list(ws.iter_rows(min_row=5, max_row=5, min_col=1, values_only=True))[0]
    for idx, value in enumerate(row5):
        normalized = normalize_text(value)
        if "horas" in normalized and "basica" in normalized and "2026" in normalized:
            return idx + 1  # 1-indexed
    return None


def find_parvularia_gestion_columns(ws) -> Dict[str, int]:
    """Busca columnas de gestión en fila 6 para parvularia."""
    row6 = list(ws.iter_rows(min_row=6, max_row=6, min_col=1, values_only=True))[0]
    found: Dict[str, int] = {}
    for idx, value in enumerate(row6):
        normalized = normalize_text(value)
        if not normalized:
            continue
        for key, search_text in GESTION_COLUMNS.items():
            if search_text in normalized:
                if key == "horas_2025" or key not in found:
                    found[key] = idx + 1
    return found


def read_parvularia(file_path: Path, establecimiento: str) -> List[List[object]]:
    """Extrae los registros de parvularia de un archivo Excel."""
    wb = load_workbook(file_path, data_only=True, read_only=True)

    ws, sheet_name = find_parvularia_sheet(wb)
    if ws is None:
        wb.close()
        return []

    if not establecimiento:
        establecimiento = get_establecimiento(wb)
    if not establecimiento:
        establecimiento = establecimiento_from_path(file_path)

    # Buscar columna de inicio de horas 2026
    col_start = find_parvularia_hours_col(ws)
    if col_start is None:
        wb.close()
        return []

    # Offsets de parvularia: PIE Tit/AC, SEP Tit/AC, GENERAL Tit/AC, TOTAL
    # Estructura: col_start+0=PIE Tit, +1=PIE AC, +2=SEP Tit, +3=SEP AC,
    #             +4=GENERAL Tit, +5=GENERAL AC, +6=TOTAL
    parv_offsets = {
        "pie_tit":     0,
        "pie_ac":      1,
        "sep_tit":     2,
        "sep_ac":      3,
        "general_tit": 4,
        "general_ac":  5,
        "total":       6,
    }

    # Buscar columnas de gestión en fila 6
    gestion_cols = find_parvularia_gestion_columns(ws)

    max_col_hours = col_start + max(parv_offsets.values())
    max_col_gestion = max(gestion_cols.values()) if gestion_cols else 0
    max_col = max(max_col_hours, max_col_gestion)

    # Datos desde fila 8, una fila por persona (sin stride)
    all_rows = list(ws.iter_rows(
        min_row=8, max_row=ws.max_row,
        min_col=1, max_col=max_col,
        values_only=True,
    ))
    wb.close()

    records: List[List[object]] = []

    for row in all_rows:
        if row is None:
            continue

        rut_raw = row[COL_RUT - 1] if len(row) >= COL_RUT else None
        rut = clean_rut(rut_raw)
        if not rut or is_vacancy(rut):
            continue

        nombre = str(row[COL_NAME - 1]).strip() if row[COL_NAME - 1] else ""
        tipo_funcion = str(row[COL_TIPO_FN - 1]).strip() if len(row) >= COL_TIPO_FN and row[COL_TIPO_FN - 1] else ""

        # Extraer horas
        pie_tit = parse_number(row[col_start - 1 + parv_offsets["pie_tit"]] if len(row) > col_start - 1 + parv_offsets["pie_tit"] else None)
        pie_ac = parse_number(row[col_start - 1 + parv_offsets["pie_ac"]] if len(row) > col_start - 1 + parv_offsets["pie_ac"] else None)
        sep_tit = parse_number(row[col_start - 1 + parv_offsets["sep_tit"]] if len(row) > col_start - 1 + parv_offsets["sep_tit"] else None)
        sep_ac = parse_number(row[col_start - 1 + parv_offsets["sep_ac"]] if len(row) > col_start - 1 + parv_offsets["sep_ac"] else None)
        gen_tit = parse_number(row[col_start - 1 + parv_offsets["general_tit"]] if len(row) > col_start - 1 + parv_offsets["general_tit"] else None)
        gen_ac = parse_number(row[col_start - 1 + parv_offsets["general_ac"]] if len(row) > col_start - 1 + parv_offsets["general_ac"] else None)
        total_horas = parse_number(row[col_start - 1 + parv_offsets["total"]] if len(row) > col_start - 1 + parv_offsets["total"] else None)

        total_titular = sum(v or 0 for v in (pie_tit, sep_tit, gen_tit))
        total_a_contrata = sum(v or 0 for v in (pie_ac, sep_ac, gen_ac))

        total_calculado = total_titular + total_a_contrata
        discrepancia = safe_int(total_horas) != total_calculado
        funcion_pie = calcular_funcion_pie({
            "pie_tit_basica": pie_tit, "pie_ac_basica": pie_ac,
            "pie_tit_media": None, "pie_ac_media": None,
        })

        # Extraer columnas de gestión
        gestion: Dict[str, str] = {}
        for key, col_num in gestion_cols.items():
            col_idx = col_num - 1
            val = row[col_idx] if len(row) > col_idx and row[col_idx] is not None else None
            if key == "horas_2025":
                gestion[key] = safe_int(parse_number(val))
            else:
                gestion[key] = str(val).strip() if val is not None else ""

        records.append([
            rut,
            nombre,
            establecimiento,
            tipo_funcion,
            safe_int(pie_tit),        # pie_tit_basica
            safe_int(pie_ac),         # pie_ac_basica
            safe_int(sep_tit),        # sep_tit_basica
            safe_int(sep_ac),         # sep_ac_basica
            safe_int(gen_tit),        # general_tit_basica
            safe_int(gen_ac),         # general_ac_basica
            0,                        # pie_tit_media
            0,                        # pie_ac_media
            0,                        # sep_tit_media
            0,                        # sep_ac_media
            0,                        # general_tit_media
            0,                        # general_ac_media
            safe_int(total_titular),
            safe_int(total_a_contrata),
            safe_int(total_horas),
            "Enseñanza Básica",       # modalidad fija para parvularia
            funcion_pie,
            discrepancia,
            gestion.get("estado_anio_2026", ""),
            gestion.get("verificacion", ""),
            gestion.get("observaciones_comision", ""),
            gestion.get("establecimiento_destinacion", ""),
            gestion.get("propuesta_proveer_cargo", ""),
            gestion.get("horas_2025", 0),
            gestion.get("establecimiento_origen", ""),
        ])

    return records


def find_directivo_sheet(wb):
    """Busca la hoja de equipo directivo por nombre (ej: '3.Equipo Directivo')."""
    for name in wb.sheetnames:
        if SHEET_DIRECTIVO_KEYWORD in name.lower():
            return wb[name], name
    return None, None


def find_directivo_hours_col(ws) -> Optional[int]:
    """Busca la columna donde empieza 'HORAS E. BÁSICA 2026' en fila 5."""
    row5 = list(ws.iter_rows(min_row=5, max_row=5, min_col=1, values_only=True))[0]
    # Buscar con año 2026 explícito
    for idx, value in enumerate(row5):
        normalized = normalize_text(value)
        if "horas" in normalized and "basica" in normalized and "2026" in normalized:
            return idx + 1  # 1-indexed
    # Fallback: última coincidencia de "horas" + "basica"
    last_match = None
    for idx, value in enumerate(row5):
        normalized = normalize_text(value)
        if "horas" in normalized and "basica" in normalized:
            last_match = idx + 1
    return last_match


def find_directivo_gestion_columns(ws) -> Dict[str, int]:
    """Busca columnas de gestión en fila 6 para equipo directivo."""
    row6 = list(ws.iter_rows(min_row=6, max_row=6, min_col=1, values_only=True))[0]
    found: Dict[str, int] = {}
    for idx, value in enumerate(row6):
        normalized = normalize_text(value)
        if not normalized:
            continue
        for key, search_text in GESTION_COLUMNS.items():
            if search_text in normalized:
                if key == "horas_2025" or key not in found:
                    found[key] = idx + 1
    return found


def read_equipo_directivo(file_path: Path, establecimiento: str) -> List[List[object]]:
    """Extrae los registros de equipo directivo de un archivo Excel."""
    wb = load_workbook(file_path, data_only=True, read_only=True)

    ws, sheet_name = find_directivo_sheet(wb)
    if ws is None:
        wb.close()
        return []

    if not establecimiento:
        establecimiento = get_establecimiento(wb)
    if not establecimiento:
        establecimiento = establecimiento_from_path(file_path)

    col_start = find_directivo_hours_col(ws)
    if col_start is None:
        wb.close()
        return []

    gestion_cols = find_directivo_gestion_columns(ws)

    max_col_hours = col_start + max(HOUR_OFFSETS.values())
    max_col_gestion = max(gestion_cols.values()) if gestion_cols else 0
    max_col = max(max_col_hours, max_col_gestion)

    # Datos desde fila 8, una fila por persona (sin stride)
    all_rows = list(ws.iter_rows(
        min_row=8, max_row=ws.max_row,
        min_col=1, max_col=max_col,
        values_only=True,
    ))
    wb.close()

    records: List[List[object]] = []

    for row in all_rows:
        if row is None:
            continue

        rut_raw = row[COL_RUT - 1] if len(row) >= COL_RUT else None
        rut = clean_rut(rut_raw)
        if not rut or is_vacancy(rut):
            continue

        nombre = str(row[COL_NAME - 1]).strip() if row[COL_NAME - 1] else ""
        tipo_funcion = str(row[COL_TIPO_FN - 1]).strip() if len(row) >= COL_TIPO_FN and row[COL_TIPO_FN - 1] else ""

        # Extraer horas (mismos offsets que docentes)
        hours: Dict[str, Optional[float]] = {}
        for key, offset in HOUR_OFFSETS.items():
            col_idx = col_start - 1 + offset
            val = row[col_idx] if len(row) > col_idx else None
            hours[key] = parse_number(val)

        tit_keys = [k for k in HOUR_OFFSETS if k.endswith("_tit_basica") or k.endswith("_tit_media")]
        ac_keys = [k for k in HOUR_OFFSETS if k.endswith("_ac_basica") or k.endswith("_ac_media")]

        total_titular = sum(hours.get(k, 0) or 0 for k in tit_keys)
        total_a_contrata = sum(hours.get(k, 0) or 0 for k in ac_keys)
        total_horas = hours.get("total_horas")

        total_calculado = total_titular + total_a_contrata
        discrepancia = safe_int(total_horas) != total_calculado
        modalidad = calcular_modalidad(hours)
        funcion_pie = calcular_funcion_pie(hours)

        # Extraer columnas de gestión
        gestion: Dict[str, str] = {}
        for key, col_num in gestion_cols.items():
            col_idx = col_num - 1
            val = row[col_idx] if len(row) > col_idx and row[col_idx] is not None else None
            if key == "horas_2025":
                gestion[key] = safe_int(parse_number(val))
            else:
                gestion[key] = str(val).strip() if val is not None else ""

        records.append([
            rut,
            nombre,
            establecimiento,
            tipo_funcion,
            safe_int(hours.get("pie_tit_basica")),
            safe_int(hours.get("pie_ac_basica")),
            safe_int(hours.get("sep_tit_basica")),
            safe_int(hours.get("sep_ac_basica")),
            safe_int(hours.get("general_tit_basica")),
            safe_int(hours.get("general_ac_basica")),
            safe_int(hours.get("pie_tit_media")),
            safe_int(hours.get("pie_ac_media")),
            safe_int(hours.get("sep_tit_media")),
            safe_int(hours.get("sep_ac_media")),
            safe_int(hours.get("general_tit_media")),
            safe_int(hours.get("general_ac_media")),
            safe_int(total_titular),
            safe_int(total_a_contrata),
            safe_int(total_horas),
            modalidad,
            funcion_pie,
            discrepancia,
            gestion.get("estado_anio_2026", ""),
            gestion.get("verificacion", ""),
            gestion.get("observaciones_comision", ""),
            gestion.get("establecimiento_destinacion", ""),
            gestion.get("propuesta_proveer_cargo", ""),
            gestion.get("horas_2025", 0),
            gestion.get("establecimiento_origen", ""),
        ])

    return records



def read_docentes(file_path: Path) -> List[List[object]]:
    """Extrae los registros de docentes de un archivo Excel."""
    wb = load_workbook(file_path, data_only=True, read_only=True)

    ws, sheet_name = find_docentes_sheet(wb)
    if ws is None:
        wb.close()
        print(f"  WARN: no existe hoja de docentes en {file_path.name}, saltando.",
              file=sys.stderr)
        return []

    establecimiento = get_establecimiento(wb)
    if not establecimiento:
        establecimiento = establecimiento_from_path(file_path)

    # Buscar dinámicamente dónde empiezan las columnas de horas
    col_start = find_hours_start_col(ws)
    if col_start is None:
        wb.close()
        print(f"  WARN: no se encontró encabezado de horas en {file_path.name}, saltando.",
              file=sys.stderr)
        return []

    # Detectar primera fila de datos
    first_row = find_first_data_row(ws)

    # Buscar columnas de gestión (estado, verificación, etc.)
    gestion_cols = find_gestion_columns(ws)

    # Leer todas las filas hasta la última columna relevante
    max_col_hours = col_start + max(HOUR_OFFSETS.values())
    max_col_gestion = max(gestion_cols.values()) if gestion_cols else 0
    max_col = max(max_col_hours, max_col_gestion)
    all_rows = list(ws.iter_rows(
        min_row=first_row, max_row=ws.max_row,
        min_col=1, max_col=max_col,
        values_only=True,
    ))
    wb.close()

    records: List[List[object]] = []

    for i in range(0, len(all_rows), ROW_STRIDE):
        row = all_rows[i]
        if row is None:
            continue

        rut_raw = row[COL_RUT - 1] if len(row) >= COL_RUT else None
        rut = clean_rut(rut_raw)
        if not rut or is_vacancy(rut):
            continue

        nombre = str(row[COL_NAME - 1]).strip() if row[COL_NAME - 1] else ""
        tipo_funcion = str(row[COL_TIPO_FN - 1]).strip() if len(row) >= COL_TIPO_FN and row[COL_TIPO_FN - 1] else ""

        # Extraer horas por columna (posición dinámica)
        hours: Dict[str, Optional[float]] = {}
        for key, offset in HOUR_OFFSETS.items():
            col_idx = col_start - 1 + offset  # 0-indexed
            val = row[col_idx] if len(row) > col_idx else None
            hours[key] = parse_number(val)

        # Calcular totales titular y a contrata
        tit_keys = [k for k in HOUR_OFFSETS if k.endswith("_tit_basica") or k.endswith("_tit_media")]
        ac_keys = [k for k in HOUR_OFFSETS if k.endswith("_ac_basica") or k.endswith("_ac_media")]

        total_titular = sum(hours.get(k, 0) or 0 for k in tit_keys)
        total_a_contrata = sum(hours.get(k, 0) or 0 for k in ac_keys)
        total_horas = hours.get("total_horas")

        total_calculado = total_titular + total_a_contrata
        discrepancia = safe_int(total_horas) != total_calculado
        modalidad = calcular_modalidad(hours)
        funcion_pie = calcular_funcion_pie(hours)

        # Extraer columnas de gestión
        gestion: Dict[str, str] = {}
        for key, col_num in gestion_cols.items():
            col_idx = col_num - 1  # 0-indexed
            val = row[col_idx] if len(row) > col_idx and row[col_idx] is not None else None
            if key == "horas_2025":
                gestion[key] = safe_int(parse_number(val))
            else:
                gestion[key] = str(val).strip() if val is not None else ""

        records.append([
            rut,
            nombre,
            establecimiento,
            tipo_funcion,
            safe_int(hours.get("pie_tit_basica")),
            safe_int(hours.get("pie_ac_basica")),
            safe_int(hours.get("sep_tit_basica")),
            safe_int(hours.get("sep_ac_basica")),
            safe_int(hours.get("general_tit_basica")),
            safe_int(hours.get("general_ac_basica")),
            safe_int(hours.get("pie_tit_media")),
            safe_int(hours.get("pie_ac_media")),
            safe_int(hours.get("sep_tit_media")),
            safe_int(hours.get("sep_ac_media")),
            safe_int(hours.get("general_tit_media")),
            safe_int(hours.get("general_ac_media")),
            safe_int(total_titular),
            safe_int(total_a_contrata),
            safe_int(total_horas),
            modalidad,
            funcion_pie,
            discrepancia,
            gestion.get("estado_anio_2026", ""),
            gestion.get("verificacion", ""),
            gestion.get("observaciones_comision", ""),
            gestion.get("establecimiento_destinacion", ""),
            gestion.get("propuesta_proveer_cargo", ""),
            gestion.get("horas_2025", 0),
            gestion.get("establecimiento_origen", ""),
        ])

    return records


def load_config(project_root: Path) -> dict:
    config_path = project_root / "config.json"
    if not config_path.exists():
        raise FileNotFoundError(f"no se encuentra config.json en {project_root}")
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def build_consolidado(project_root: Path, anio: int) -> Path:
    config = load_config(project_root)
    output_dir = project_root / config["rutas"]["consolidados"]

    # Fuentes de datos: establecimientos + rurales_unidocente
    source_dirs = [
        project_root / config["sync"]["mapeo"]["dotacion"],
        project_root / config["sync"]["mapeo"]["rurales"],
    ]

    files: List[Path] = []
    for source_dir in source_dirs:
        if not source_dir.exists():
            print(f"  WARN: no existe {source_dir}, saltando.", file=sys.stderr)
            continue
        found = sorted(source_dir.rglob("*.xlsx"))
        found = [f for f in found if not f.name.startswith("~$")]
        print(f"Encontrados {len(found)} archivos en {source_dir}")
        files.extend(found)

    if not files:
        raise FileNotFoundError("no se encontraron archivos .xlsx en ninguna fuente")

    print(f"Procesando {len(files)} archivos en total\n")

    consolidated: List[List[object]] = []
    errores = 0

    total_parvularia = 0
    total_directivo = 0

    for file_path in files:
        try:
            rows = read_docentes(file_path)
            # Leer establecimiento una sola vez para pasar a las demás funciones
            wb_aux = load_workbook(file_path, data_only=True, read_only=True)
            establecimiento = get_establecimiento(wb_aux)
            wb_aux.close()
            # Leer equipo directivo
            rows_dir = read_equipo_directivo(file_path, establecimiento)
            total_dir = len(rows_dir)
            total_directivo += total_dir
            # Leer parvularia
            rows_parv = read_parvularia(file_path, establecimiento)
            total_parv = len(rows_parv)
            total_parvularia += total_parv
            extras = []
            if total_dir > 0:
                extras.append(f"{total_dir} directivo")
            if total_parv > 0:
                extras.append(f"{total_parv} parvularia")
            extras_info = f" + {' + '.join(extras)}" if extras else ""
            print(f"  {file_path.name}: {len(rows)} docentes{extras_info}")
            consolidated.extend(rows_dir)
            consolidated.extend(rows)
            consolidated.extend(rows_parv)
        except Exception as exc:
            print(f"  ERROR en {file_path.name}: {exc}", file=sys.stderr)
            errores += 1

    output_dir.mkdir(parents=True, exist_ok=True)
    out_path = output_dir / OUTPUT_PATTERN.format(anio=anio)

    wb = Workbook()
    ws = wb.active
    ws.title = "consolidado_docentes"
    ws.append(HEADERS)
    for row in consolidated:
        ws.append(row)
    wb.save(out_path)

    total_docentes = len(consolidated) - total_parvularia - total_directivo
    print(f"\nTotal: {len(consolidated)} registros consolidados "
          f"({total_directivo} directivo + {total_docentes} docentes + {total_parvularia} parvularia, "
          f"{errores} archivos con error)")
    return out_path


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Genera CONSOLIDADO_DOCENTES_<anio>.xlsx desde las planillas "
            "de establecimientos y rurales unidocentes."
        )
    )
    parser.add_argument("--anio", type=int, required=True, help="año de salida (ej: 2026)")
    parser.add_argument(
        "--project-root", default=None,
        help="raíz del proyecto (default: se detecta desde ubicación del script)",
    )
    args = parser.parse_args()

    project_root = Path(args.project_root).resolve() if args.project_root else PROJECT_ROOT
    try:
        out_path = build_consolidado(project_root=project_root, anio=args.anio)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print(f"Consolidado generado: {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

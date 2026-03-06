#!/usr/bin/env python3
"""Genera un consolidado de asistentes desde las planillas de establecimientos.

Lee la hoja de asistentes ("5.Asistentes" o variantes) de cada archivo Excel
en data/establecimientos/ y data/rurales_unidocente/, extrae horas por fuente
de financiamiento (PIE, SEP, General) y tipo (Indefinido / Plazo Fijo) para
enseñanza básica y media, y genera un único archivo consolidado.

Uso (desde la raíz del proyecto):
  python3 src/generador_consolidado_asistentes.py --anio 2026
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

SHEET_ASISTENTES_CANDIDATES = ["5.Asistentes", "4.Asistentes", "6.Asistentes"]
OUTPUT_PATTERN = "CONSOLIDADO_ASISTENTES_{anio}.xlsx"

# Columnas de identificación adicionales para asistentes (1-indexed)
COL_ESCALAFON = 4  # D: escalafón (TECNICO, ADMINISTRATIVO, AUXILIAR, PROFESIONAL)
COL_FUNCION = 5    # E: función

# Offsets relativos a la columna donde comienza "HORAS E. BÁSICA 2026" (fila 5).
# Básica:  offsets 0..5  (PIE IND/PF, SEP IND/PF, GENERAL IND/PF)
# Media:   offsets 6..11
# Total:   offset 12
HOUR_OFFSETS = {
    "pie_ind_basica":     0,
    "pie_pf_basica":      1,
    "sep_ind_basica":     2,
    "sep_pf_basica":      3,
    "general_ind_basica": 4,
    "general_pf_basica":  5,
    "pie_ind_media":      6,
    "pie_pf_media":       7,
    "sep_ind_media":      8,
    "sep_pf_media":       9,
    "general_ind_media":  10,
    "general_pf_media":   11,
    "total_horas":        12,
}

# Columnas de gestión buscadas dinámicamente en fila 6 por texto normalizado.
# En asistentes la columna de reubicación se llama "ESTABLECIMIENTO DE REUBICACIÓN"
# (vs "DESTINACION" en docentes), pero se expone con la misma clave de salida.
GESTION_COLUMNS = {
    "estado_anio_2026":              "estado ano 2026",
    "verificacion":                  "verificacion",
    "observaciones_comision":        "observaciones comision",
    "establecimiento_destinacion":   "establecimiento de reubicacion",
    "propuesta_proveer_cargo":       "propuesta para proveer",
    "horas_2025":                    "horas 2025",
    "establecimiento_origen":        "establecimiento origen",
}

HEADERS = [
    "rut",
    "nombre",
    "establecimiento",
    "escalafon",
    "funcion",
    "pie_ind_basica",
    "pie_pf_basica",
    "sep_ind_basica",
    "sep_pf_basica",
    "general_ind_basica",
    "general_pf_basica",
    "pie_ind_media",
    "pie_pf_media",
    "sep_ind_media",
    "sep_pf_media",
    "general_ind_media",
    "general_pf_media",
    "total_indefinido",
    "total_plazo_fijo",
    "total_horas",
    "modalidad",
    "discrepancia",
    "estado_anio_2026",
    "verificacion",
    "observaciones_comision",
    "establecimiento_destinacion",
    "propuesta_proveer_cargo",
    "horas_2025",
    "establecimiento_origen",
]


def find_asistentes_sheet(wb):
    """Busca la hoja de asistentes por nombre."""
    for name in SHEET_ASISTENTES_CANDIDATES:
        if name in wb.sheetnames:
            return wb[name], name
    # Fallback: buscar cualquier hoja que contenga "asistente"
    for name in wb.sheetnames:
        if "asistente" in name.lower():
            return wb[name], name
    return None, None


def find_hours_start_col(ws) -> Optional[int]:
    """Busca dinámicamente la columna donde empieza 'HORAS E. BÁSICA 2026' en fila 5.

    Busca primero con '2026'; si no encuentra, toma la última coincidencia
    de 'horas' + 'basica' (la de 2026 suele estar después de la de 2025).
    """
    row5 = list(ws.iter_rows(min_row=5, max_row=5, min_col=1, values_only=True))[0]
    for idx, value in enumerate(row5):
        normalized = normalize_text(value)
        if "horas" in normalized and "basica" in normalized and "2026" in normalized:
            return idx + 1
    last_match = None
    for idx, value in enumerate(row5):
        normalized = normalize_text(value)
        if "horas" in normalized and "basica" in normalized:
            last_match = idx + 1
    return last_match


def find_gestion_columns(ws) -> Dict[str, int]:
    """Busca dinámicamente las columnas de gestión en fila 6 por texto normalizado.

    Retorna dict {nombre_snake_case: col_number_1indexed}.
    Para 'horas_2025' toma la última coincidencia.
    """
    row6 = list(ws.iter_rows(min_row=6, max_row=6, min_col=1, values_only=True))[0]
    found: Dict[str, int] = {}
    for idx, value in enumerate(row6):
        normalized = normalize_text(value)
        if not normalized:
            continue
        for key, search_text in GESTION_COLUMNS.items():
            if search_text in normalized:
                if key == "horas_2025" or key not in found:
                    found[key] = idx + 1  # 1-indexed
    return found


def read_asistentes(file_path: Path, establecimiento: str = "") -> List[List[object]]:
    """Extrae los registros de asistentes de un archivo Excel."""
    wb = load_workbook(file_path, data_only=True, read_only=True)

    ws, sheet_name = find_asistentes_sheet(wb)
    if ws is None:
        wb.close()
        return []

    if not establecimiento:
        establecimiento = get_establecimiento(wb)
    if not establecimiento:
        establecimiento = establecimiento_from_path(file_path)

    col_start = find_hours_start_col(ws)
    if col_start is None:
        wb.close()
        print(
            f"  WARN: no se encontró encabezado de horas en {file_path.name} (asistentes), saltando.",
            file=sys.stderr,
        )
        return []

    gestion_cols = find_gestion_columns(ws)

    max_col_hours = col_start + max(HOUR_OFFSETS.values())
    max_col_gestion = max(gestion_cols.values()) if gestion_cols else 0
    max_col = max(max_col_hours, max_col_gestion)

    # Datos desde fila 8, una fila por persona (sin stride)
    all_rows = list(
        ws.iter_rows(min_row=8, max_row=ws.max_row, min_col=1, max_col=max_col, values_only=True)
    )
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
        escalafon = (
            str(row[COL_ESCALAFON - 1]).strip()
            if len(row) >= COL_ESCALAFON and row[COL_ESCALAFON - 1]
            else ""
        )
        funcion = (
            str(row[COL_FUNCION - 1]).strip()
            if len(row) >= COL_FUNCION and row[COL_FUNCION - 1]
            else ""
        )

        # Extraer horas por columna (posición dinámica)
        hours: Dict[str, Optional[float]] = {}
        for key, offset in HOUR_OFFSETS.items():
            col_idx = col_start - 1 + offset  # 0-indexed
            val = row[col_idx] if len(row) > col_idx else None
            hours[key] = parse_number(val)

        ind_keys = [k for k in HOUR_OFFSETS if k.endswith("_ind_basica") or k.endswith("_ind_media")]
        pf_keys = [k for k in HOUR_OFFSETS if k.endswith("_pf_basica") or k.endswith("_pf_media")]

        total_indefinido = sum(hours.get(k, 0) or 0 for k in ind_keys)
        total_plazo_fijo = sum(hours.get(k, 0) or 0 for k in pf_keys)
        total_horas = hours.get("total_horas")

        total_calculado = total_indefinido + total_plazo_fijo
        discrepancia = safe_int(total_horas) != total_calculado
        modalidad = calcular_modalidad(hours)

        # Extraer columnas de gestión
        gestion: Dict[str, object] = {}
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
            escalafon,
            funcion,
            safe_int(hours.get("pie_ind_basica")),
            safe_int(hours.get("pie_pf_basica")),
            safe_int(hours.get("sep_ind_basica")),
            safe_int(hours.get("sep_pf_basica")),
            safe_int(hours.get("general_ind_basica")),
            safe_int(hours.get("general_pf_basica")),
            safe_int(hours.get("pie_ind_media")),
            safe_int(hours.get("pie_pf_media")),
            safe_int(hours.get("sep_ind_media")),
            safe_int(hours.get("sep_pf_media")),
            safe_int(hours.get("general_ind_media")),
            safe_int(hours.get("general_pf_media")),
            safe_int(total_indefinido),
            safe_int(total_plazo_fijo),
            safe_int(total_horas),
            modalidad,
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
    sin_hoja = 0

    for file_path in files:
        try:
            wb_aux = load_workbook(file_path, data_only=True, read_only=True)
            establecimiento = get_establecimiento(wb_aux)
            wb_aux.close()

            rows = read_asistentes(file_path, establecimiento)
            if rows:
                print(f"  {file_path.name}: {len(rows)} asistentes")
                consolidated.extend(rows)
            else:
                sin_hoja += 1
        except Exception as exc:
            print(f"  ERROR en {file_path.name}: {exc}", file=sys.stderr)
            errores += 1

    output_dir.mkdir(parents=True, exist_ok=True)
    out_path = output_dir / OUTPUT_PATTERN.format(anio=anio)

    wb = Workbook()
    ws = wb.active
    ws.title = "consolidado_asistentes"
    ws.append(HEADERS)
    for row in consolidated:
        ws.append(row)
    wb.save(out_path)

    print(
        f"\nTotal: {len(consolidated)} asistentes consolidados "
        f"({sin_hoja} archivos sin hoja de asistentes, {errores} con error)"
    )
    return out_path


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Genera CONSOLIDADO_ASISTENTES_<anio>.xlsx desde las planillas "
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

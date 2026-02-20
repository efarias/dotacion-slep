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
import unicodedata
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import Workbook, load_workbook

PROJECT_ROOT = Path(__file__).resolve().parent.parent

SHEET_DOCENTES_CANDIDATES = ["4.Docentes", "3.Docentes"]
SHEET_RESUMEN = "1.Resumen 2025"
OUTPUT_PATTERN = "CONSOLIDADO_DOCENTES_{anio}.xlsx"

# Cada docente ocupa 10 filas; los datos están en la primera fila del bloque.
# La fila de inicio se detecta dinámicamente (puede ser 10 u 11 según el archivo).
ROW_STRIDE = 10

# Columnas de identificación (1-indexed)
COL_RUT = 2       # B: RUT
COL_NAME = 3      # C: nombre completo
COL_TIPO_FN = 5   # E: tipo función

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
    """Busca dinámicamente la columna donde empieza 'HORAS E. BÁSICA' en fila 7."""
    row7 = list(ws.iter_rows(min_row=7, max_row=7, min_col=1, values_only=True))[0]
    for idx, value in enumerate(row7):
        normalized = normalize_text(value)
        if "horas" in normalized and "basica" in normalized:
            return idx + 1  # 1-indexed
    return None


def calcular_modalidad(hours: dict) -> str:
    """Determina la modalidad de enseñanza según las horas asignadas."""
    basica = sum(hours.get(k, 0) or 0 for k in (
        "pie_tit_basica", "pie_ac_basica", "sep_tit_basica",
        "sep_ac_basica", "general_tit_basica", "general_ac_basica",
    ))
    media = sum(hours.get(k, 0) or 0 for k in (
        "pie_tit_media", "pie_ac_media", "sep_tit_media",
        "sep_ac_media", "general_tit_media", "general_ac_media",
    ))
    pie_total = sum(hours.get(k, 0) or 0 for k in (
        "pie_tit_basica", "pie_ac_basica", "pie_tit_media", "pie_ac_media",
    ))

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
    """Determina la función PIE según las horas PIE asignadas."""
    pie_total = sum(hours.get(k, 0) or 0 for k in (
        "pie_tit_basica", "pie_ac_basica", "pie_tit_media", "pie_ac_media",
    ))
    if pie_total <= 0:
        return ""
    if pie_total <= 3:
        return "Horas Colaborativas"
    return "Profesor Especialista"


def is_vacancy(rut: str) -> bool:
    """Detecta si el RUT corresponde a una vacante (NN, sin asignar, etc.)."""
    upper = rut.upper()
    return upper.startswith("NN") or upper.startswith("S/") or not any(c.isdigit() for c in upper)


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

        # Saltar docentes sin horas asignadas
        if (total_horas is None or total_horas <= 0) and total_titular == 0 and total_a_contrata == 0:
            continue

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

    for file_path in files:
        try:
            rows = read_docentes(file_path)
            print(f"  {file_path.name}: {len(rows)} docentes")
            consolidated.extend(rows)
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

    print(f"\nTotal: {len(consolidated)} docentes consolidados ({errores} archivos con error)")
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

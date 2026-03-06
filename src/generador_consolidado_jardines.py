#!/usr/bin/env python3
"""Genera un consolidado de funcionarias para jardines infantiles.

Uso (desde la raíz del proyecto):
  python3 src/generador_consolidado_jardines.py --anio 2026
"""

from __future__ import annotations

import argparse
import json
import sys
import unicodedata
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import Workbook, load_workbook

# Raíz del proyecto (relativa a la ubicación de este script: src/)
PROJECT_ROOT = Path(__file__).resolve().parent.parent
SHEET_NAME = "2.Funcionarias"
OUTPUT_PATTERN = "CONSOLIDADO_JARDINES_{anio}.xlsx"
HEADERS = [
    "rut",
    "nombre",
    "escalafon",
    "tipo_de_contrato",
    "total_horas",
    "establecimiento",
]


def clean_rut(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip().replace(".", "").replace(" ", "")


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip().lower()
    text = "".join(
        ch for ch in unicodedata.normalize("NFD", text) if unicodedata.category(ch) != "Mn"
    )
    return " ".join(text.split())


def parse_number(value: object) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip().replace(" ", "")
    if not text:
        return None

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")

    try:
        return float(text)
    except ValueError:
        return None


def is_missing_text(value: object) -> bool:
    if value is None:
        return True
    text = str(value).strip()
    if not text:
        return True
    up = text.upper()
    if up.startswith("#"):
        return True
    if up in {"0", "0.0"}:
        return True
    return False


def find_columns(ws) -> Dict[str, int]:
    row6 = next(ws.iter_rows(min_row=6, max_row=6, values_only=True))
    row7 = next(ws.iter_rows(min_row=7, max_row=7, values_only=True))

    columns: Dict[str, int] = {}
    for idx, value in enumerate(row7, start=1):
        normalized = normalize_text(value)
        if normalized in {"ingrese rut", "ingrese rut:"}:
            columns["rut"] = idx
        elif normalized == "nombre":
            columns["nombre"] = idx
        elif normalized == "escalafon":
            columns["escalafon"] = idx
        elif normalized == "tipo de contrato":
            columns["tipo_de_contrato"] = idx

    for idx, value in enumerate(row6, start=1):
        if normalize_text(value) == "total 2024":
            columns["total_horas"] = idx
            break

    required = {"rut", "nombre", "escalafon", "tipo_de_contrato", "total_horas"}
    missing = required - set(columns)
    if missing:
        raise ValueError(f"faltan columnas requeridas: {', '.join(sorted(missing))}")

    return columns


def build_docentes_lookup(workbook) -> Dict[str, Dict[str, str]]:
    docentes_sheet = None
    for name in workbook.sheetnames:
        if normalize_text(name) == "docentes24":
            docentes_sheet = workbook[name]
            break

    if docentes_sheet is None:
        return {}

    lookup: Dict[str, Dict[str, str]] = {}
    for row in docentes_sheet.iter_rows(min_row=2, min_col=1, max_col=4, values_only=True):
        rut = clean_rut(row[0] if len(row) > 0 else None)
        if not rut:
            continue
        key = rut.upper()
        entry = {
            "nombre": "" if len(row) <= 1 or row[1] is None else str(row[1]).strip(),
            "escalafon": "" if len(row) <= 2 or row[2] is None else str(row[2]).strip(),
            "tipo_de_contrato": "" if len(row) <= 3 or row[3] is None else str(row[3]).strip(),
        }
        # Mantiene el primer registro válido por RUT para evitar sobrescrituras accidentales.
        if key not in lookup:
            lookup[key] = entry

    return lookup


def read_records(file_path: Path) -> List[List[object]]:
    workbook = load_workbook(file_path, data_only=True, read_only=True)
    if SHEET_NAME not in workbook.sheetnames:
        workbook.close()
        raise ValueError(f"no existe la hoja '{SHEET_NAME}'")

    ws = workbook[SHEET_NAME]
    columns = find_columns(ws)
    docentes_lookup = build_docentes_lookup(workbook)
    max_col = max(columns.values())
    records: List[List[object]] = []

    for row in ws.iter_rows(min_row=8, max_row=ws.max_row, min_col=1, max_col=max_col, values_only=True):
        rut_raw = row[columns["rut"] - 1] if len(row) >= columns["rut"] else None
        nombre_raw = row[columns["nombre"] - 1] if len(row) >= columns["nombre"] else None
        escalafon_raw = row[columns["escalafon"] - 1] if len(row) >= columns["escalafon"] else None
        tipo_raw = row[columns["tipo_de_contrato"] - 1] if len(row) >= columns["tipo_de_contrato"] else None
        total_raw = row[columns["total_horas"] - 1] if len(row) >= columns["total_horas"] else None

        rut = clean_rut(rut_raw)
        if not rut:
            continue
        if normalize_text(rut).startswith("ingrese rut"):
            continue

        total_horas = parse_number(total_raw)
        if total_horas is None or total_horas <= 0:
            continue

        doc_entry = docentes_lookup.get(rut.upper(), {})
        nombre = doc_entry.get("nombre", "") if is_missing_text(nombre_raw) else str(nombre_raw).strip()
        escalafon = (
            doc_entry.get("escalafon", "") if is_missing_text(escalafon_raw) else str(escalafon_raw).strip()
        )
        tipo = (
            doc_entry.get("tipo_de_contrato", "")
            if is_missing_text(tipo_raw)
            else str(tipo_raw).strip()
        )

        records.append(
            [
                rut,
                nombre,
                escalafon,
                tipo,
                int(total_horas) if total_horas.is_integer() else total_horas,
                file_path.stem.replace("_", " ").title(),
            ]
        )

    workbook.close()
    return records


def load_config(project_root: Path) -> dict:
    config_path = project_root / "config.json"
    if not config_path.exists():
        raise FileNotFoundError(f"no se encuentra config.json en {project_root}")
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def build_consolidado(project_root: Path, anio: int) -> Path:
    config = load_config(project_root)
    source_dir = project_root / config["sync"]["mapeo"]["jardines"]
    output_dir = project_root / config["rutas"]["consolidados"]

    if not source_dir.exists():
        raise FileNotFoundError(f"no existe el directorio: {source_dir}")

    files = sorted(source_dir.glob("*.xlsx"))
    if not files:
        raise FileNotFoundError(f"no se encontraron archivos .xlsx en: {source_dir}")

    consolidated_rows: List[List[object]] = []
    for file_path in files:
        rows = read_records(file_path)
        consolidated_rows.extend(rows)

    output_dir.mkdir(parents=True, exist_ok=True)
    out_path = output_dir / OUTPUT_PATTERN.format(anio=anio)
    workbook = Workbook()
    ws = workbook.active
    ws.title = "consolidado"
    ws.append(HEADERS)
    for row in consolidated_rows:
        ws.append(row)
    workbook.save(out_path)

    return out_path


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Genera el archivo CONSOLIDADO_JARDINES_<anio>.xlsx desde los archivos "
            "de jardines infantiles sincronizados en data/jardines/."
        )
    )
    parser.add_argument("--anio", type=int, required=True, help="anio de salida (ej: 2026)")
    parser.add_argument(
        "--project-root",
        default=None,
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

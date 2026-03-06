#!/usr/bin/env python3
"""
Genera correos institucionales para funcionarios desvinculados del programa 02.

Fuentes:
    data/consolidados_gp/consolidado_tc_docentes.xlsx
    data/consolidados_gp/consolidado_tc_asistentes.xlsx

Output:
    output/consolidados/CORREOS_DESVINCULADOS.xlsx
    output/consolidados/WORKSPACE_BAJAS.csv
"""

import csv
import unicodedata
import re
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

PROJECT_ROOT = Path(__file__).resolve().parent.parent

FUENTES = {
    "Docentes": PROJECT_ROOT / "data/consolidados_gp/consolidado_tc_docentes.xlsx",
    "Asistentes": PROJECT_ROOT / "data/consolidados_gp/consolidado_tc_asistentes.xlsx",
}
OUTPUT_XLSX = PROJECT_ROOT / "output/consolidados/CORREOS_DESVINCULADOS.xlsx"
OUTPUT_CSV  = PROJECT_ROOT / "output/consolidados/WORKSPACE_BAJAS.csv"

DOMINIO   = "slepchinchorro.cl"
ORG_UNIT  = "/SLEP Chinchorro/"
PASSWORD  = "****"


def normalizar(texto: str) -> str:
    """Elimina tildes, convierte ñ→n y pasa a minúsculas."""
    texto = texto.strip()
    # Descomponer caracteres Unicode y eliminar diacríticos
    nfkd = unicodedata.normalize("NFKD", texto)
    sin_tilde = "".join(c for c in nfkd if not unicodedata.combining(c))
    # Reemplazar ñ/Ñ antes de eliminar diacríticos (ya manejado arriba, pero por si acaso)
    sin_tilde = sin_tilde.replace("ñ", "n").replace("Ñ", "n")
    # Eliminar cualquier carácter que no sea letra o espacio
    limpio = re.sub(r"[^a-zA-Z\s]", "", sin_tilde)
    return limpio.lower().strip()


def parsear_nombre(nombre_completo: str) -> dict | None:
    """
    Descompone 'APELLIDO_PAT APELLIDO_MAT PRIMER_NOMBRE [otros...]' en sus partes.
    Retorna None si el nombre no tiene al menos 3 palabras.
    """
    if not nombre_completo:
        return None
    palabras = nombre_completo.strip().split()
    if len(palabras) < 3:
        return None

    apellido_pat  = palabras[0]
    apellido_mat  = palabras[1]
    primer_nombre = palabras[2]
    # Todos los nombres después del primer nombre (para Last Name en Workspace)
    nombres_resto = " ".join(palabras[2:])

    correo = (
        f"{normalizar(primer_nombre)}"
        f".{normalizar(apellido_pat)}{normalizar(apellido_mat)[:2]}"
        f"@{DOMINIO}"
    )
    return {
        "first_name": primer_nombre.capitalize(),
        "last_name": apellido_pat.capitalize(),
        "correo": correo,
    }


def generar_correo(nombre_completo: str) -> str | None:
    parsed = parsear_nombre(nombre_completo)
    return parsed["correo"] if parsed else None


def leer_funcionarios(path: Path, tipo: str) -> list[dict]:
    """Lee un Excel y retorna lista de dicts con rut, nombre, correo, tipo."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    registros = []

    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True)):
        rut = row[0]
        nombre = row[1]
        if not rut and not nombre:
            continue

        parsed = parsear_nombre(str(nombre)) if nombre else None
        registros.append({
            "tipo": tipo,
            "rut": rut or "",
            "nombre": nombre or "",
            "correo":      parsed["correo"]     if parsed else "ERROR - revisar nombre",
            "first_name":  parsed["first_name"] if parsed else "",
            "last_name":   parsed["last_name"]  if parsed else "",
        })

    wb.close()
    return registros


def escribir_excel(registros: list[dict], output: Path) -> None:
    """Escribe el Excel de salida con dos hojas (una por tipo) y una hoja resumen."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # eliminar hoja por defecto

    HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
    HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
    ALT_FILL = PatternFill("solid", fgColor="D6E4F0")

    tipos = {}
    for r in registros:
        tipos.setdefault(r["tipo"], []).append(r)

    # Hoja por tipo
    for tipo, filas in tipos.items():
        ws = wb.create_sheet(title=tipo)
        encabezados = ["RUT", "NOMBRE", "CORREO INSTITUCIONAL"]
        ws.append(encabezados)

        # Formato encabezado
        for col, _ in enumerate(encabezados, 1):
            cell = ws.cell(row=1, column=col)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center")

        for idx, fila in enumerate(filas, 2):
            ws.cell(idx, 1, fila["rut"])
            ws.cell(idx, 2, fila["nombre"])
            ws.cell(idx, 3, fila["correo"])
            if idx % 2 == 0:
                for col in range(1, 4):
                    ws.cell(idx, col).fill = ALT_FILL

        # Anchos de columna
        ws.column_dimensions["A"].width = 16
        ws.column_dimensions["B"].width = 50
        ws.column_dimensions["C"].width = 45

    # Hoja resumen (todos juntos)
    ws_all = wb.create_sheet(title="Todos", index=0)
    encabezados = ["TIPO", "RUT", "NOMBRE", "CORREO INSTITUCIONAL"]
    ws_all.append(encabezados)
    for col in range(1, 5):
        cell = ws_all.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")

    for idx, fila in enumerate(registros, 2):
        ws_all.cell(idx, 1, fila["tipo"])
        ws_all.cell(idx, 2, fila["rut"])
        ws_all.cell(idx, 3, fila["nombre"])
        ws_all.cell(idx, 4, fila["correo"])
        if idx % 2 == 0:
            for col in range(1, 5):
                ws_all.cell(idx, col).fill = ALT_FILL

    ws_all.column_dimensions["A"].width = 14
    ws_all.column_dimensions["B"].width = 16
    ws_all.column_dimensions["C"].width = 50
    ws_all.column_dimensions["D"].width = 45

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def escribir_csv(registros: list[dict], output: Path) -> None:
    """Genera CSV para importación masiva en Google Workspace."""
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([
            "First Name [Required]",
            "Last Name [Required]",
            "Email Address [Required]",
            "Password [Required]",
            "Org Unit Path [Required]",
        ])
        for r in registros:
            if r["correo"].startswith("ERROR"):
                continue
            writer.writerow([
                r["first_name"],
                r["last_name"],
                r["correo"],
                PASSWORD,
                ORG_UNIT,
            ])


def main():
    todos = []
    for tipo, path in FUENTES.items():
        if not path.exists():
            print(f"[ERROR] No se encuentra: {path}")
            continue
        registros = leer_funcionarios(path, tipo)
        todos.extend(registros)
        print(f"[OK] {tipo}: {len(registros)} funcionarios procesados")

    if not todos:
        print("[ERROR] No se procesó ningún registro.")
        return

    escribir_excel(todos, OUTPUT_XLSX)
    escribir_csv(todos, OUTPUT_CSV)
    print(f"\n[OK] Excel generado : {OUTPUT_XLSX}")
    print(f"[OK] CSV generado   : {OUTPUT_CSV}")
    print(f"     Total registros : {len(todos)}")

    # Mostrar muestra
    print("\nMuestra (primeros 5):")
    print(f"{'NOMBRE':<50} {'CORREO'}")
    print("-" * 90)
    for r in todos[:5]:
        print(f"{str(r['nombre']):<50} {r['correo']}")


if __name__ == "__main__":
    main()

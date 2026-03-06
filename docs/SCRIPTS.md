# Scripts del Proyecto — Referencia

## Interfaz principal (`src/genres.py`)

Aplicativo TUI unificado que integra todas las funciones del proyecto.

```bash
python3 src/genres.py
```

Abre un menú interactivo con las opciones:
- Sincronizar desde Google Drive
- Consolidado Docentes / Jardines / Asistentes
- Resoluciones
- Backup
- Verificar proyecto

---

## Scripts de sincronización (Bash)

### `src/utils/sync_drive_to_local.sh`

Script principal de sincronización **interactiva con dry-run + confirmación**.

| Argumento | Qué sincroniza | Destino local |
|-----------|---------------|---------------|
| `establecimientos` | Carpetas `*_DOTACIÓN` | `data/establecimientos/` |
| `rurales` | `RURALES UNIDOCENTES/` | `data/rurales_unidocente/` |
| `jardines` | `JARDINES INFANTILES SLEPCH/` | `data/jardines/` |
| `todo` | Los tres anteriores | Según cada categoría |
| *(sin argumento)* | Muestra menú interactivo | — |

```bash
bash src/utils/sync_drive_to_local.sh
bash src/utils/sync_drive_to_local.sh establecimientos
bash src/utils/sync_drive_to_local.sh todo
```

Comportamiento: ejecuta dry-run → muestra diferencias → pide confirmación → sincroniza.
Usa `--use-server-modtime`, `--track-renames` y `--delete-during`.

---

### `src/utils/sync_drive_auto.sh`

Sincronización **sin confirmación**, diseñada para cron o systemd.

```bash
bash src/utils/sync_drive_auto.sh
```

---

### `src/utils/prueba_sync.sh`

Prueba con **un solo establecimiento** (`AMÉRICA_DOTACIÓN`). Útil para
verificar la configuración antes de sincronizar todo.

```bash
bash src/utils/prueba_sync.sh
```

---

### `src/utils/check_rclone_setup.sh`

Verifica dependencias: rclone, jq, remote configurado, scripts ejecutables,
filtros y carpeta de logs.

```bash
bash src/utils/check_rclone_setup.sh
```

---

### `src/utils/sync-drive-slep.service` / `.timer`

Servicio systemd para automatizar `sync_drive_auto.sh`.

```bash
sudo cp src/utils/sync-drive-slep.service /etc/systemd/system/
sudo cp src/utils/sync-drive-slep.timer /etc/systemd/system/
sudo systemctl daemon-reload
sudo systemctl enable --now sync-drive-slep.timer
```

---

## Scripts de consolidación (Python)

### `src/generador_consolidado_jardines.py`

Genera el consolidado de funcionarias de jardines infantiles.

**Input:** `data/jardines/*.xlsx` (hoja `2.Funcionarias`)
**Output:** `output/consolidados/CONSOLIDADO_JARDINES_{anio}.xlsx`

```bash
python3 src/generador_consolidado_jardines.py --anio 2026
```

---

### `src/generador_consolidado_docentes.py`

Genera el consolidado de docentes de establecimientos (equipo directivo,
docentes titulares/a contrata y parvularia).

**Input:** `data/establecimientos/**/*.xlsx` + `data/rurales_unidocente/**/*.xlsx`
**Hoja:** `4.Docentes` (o `3.Docentes` si no existe)
**Output:** `output/consolidados/CONSOLIDADO_DOCENTES_{anio}.xlsx`

```bash
python3 src/generador_consolidado_docentes.py --anio 2026
```

Columnas de salida: `rut`, `nombre`, `establecimiento`, `tipo_funcion`,
`modalidad`, `funcion_pie`, horas por fuente (PIE/SEP/General × Titular/A-Contrata
× Básica/Media), totales, estado 2026, verificación, columnas de gestión.

---

### `src/generador_consolidado_asistentes.py`

Genera el consolidado de asistentes de la educación.

**Input:** `data/establecimientos/**/*.xlsx` + `data/rurales_unidocente/**/*.xlsx`
**Hoja:** `5.Asistentes` (sin stride — 1 fila por persona, datos desde fila 8)
**Output:** `output/consolidados/CONSOLIDADO_ASISTENTES_{anio}.xlsx`

```bash
python3 src/generador_consolidado_asistentes.py --anio 2026
```

Columnas de salida: `rut`, `nombre`, `establecimiento`, `escalafon`, `funcion`,
horas por fuente (PIE/SEP/General × IND/PF × Básica/Media), totales,
`modalidad`, estado 2026, verificación, columnas de gestión.

Diferencias clave vs docentes: campo `escalafon` (TECNICO/ADMINISTRATIVO/
AUXILIAR/PROFESIONAL), nomenclatura IND./P/F (Indefinido/Plazo Fijo), columnas
de gestión buscadas en fila 6 del Excel.

---

### `src/utils_consolidado.py`

Módulo de utilidades compartidas entre los generadores de consolidados.
No se ejecuta directamente.

Funciones exportadas: `normalize_text`, `clean_rut`, `parse_number`, `safe_int`,
`is_vacancy`, `get_establecimiento`, `establecimiento_from_path`,
`calcular_modalidad`, `calcular_funcion_pie`.

---

## Generador de resoluciones (Python)

### `src/generar_resoluciones.py`

Genera resoluciones administrativas DOCX/PDF desde los consolidados Excel
y plantillas Word con `{{placeholders}}`.

```bash
# Dry-run (sin escribir nada)
python3 src/generar_resoluciones.py --dry-run

# Solo DOCX
python3 src/generar_resoluciones.py --pdf-backend none

# DOCX + PDF (requiere LibreOffice)
python3 src/generar_resoluciones.py

# Job específico con límite
python3 src/generar_resoluciones.py --job anexo_asistente --limit 10 --pdf-backend none

# Limpiar salidas previas
python3 src/generar_resoluciones.py --clean all --yes
```

**Ver referencia completa en [`docs/RESOLUCIONES.md`](RESOLUCIONES.md).**

---

## Scripts de utilidad (Python)

### `check_project.py`

Verifica la configuración completa: carpetas, config.json, dependencias Python
y de sistema (jq, rclone), Git.

```bash
python3 check_project.py
```

---

### `setup_project.py`

Crea la estructura de carpetas del proyecto desde cero (`data/`, `output/`,
`logs/`, `backups/`).

```bash
python3 setup_project.py
```

---

### `src/utils/backup_data.py`

Respaldo de `data/` con compresión ZIP y retención configurable.

```bash
python3 src/utils/backup_data.py
python3 src/utils/backup_data.py --compress
python3 src/utils/backup_data.py --keep-days 60
python3 src/utils/backup_data.py --list
```

---

## Filtros rclone (`src/filter-rules.txt`)

Define qué archivos se incluyen y excluyen en la sincronización:

**Incluye:** `.xlsx`, `.xls`, `.xlsm`, `.csv`, `.pdf`, `.docx`, `.txt`, `README.md`

**Excluye:**
- Temporales de Excel: `~$*.xlsx`, `.~lock.*`, `*.tmp`
- Sistema: `.DS_Store`, `Thumbs.db`, `__pycache__/`
- `CASOS ESPECIALES/` (se trabaja directo en Drive)
- Comprimidos: `.zip`, `.rar`, `.7z`

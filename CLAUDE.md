# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Proyecto

Sistema de automatización para gestión de dotación de los 75 establecimientos del SLEP Chinchorro. Procesa planillas Excel sincronizadas desde Google Drive y genera consolidados por categoría de personal (docentes, asistentes, jardines infantiles).

## Setup inicial

```bash
# 1. Entorno Python
python3 -m venv venv && source venv/bin/activate
pip install -r requirements.txt

# 2. Configuración
cp config.example.json config.json   # luego editar rutas en config.json

# 3. Crear estructura de carpetas
python3 setup_project.py

# 4. Verificar dependencias (rclone, jq, configuración)
bash src/utils/check_rclone_setup.sh
python3 check_project.py
```

## Comandos frecuentes

### Sincronización con Google Drive

```bash
# Menú interactivo (recomendado, incluye dry-run + confirmación)
bash src/utils/sync_drive_to_local.sh

# Por categoría directamente
bash src/utils/sync_drive_to_local.sh jardines
bash src/utils/sync_drive_to_local.sh establecimientos
bash src/utils/sync_drive_to_local.sh todo

# Prueba con un solo establecimiento (AMÉRICA_DOTACIÓN)
bash src/utils/prueba_sync.sh

# Sync automático sin confirmación (para cron/systemd)
bash src/utils/sync_drive_auto.sh
```

### Generación de consolidados

```bash
python3 src/generador_consolidado_docentes.py --anio 2026
# Output: output/consolidados/CONSOLIDADO_DOCENTES_2026.xlsx

python3 src/generador_consolidado_asistentes.py --anio 2026
# Output: output/consolidados/CONSOLIDADO_ASISTENTES_2026.xlsx

python3 src/generador_consolidado_jardines.py --anio 2026
# Output: output/consolidados/CONSOLIDADO_JARDINES_2026.xlsx
```

### Generación de resoluciones

```bash
# Ver qué se generaría (sin escribir nada)
python3 src/generar_resoluciones.py --dry-run

# Generar DOCX (sin PDF)
python3 src/generar_resoluciones.py --pdf-backend none

# Generar DOCX + PDF
python3 src/generar_resoluciones.py

# Job específico
python3 src/generar_resoluciones.py --job contrata_docente --pdf-backend none
python3 src/generar_resoluciones.py --job anexo_asistente --pdf-backend none

# Ver docs/RESOLUCIONES.md para referencia completa de opciones
```

### Backup de datos

```bash
python3 src/utils/backup_data.py
python3 src/utils/backup_data.py --compress
python3 src/utils/backup_data.py --list
```

## Arquitectura

### Flujo principal

```
Google Drive (gdrive_slep:)
    │  rclone sync (src/utils/sync_drive_to_local.sh)
    ▼
data/
├── establecimientos/     ← carpetas *_DOTACIÓN
├── jardines/             ← JARDINES INFANTILES SLEPCH
├── rurales_unidocente/   ← RURALES UNIDOCENTES
└── maestros/             ← ARCHIVOS MAESTROS
    │  scripts de consolidación (src/)
    ▼
output/consolidados/
```

### Configuración central (`config.json`)

Todos los scripts leen parámetros desde `config.json` (no versionado; usar `config.example.json` como base). Los scripts bash lo leen con `jq`; los Python con `json`. Secciones clave:
- `rutas`: rutas locales del proyecto
- `sync.remote_name`: nombre del remote rclone (`gdrive_slep`)
- `sync.mapeo`: mapeo lógico → rutas locales
- `validaciones`: reglas de validación (RUT, horas máx.)
- `categorias`: configuración por tipo de personal

### Mapeo Google Drive → local

| Carpeta en Drive              | Carpeta local                     |
|-------------------------------|-----------------------------------|
| `*_DOTACIÓN/`                 | `data/establecimientos/{nombre}/` |
| `JARDINES INFANTILES SLEPCH/` | `data/jardines/`                  |
| `RURALES UNIDOCENTES/`        | `data/rurales_unidocente/`        |
| `ARCHIVOS MAESTROS/`          | `data/maestros/`                  |
| `CASOS ESPECIALES/`           | *(excluido del sync)*             |

### Scripts bash — patrón estándar

```bash
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"
CONFIG="$PROJECT_ROOT/config.json"
# leer valores: jq -r '.sync.remote_name' "$CONFIG"
```

### Scripts Python — referencias de ruta

```python
PROJECT_ROOT = Path(__file__).resolve().parent.parent
# leer config: json.loads((PROJECT_ROOT / "config.json").read_text())
```

## Estado de implementación

| Componente | Script | Estado |
|---|---|---|
| Sync Google Drive | `src/utils/sync_drive_to_local.sh` | Completo |
| Interfaz TUI (`genres`) | `src/genres.py` | Funcional |
| Consolidado jardines | `src/generador_consolidado_jardines.py` | Completo |
| Consolidado docentes | `src/generador_consolidado_docentes.py` | Completo |
| Consolidado asistentes | `src/generador_consolidado_asistentes.py` | Completo |
| Resoluciones docentes | `src/generar_resoluciones.py` job `contrata_docente` | Completo |
| Resoluciones asistentes | `src/generar_resoluciones.py` job `anexo_asistente` | Completo |
| Módulo `validaciones.py` (RUT, horas) | — | Pendiente |

Ver `docs/CONSOLIDADOS.md` para lógica de los consolidados y `docs/RESOLUCIONES.md` para referencia del generador de resoluciones.

## Lo que NO se versiona

`data/`, `output/`, `backups/`, `logs/`, `config.json`, archivos `*.xlsx`. Solo se versionan los scripts, templates, documentación y `config.example.json`.

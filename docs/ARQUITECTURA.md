# Arquitectura del Proyecto - Dotación SLEP Chinchorro

## Visión General

Este proyecto automatiza la **gestión de dotación** de los establecimientos educacionales del SLEP Chinchorro. Permite sincronizar las planillas Excel desde Google Drive y generar archivos consolidados por categoría de personal.

---

## Estructura de Carpetas

```
dotacion-slep/
├── config.json                  # Configuración central (no versionado)
├── config.example.json          # Plantilla de configuración (versionado)
├── check_project.py             # Verifica configuración del proyecto
├── setup_project.py             # Inicializa estructura de carpetas
├── requirements.txt             # Dependencias Python
│
├── src/                         # Código fuente (versionado)
│   ├── generador_consolidado_jardines.py  # Consolida jardines infantiles
│   ├── filter-rules.txt         # Reglas de filtro para rclone
│   └── utils/
│       ├── sync_drive_to_local.sh     # Sync interactivo con dry-run
│       ├── sync_drive_auto.sh         # Sync automático (cron/systemd)
│       ├── sync_slep_interactivo.sh   # Menú completo de sincronización
│       ├── prueba_sync.sh             # Prueba con un establecimiento
│       ├── check_rclone_setup.sh      # Verifica rclone y dependencias
│       ├── sync-drive-slep.service    # Servicio systemd
│       ├── sync-drive-slep.timer      # Timer systemd
│       ├── backup_data.py             # Respaldo de datos
│       └── validaciones.py            # Módulo de validaciones (RUT, horas)
│
├── data/                        # Datos sincronizados desde Drive (NO versionado)
│   ├── establecimientos/        # Planillas por establecimiento (*_DOTACIÓN)
│   ├── jardines/                # Planillas jardines infantiles
│   ├── rurales_unidocente/      # Planillas rurales unidocentes
│   ├── maestros/                # Archivos maestros
│   ├── consolidados/            # Consolidados sueltos de raíz Drive
│   └── consolidados_gp/         # Consolidados generados por GP
│
├── output/                      # Archivos generados (NO versionado)
│   ├── consolidados/            # Consolidados generados por los scripts
│   └── resoluciones/            # Resoluciones generadas
│
├── templates/                   # Plantillas DOCX (versionado)
│   ├── ANEXO_FUNCIONARIOS_ANTIGUOS.docx
│   ├── REX_ASISTENTES_Formato 2026.docx
│   └── MAESTRO.xlsx
│
├── docs/                        # Documentación (versionado)
├── logs/                        # Logs de ejecución (NO versionado)
└── backups/                     # Respaldos de datos (NO versionado)
```

---

## Flujo de Trabajo

```
Google Drive (gdrive_slep:)
        │
        │  rclone sync (src/utils/sync_drive_to_local.sh)
        ▼
    data/
  ├── establecimientos/     ← carpetas *_DOTACIÓN
  ├── jardines/             ← JARDINES INFANTILES SLEPCH
  ├── rurales_unidocente/   ← RURALES UNIDOCENTES
  └── maestros/             ← ARCHIVOS MAESTROS
        │
        │  scripts de consolidación (src/)
        ▼
    output/consolidados/
  └── CONSOLIDADO_JARDINES_2026.xlsx   ← ya implementado
  └── CONSOLIDADO_DOCENTES_2026.xlsx   ← TODO
  └── CONSOLIDADO_ASISTENTES_2026.xlsx ← TODO
```

---

## Mapeo Drive → Local

| Carpeta en Google Drive       | Carpeta local                     |
|-------------------------------|-----------------------------------|
| `*_DOTACIÓN/`                 | `data/establecimientos/{nombre}/` |
| `RURALES UNIDOCENTES/`        | `data/rurales_unidocente/`        |
| `JARDINES INFANTILES SLEPCH/` | `data/jardines/`                  |
| `ARCHIVOS MAESTROS/`          | `data/maestros/`                  |
| `consolidados_gp/`            | `data/consolidados_gp/`           |
| `CONSOLIDADO*.xlsx` (raíz)    | `data/consolidados/`              |
| `CASOS ESPECIALES/`           | *(excluido, se trabaja en Drive)* |

---

## Configuración Central (`config.json`)

Todas las rutas y parámetros de sincronización se leen desde `config.json`. Los scripts bash lo leen con `jq` y los scripts Python con el módulo `json`.

Secciones relevantes:
- `rutas`: rutas locales del proyecto (data, output, logs)
- `sync.remote_name`: nombre del remote de rclone (`gdrive_slep`)
- `sync.mapeo`: mapeo de nombres lógicos a rutas locales
- `validaciones`: reglas de validación de datos
- `categorias`: configuración por tipo de personal

---

## Dependencias del Sistema

| Herramienta | Uso |
|-------------|-----|
| `rclone`    | Sincronización con Google Drive |
| `jq`        | Lectura de config.json en scripts bash |
| `python3`   | Scripts de consolidación |
| `openpyxl`  | Lectura y escritura de archivos Excel |
| `git`       | Control de versiones del código |

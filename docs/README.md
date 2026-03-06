# Automatización Dotación SLEP Chinchorro

Sistema de automatización para gestión de dotación de los 75 establecimientos
educacionales del Servicio Local de Educación Pública de Chinchorro.
Procesa planillas Excel sincronizadas desde Google Drive y genera consolidados
y resoluciones administrativas por categoría de personal.

**Autor:** Eduardo Farías Reyes — SLEP Chinchorro, Arica y Parinacota

---

## Inicio rápido

```bash
# 1. Entorno Python
python3 -m venv venv && source venv/bin/activate
pip install -r requirements.txt

# 2. Configuración
cp config.example.json config.json   # editar rutas

# 3. Crear carpetas
python3 setup_project.py

# 4. Verificar dependencias
bash src/utils/check_rclone_setup.sh
python3 check_project.py

# 5. Interfaz principal
python3 src/genres.py
```

---

## Flujo de trabajo

```
Google Drive (gdrive_slep:)
    │  rclone sync
    ▼
data/
├── establecimientos/     ← planillas *_DOTACIÓN por establecimiento
├── jardines/             ← JARDINES INFANTILES SLEPCH
├── rurales_unidocente/   ← RURALES UNIDOCENTES
└── maestros/             ← ARCHIVOS MAESTROS
    │  scripts de consolidación
    ▼
output/consolidados/
    CONSOLIDADO_DOCENTES_2026.xlsx
    CONSOLIDADO_ASISTENTES_2026.xlsx
    CONSOLIDADO_JARDINES_2026.xlsx
    │  generar_resoluciones.py
    ▼
output/resoluciones/contratos/
    {job}/{establecimiento}/docx/*.docx
    {job}/{establecimiento}/pdf/*.pdf
```

---

## Estado de implementación

| Componente | Script | Estado |
|---|---|---|
| Interfaz TUI (`genres`) | `src/genres.py` | Funcional |
| Sync Google Drive | `src/utils/sync_drive_to_local.sh` | Completo |
| Consolidado jardines | `src/generador_consolidado_jardines.py` | Completo |
| Consolidado docentes | `src/generador_consolidado_docentes.py` | Completo |
| Consolidado asistentes | `src/generador_consolidado_asistentes.py` | Completo |
| Resoluciones docentes | `src/generar_resoluciones.py` job `contrata_docente` | Completo |
| Resoluciones asistentes | `src/generar_resoluciones.py` job `anexo_asistente` | Completo |
| Backup de datos | `src/utils/backup_data.py` | Completo |
| Validaciones (RUT, horas) | `src/validaciones.py` | Pendiente |

---

## Estructura del proyecto

```
dotacion-slep/
├── src/                                   # Código fuente (versionado)
│   ├── genres.py                          # Interfaz TUI principal
│   ├── generador_consolidado_docentes.py
│   ├── generador_consolidado_asistentes.py
│   ├── generador_consolidado_jardines.py
│   ├── utils_consolidado.py               # Utilidades compartidas
│   ├── generar_resoluciones.py
│   └── utils/
│       ├── sync_drive_to_local.sh
│       ├── sync_drive_auto.sh
│       ├── prueba_sync.sh
│       ├── backup_data.py
│       ├── check_rclone_setup.sh
│       └── filter-rules.txt
│
├── templates/                             # Plantillas DOCX (versionado)
│   ├── contrata_docente.docx              # Job: contrata_docente
│   ├── anexo_asistente.docx              # Job: anexo_asistente
│   └── REX_ASISTENTES_Formato 2026.docx  # Plantilla original (referencia)
│
├── docs/                                  # Documentación (versionado)
│   ├── README.md                          # Este archivo
│   ├── SCRIPTS.md                         # Referencia de scripts
│   ├── CONSOLIDADOS.md                    # Lógica de consolidados
│   ├── RESOLUCIONES.md                    # Referencia generar_resoluciones.py
│   ├── ARQUITECTURA.md                    # Diseño del sistema
│   ├── GUIA_SINCRONIZACION_DRIVE.md       # Configuración rclone
│   └── genres_tui_SPECS.md                # Especificaciones TUI
│
├── data/                                  # Datos sincronizados (NO versionado)
│   ├── establecimientos/
│   ├── jardines/
│   ├── rurales_unidocente/
│   └── maestros/
│
├── output/                                # Archivos generados (NO versionado)
│   ├── consolidados/
│   └── resoluciones/
│
├── config.json                            # Configuración local (NO versionado)
├── config.example.json                    # Ejemplo de configuración (versionado)
└── requirements.txt
```

---

## Comandos frecuentes

### Sincronización

```bash
# Menú interactivo (con dry-run + confirmación)
bash src/utils/sync_drive_to_local.sh

# Categoría directa
bash src/utils/sync_drive_to_local.sh establecimientos
bash src/utils/sync_drive_to_local.sh todo

# Prueba con un establecimiento
bash src/utils/prueba_sync.sh
```

### Consolidados

```bash
python3 src/generador_consolidado_docentes.py --anio 2026
python3 src/generador_consolidado_asistentes.py --anio 2026
python3 src/generador_consolidado_jardines.py --anio 2026
```

### Resoluciones

```bash
# Ver cuántas filas se procesarían
python3 src/generar_resoluciones.py --dry-run

# Generar DOCX (sin PDF)
python3 src/generar_resoluciones.py --pdf-backend none

# Generar DOCX + PDF
python3 src/generar_resoluciones.py

# Solo un tipo
python3 src/generar_resoluciones.py --job contrata_docente
python3 src/generar_resoluciones.py --job anexo_asistente

# Ver referencia completa
# → docs/RESOLUCIONES.md
```

### Backup

```bash
python3 src/utils/backup_data.py
python3 src/utils/backup_data.py --compress
python3 src/utils/backup_data.py --list
```

---

## Seguridad y versionado

**NO se versiona:**  `data/`, `output/`, `backups/`, `logs/`, `config.json`, `*.xlsx`

**SÍ se versiona:** scripts, templates DOCX, documentación, `config.example.json`

Para verificar que no se estén commiteando datos sensibles:

```bash
git ls-files | grep -E '\.(xlsx|xls)$'  # debe estar vacío
```

---

## Documentación

| Documento | Contenido |
|-----------|-----------|
| [`SCRIPTS.md`](SCRIPTS.md) | Referencia de todos los scripts con uso y opciones |
| [`CONSOLIDADOS.md`](CONSOLIDADOS.md) | Lógica de negocio y estructura de los consolidados |
| [`RESOLUCIONES.md`](RESOLUCIONES.md) | Referencia completa de `generar_resoluciones.py` |
| [`ARQUITECTURA.md`](ARQUITECTURA.md) | Diseño del sistema, flujo y configuración |
| [`GUIA_SINCRONIZACION_DRIVE.md`](GUIA_SINCRONIZACION_DRIVE.md) | Configuración de rclone + Google Drive |
| [`genres_tui_SPECS.md`](genres_tui_SPECS.md) | Especificaciones de la interfaz TUI |

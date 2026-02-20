# Scripts del Proyecto - Referencia

## Scripts de Sincronización (Bash)

### `src/utils/sync_drive_to_local.sh`
Script principal de sincronización **interactiva con dry-run + confirmación**.

**Modos disponibles:**

| Argumento         | Qué sincroniza                                      | Destino local              |
|-------------------|-----------------------------------------------------|----------------------------|
| `establecimientos`| Carpetas `*_DOTACIÓN` (una por establecimiento)     | `data/establecimientos/`   |
| `rurales`         | `RURALES UNIDOCENTES/`                              | `data/rurales_unidocente/` |
| `jardines`        | `JARDINES INFANTILES SLEPCH/`                       | `data/jardines/`           |
| `todo`            | Los tres anteriores                                 | Según cada categoría       |
| *(sin argumento)* | Muestra menú interactivo                            | —                          |

**Uso:**
```bash
# Menú interactivo
bash src/utils/sync_drive_to_local.sh

# Directamente por argumento
bash src/utils/sync_drive_to_local.sh jardines
bash src/utils/sync_drive_to_local.sh establecimientos
bash src/utils/sync_drive_to_local.sh todo
```

**Comportamiento:**
1. Ejecuta dry-run mostrando qué archivos cambiarían
2. Pide confirmación antes de sincronizar
3. Usa `--use-server-modtime` para detectar cambios hechos desde Google Sheets
4. Usa `--track-renames` y `--delete-during` para mantener espejo exacto

---

### `src/utils/sync_slep_interactivo.sh`
Menú completo con 8 opciones, incluyendo consolidados de raíz y selección personalizada de carpetas.

**Uso:**
```bash
bash src/utils/sync_slep_interactivo.sh
```

---

### `src/utils/sync_drive_auto.sh`
Sincronización **automática sin confirmación**, diseñada para cron o systemd. Sincroniza establecimientos `_DOTACIÓN`, rurales y jardines.

**Uso:**
```bash
bash src/utils/sync_drive_auto.sh
```

---

### `src/utils/prueba_sync.sh`
Prueba la sincronización con **un solo establecimiento** (`AMÉRICA_DOTACIÓN` por defecto). Usa dry-run + confirmación. Útil para verificar la configuración antes de sincronizar todo.

**Uso:**
```bash
bash src/utils/prueba_sync.sh
```

---

### `src/utils/check_rclone_setup.sh`
Verifica que todas las dependencias y configuraciones estén en orden:
- rclone instalado y con remote configurado
- jq instalado
- config.json con sección `sync`
- Scripts ejecutables
- Archivo de filtros presente
- Carpeta de logs

**Uso:**
```bash
bash src/utils/check_rclone_setup.sh
```

---

### `src/utils/sync-drive-slep.service` / `.timer`
Servicio systemd para ejecutar `sync_drive_auto.sh` automáticamente según el timer configurado.

**Instalación:**
```bash
sudo cp src/utils/sync-drive-slep.service /etc/systemd/system/
sudo cp src/utils/sync-drive-slep.timer /etc/systemd/system/
sudo systemctl daemon-reload
sudo systemctl enable sync-drive-slep.timer
sudo systemctl start sync-drive-slep.timer
```

---

## Scripts de Consolidación (Python)

### `src/generador_consolidado_jardines.py`
Genera el archivo `CONSOLIDADO_JARDINES_{anio}.xlsx` a partir de los archivos sincronizados en `data/jardines/`.

**Input:** `data/jardines/*.xlsx`
**Output:** `output/consolidados/CONSOLIDADO_JARDINES_{anio}.xlsx`

**Estructura esperada en cada xlsx:**
- Hoja `2.Funcionarias`:
  - Fila 6: encabezado `total 2024` (columna de total horas)
  - Fila 7: encabezados `ingrese rut`, `nombre`, `escalafon`, `tipo de contrato`
  - Fila 8 en adelante: datos de cada funcionaria
- Hoja `docentes24` *(opcional)*: lookup de respaldo para completar datos faltantes por RUT

**Columnas del consolidado de salida:**

| Columna          | Origen                                      |
|------------------|---------------------------------------------|
| `rut`            | Hoja `2.Funcionarias`, columna `ingrese rut`|
| `nombre`         | Hoja `2.Funcionarias` o lookup `docentes24` |
| `escalafon`      | Hoja `2.Funcionarias` o lookup `docentes24` |
| `tipo_de_contrato`| Hoja `2.Funcionarias` o lookup `docentes24`|
| `total_horas`    | Columna `total 2024` (fila 6)               |
| `establecimiento`| Nombre del archivo xlsx (stem)              |

**Filtros aplicados:**
- Excluye filas sin RUT
- Excluye filas con `total_horas <= 0`
- Completa campos vacíos/inválidos con datos de `docentes24`

**Uso:**
```bash
python3 src/generador_consolidado_jardines.py --anio 2026
```

---

## Scripts de Utilidad (Python)

### `check_project.py`
Verifica la configuración completa del proyecto: carpetas, archivos, config.json, dependencias Python y de sistema (jq, rclone), Git.

```bash
python3 check_project.py
```

### `setup_project.py`
Crea la estructura de carpetas del proyecto desde cero.

```bash
python3 setup_project.py
```

### `src/utils/backup_data.py`
Respaldo de la carpeta `data/` con soporte de compresión y retención configurable.

```bash
python3 src/utils/backup_data.py
python3 src/utils/backup_data.py --compress
python3 src/utils/backup_data.py --list
```

---

## Filtros rclone (`src/filter-rules.txt`)

Define qué archivos se incluyen y excluyen en la sincronización:

**Incluye:** `.xlsx`, `.xls`, `.xlsm`, `.csv`, `.pdf`, `.docx`, `.txt`, `README.md`

**Excluye:**
- Archivos temporales de Excel: `~$*.xlsx`, `.~lock.*`, `*.tmp`
- Archivos de sistema: `.DS_Store`, `Thumbs.db`, `__pycache__/`
- Carpeta `CASOS ESPECIALES/` (se trabaja directo en Drive)
- Archivos comprimidos: `.zip`, `.rar`, `.7z`

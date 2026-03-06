# GENRES - Especificaciones TUI

**Generador de Resoluciones y Consolidados SLEP Chinchorro**

Aplicativo de terminal unificado que integra todas las funciones del proyecto
en una sola interfaz: sincronización con Drive, consolidados y generación de resoluciones.

## 1. Nombre y entry point

- **Comando:** `genres`
- **Archivo:** `src/genres.py`
- **Instalación:** symlink o alias en PATH, o ejecutable via `python3 src/genres.py`
- **Alternativa:** entry point en `pyproject.toml` cuando se empaquete el proyecto

## 2. Modo dual: subcomandos + menú interactivo

### 2.1 Menú interactivo (sin argumentos)

```
$ genres

  GENRES - Gestión Dotación SLEP Chinchorro
  ──────────────────────────────────────────

  1. Sincronizar desde Google Drive
  2. Consolidado de docentes
  3. Consolidado de jardines
  4. Generar resoluciones docentes
  5. Backup de datos
  6. Verificar proyecto
  0. Salir

  Seleccione una opción [0-6]:
```

Cada opción solicita los parámetros necesarios de forma interactiva
(ej: año, categoría de sync, flags de resoluciones).

### 2.2 Subcomandos (uso directo / scriptable)

```
genres sync [CATEGORIA]
genres consolidar docentes [--anio ANIO]
genres consolidar jardines [--anio ANIO]
genres resoluciones [OPTIONS]
genres backup [OPTIONS]
genres check
```

## 3. Detalle de subcomandos

### 3.1 `genres sync [CATEGORIA]`

Sincroniza datos desde Google Drive usando rclone.

| Argumento   | Tipo     | Default     | Descripción                                      |
|-------------|----------|-------------|--------------------------------------------------|
| `CATEGORIA` | opcional | interactivo | `establecimientos`, `rurales`, `jardines`, `todo` |
| `--auto`    | flag     | false       | Sin confirmación (usa `sync_drive_auto.sh`)       |
| `--dry-run` | flag     | false       | Solo muestra qué se sincronizaría                 |

**Backend:**
- Con `--auto`: ejecuta `src/utils/sync_drive_auto.sh` como subprocess
- Sin `--auto`: ejecuta `src/utils/sync_drive_to_local.sh CATEGORIA` (pasa TTY)
- Captura stdout/stderr y muestra progreso en la TUI

### 3.2 `genres consolidar docentes`

Genera el consolidado de docentes (equipo directivo + docentes + parvularia).

| Argumento        | Tipo     | Default | Descripción                           |
|------------------|----------|---------|---------------------------------------|
| `--anio`         | int      | 2026    | Año del consolidado                   |
| `--project-root` | path     | auto    | Raíz del proyecto                     |

**Backend:** importa `build_consolidado()` de `generador_consolidado_docentes.py`.

**Output:** `output/consolidados/CONSOLIDADO_DOCENTES_{anio}.xlsx`

### 3.3 `genres consolidar jardines`

Genera el consolidado de jardines infantiles.

| Argumento        | Tipo     | Default | Descripción                           |
|------------------|----------|---------|---------------------------------------|
| `--anio`         | int      | 2026    | Año del consolidado                   |
| `--project-root` | path     | auto    | Raíz del proyecto                     |

**Backend:** importa `build_consolidado()` de `generador_consolidado_jardines.py`.

**Output:** `output/consolidados/CONSOLIDADO_JARDINES_{anio}.xlsx`

### 3.4 `genres resoluciones [OPTIONS]`

Genera resoluciones DOCX/PDF desde el consolidado + plantilla.

| Argumento         | Tipo     | Default      | Descripción                                |
|-------------------|----------|--------------|--------------------------------------------|
| `--job`           | str      | todos        | ID de job específico (repetible)           |
| `--dry-run`       | flag     | false        | Solo lista salidas, no genera archivos     |
| `--limit`         | int      | sin límite   | Máximo N filas por job                     |
| `--start-row`     | int      | inicio       | Fila inicial en el Excel                   |
| `--end-row`       | int      | fin          | Fila final en el Excel                     |
| `--skip-existing` | flag     | false        | Omite si el PDF destino ya existe          |
| `--keep-docx`     | flag     | false        | Mantiene DOCX generado                     |
| `--pdf-backend`   | choice   | libreoffice  | `libreoffice`, `pandoc`, `none`            |
| `--clean`         | choice   | -            | `pdf`, `docx`, `all`, `logs` (con `--yes`) |
| `--yes`           | flag     | false        | Confirma operaciones destructivas          |

**Backend:** importa `main()` de `generar_resoluciones.py`.

**Output:** `output/resoluciones/contratos/{docx,pdf}/{job}/{establecimiento}/`

### 3.5 `genres backup [OPTIONS]`

Realiza backup de los datos del proyecto.

| Argumento      | Tipo  | Default | Descripción                     |
|----------------|-------|---------|---------------------------------|
| `--compress`   | flag  | false   | Comprime como ZIP               |
| `--keep-days`  | int   | 30      | Días de retención               |
| `--list`       | flag  | false   | Lista backups existentes        |

**Backend:** ejecuta `src/utils/backup_data.py` como subprocess.

### 3.6 `genres check`

Verifica la configuración del proyecto y dependencias.

Sin argumentos. Ejecuta secuencialmente:
1. `src/utils/check_project.py` (estructura, config, dependencias Python)
2. `src/utils/check_rclone_setup.sh` (rclone, remote, conectividad)

## 4. Dependencias

Solo librerías ya presentes en `requirements.txt`:

| Librería   | Uso                                          |
|------------|----------------------------------------------|
| `click`    | CLI framework, subcomandos, grupos, opciones |
| `colorama` | Colores cross-platform en terminal           |

No se agregan dependencias nuevas.

## 5. Arquitectura del código

```
src/genres.py
├── cli()                          # grupo principal click
│   ├── sync()                     # subcomando sync
│   ├── consolidar()               # grupo "consolidar"
│   │   ├── docentes()             # consolidar docentes
│   │   └── jardines()             # consolidar jardines
│   ├── resoluciones()             # subcomando resoluciones
│   ├── backup()                   # subcomando backup
│   ├── check()                    # subcomando check
│   └── menu_interactivo()         # invocado cuando no hay subcomando
│
├── _run_subprocess()              # helper para ejecutar scripts externos
├── _print_header()                # banner del menú
├── _print_success() / _error()    # output con colores
└── _get_project_root()            # detecta raíz del proyecto
```

### 5.1 Patrón de integración

Los scripts Python se integran de dos formas según conveniencia:

- **Import directo** (consolidados): permite capturar output y manejar errores
  ```python
  from generador_consolidado_docentes import build_consolidado
  out = build_consolidado(project_root, anio)
  ```

- **Subprocess** (bash scripts, backup): necesario para scripts shell o que
  requieren TTY
  ```python
  subprocess.run(["bash", "src/utils/sync_drive_to_local.sh", "todo"])
  ```

### 5.2 Manejo de output

- stdout de los scripts se muestra en tiempo real (no se captura en buffer)
- Errores se muestran en rojo con `colorama`
- Al finalizar cada operación se muestra un resumen con el path de salida

## 6. Menú interactivo: flujo detallado

### 6.1 Opción 1 - Sincronizar

```
  Sincronizar desde Google Drive
  ──────────────────────────────
  1. Establecimientos
  2. Rurales unidocente
  3. Jardines
  4. Todo
  0. Volver

  Seleccione [0-4]:
```

### 6.2 Opciones 2 y 3 - Consolidados

```
  Consolidado de docentes
  ───────────────────────
  Año [2026]:
  Generando...

  ✓ 1653 registros consolidados
  ✓ Archivo: output/consolidados/CONSOLIDADO_DOCENTES_2026.xlsx
```

### 6.3 Opción 4 - Resoluciones

```
  Generar resoluciones
  ────────────────────
  1. Dry-run (vista previa)
  2. Generar solo DOCX
  3. Generar DOCX + PDF
  4. Limpiar salidas anteriores
  0. Volver

  Seleccione [0-4]:
```

Según la opción, solicita parámetros adicionales (límite de filas, job, etc.).

## 7. Instalación como comando

### 7.1 Alias (inmediato)

```bash
# En ~/.bashrc o ~/.zshrc
alias genres='python3 /home/efarias/proyectos/dotacion-slep/src/genres.py'
```

### 7.2 Symlink

```bash
chmod +x src/genres.py
ln -s "$(pwd)/src/genres.py" ~/.local/bin/genres
```

### 7.3 pyproject.toml (futuro)

```toml
[project.scripts]
genres = "src.genres:cli"
```

## 8. Consideraciones

### 8.1 Año por defecto

El año por defecto para consolidados y resoluciones se lee de `config.json`
si se agrega un campo `anio_actual`, o se calcula como el año actual si es
enero-febrero, año actual + 1 si es marzo-diciembre (lógica de año escolar).

### 8.2 Validación previa

Antes de ejecutar cualquier operación, `genres` verifica:
- Existencia de `config.json`
- Existencia de carpetas de datos necesarias
- Para resoluciones: que exista el consolidado de docentes

Si falta algo, muestra un mensaje claro con la acción correctiva.

### 8.3 Logging

Todas las operaciones se loguean en `logs/genres.log` con timestamp,
operación ejecutada y resultado (éxito/error). Esto complementa los
logs individuales de cada script.

### 8.4 Compatibilidad

- Python 3.9+
- Linux (probado en Ubuntu/Debian)
- Terminal con soporte ANSI (cualquier terminal moderna)
- Sin dependencia de ncurses ni librerías TUI pesadas

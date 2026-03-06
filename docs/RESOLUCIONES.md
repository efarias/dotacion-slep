# Generador de Resoluciones — Referencia completa

Genera resoluciones administrativas en DOCX y PDF a partir de los consolidados
Excel y plantillas Word con `{{placeholders}}`.

**Script:** `src/generar_resoluciones.py`

---

## Uso básico

```bash
# Dry-run: lista lo que se generaría sin escribir nada
python3 src/generar_resoluciones.py --dry-run

# Generar solo DOCX (sin conversión PDF)
python3 src/generar_resoluciones.py --pdf-backend none

# Generar DOCX + PDF con LibreOffice
python3 src/generar_resoluciones.py

# Solo un job específico
python3 src/generar_resoluciones.py --job contrata_docente --pdf-backend none

# Limitar a las primeras 10 filas (prueba)
python3 src/generar_resoluciones.py --job anexo_asistente --limit 10 --pdf-backend none
```

---

## Opciones CLI

| Opción | Tipo | Default | Descripción |
|--------|------|---------|-------------|
| `--config PATH` | path | auto | Ruta a `config.json`. Si se omite, busca en raíz del proyecto. |
| `--job ID` | str (repetible) | todos | ID de job a ejecutar. Repetir para múltiples: `--job A --job B`. |
| `--dry-run` | flag | false | Valida y lista salidas sin escribir ningún archivo. |
| `--limit N` | int | sin límite | Procesa máximo N filas por job (útil para pruebas). |
| `--start-row N` | int | inicio | Fila inicial a procesar (1-based, numeración del Excel). |
| `--end-row N` | int | fin | Fila final a procesar (1-based, inclusiva). |
| `--skip-existing` | flag | false | Si el PDF destino ya existe, omite esa fila sin regenerar. |
| `--keep-docx` | flag | false | Mantiene el DOCX después de generar el PDF. Por defecto se borra. |
| `--pdf-backend` | choice | `libreoffice` | Motor de conversión: `libreoffice`, `pandoc` o `none` (solo DOCX). |
| `--clean MODO` | choice | — | Limpia salidas. Ver sección [Limpieza](#limpieza). Requiere `--yes`. |
| `--yes` | flag | false | Confirma operaciones destructivas (`--clean`). |

---

## Jobs configurados

Los jobs se definen en `config.json` bajo la clave `resoluciones.jobs`.
Cada job vincula un Excel consolidado con una plantilla DOCX.

### Jobs actuales

| ID | Excel de entrada | Plantilla | Descripción |
|----|-----------------|-----------|-------------|
| `contrata_docente` | `CONSOLIDADO_DOCENTES_2026.xlsx` | `contrata_docente.docx` | Contrato a contrata para docentes |
| `resoluciones_asistentes` | `CONSOLIDADO_ASISTENTES_2026.xlsx` | `resolucion_asistente.docx` | Resolución de contrato para asistentes |
| `anexos_asistentes` | `CONSOLIDADO_ASISTENTES_2026.xlsx` | `anexo_asistente.docx` | Anexo al contrato para asistentes (funcionarios antiguos) |

### Estructura de un job en config.json

```json
{
  "resoluciones": {
    "jobs": [
      {
        "id": "contrata_docente",
        "excel_path": "./output/consolidados/CONSOLIDADO_DOCENTES_2026.xlsx",
        "sheet_name": "consolidado_docentes",
        "template_path": "./templates/contrata_docente.docx",
        "filename_fields": ["rut", "nombre"],
        "min_required_fields": ["rut", "nombre"]
      }
    ]
  }
}
```

| Campo | Descripción |
|-------|-------------|
| `id` | Identificador único del job (usado en `--job`, carpetas de salida y reportes). |
| `excel_path` | Ruta al consolidado Excel de entrada (relativa a raíz del proyecto). |
| `sheet_name` | Nombre de la hoja dentro del Excel. |
| `template_path` | Ruta a la plantilla DOCX con `{{placeholders}}`. |
| `filename_fields` | Columnas que forman el nombre del archivo de salida (guiones bajos, slug). |
| `min_required_fields` | Filas sin estos campos se saltean silenciosamente. |

---

## Plantillas DOCX

Las plantillas usan la sintaxis `{{nombre_campo}}` donde `nombre_campo` debe
coincidir exactamente con una columna del consolidado Excel.

```
APRUÉBASE, el contrato celebrado con Don(a) {{nombre}},
RUN N°{{rut}}, quien cumplirá funciones en {{establecimiento}};
```

**Notas importantes:**
- Word fragmenta el texto en múltiples *runs* XML internamente. El script
  normaliza automáticamente los placeholders fragmentados antes de reemplazar.
- Los placeholders pueden estar en celdas de tabla o en párrafos de texto libre.
- Los nombres de campo son sensibles a mayúsculas/minúsculas y espacios.

### Plantillas disponibles

| Archivo | Job | Placeholders |
|---------|-----|-------------|
| `templates/contrata_docente.docx` | `contrata_docente` | `{{establecimiento}}`, `{{nombre}}`, `{{rut}}`, `{{tipo_funcion}}`, `{{modalidad}}`, `{{general_ac_basica}}`, `{{general_ac_media}}`, `{{pie_ac_basica}}`, `{{pie_ac_media}}`, `{{sep_ac_basica}}`, `{{sep_ac_media}}`, `{{funcion_pie}}`, `{{total_a_contrata}}` |
| `templates/resolucion_asistente.docx` | `resoluciones_asistentes` | `{{nombre}}`, `{{rut}}`, `{{establecimiento}}`, `{{escalafon}}` |
| `templates/anexo_asistente.docx` | `anexos_asistentes` | `{{nombre}}` (×2), `{{rut}}` (×2), `{{establecimiento}}`, `{{escalafon}}`, `{{total_horas}}`, `{{tipo_subvencion}}` |

**Campo computado `{{tipo_subvencion}}`** (job `anexos_asistentes`):

No es una columna del Excel; se calcula en tiempo de generación desde las columnas de horas del consolidado de asistentes:

| Condición | Valor generado |
|-----------|---------------|
| Sum(pie_ind_basica + pie_pf_basica + ...) es el mayor | `Subvención PIE` |
| Sum(sep_ind_basica + sep_pf_basica + ...) es el mayor | `Subvención SEP` |
| Sum(general_ind_basica + general_pf_basica + ...) es el mayor | `Subvención Normal` |

En caso de empate: PIE > SEP > General.

---

## Lógica de filtrado de filas

Por cada fila del Excel, el script decide si genera resolución o la salta:

| Condición | Resultado |
|-----------|-----------|
| Falta algún campo en `min_required_fields` | `SKIP` — fila incompleta |
| `verificacion == "Termino de Contrata"` | `SKIP_TERMINO` — no se genera resolución |
| `total_a_contrata <= 0` *(solo job docentes)* | `SKIP` — sin horas a contrata |
| PDF ya existe y se usó `--skip-existing` | `SKIP_EXISTING` |
| Todo OK | Se genera DOCX (y PDF si corresponde) |

---

## Lógica especial de campos de horas (job docentes)

El job `contrata_docente` aplica transformaciones adicionales sobre los campos
de horas antes de insertar los valores en la plantilla:

### Ceros como celda vacía

Los campos de horas con valor `0` se insertan como cadena vacía en la plantilla:

```
general_ac_basica, general_ac_media,
pie_ac_basica, pie_ac_media,
sep_ac_basica, sep_ac_media
```

Esto hace que la celda quede limpia en lugar de mostrar un `0`.

### Sufijo condicional "hrs. Básica / hrs. Media"

Cuando un campo de horas es mayor que cero, el script agrega automáticamente
el sufijo correspondiente:

| Campo | Sufijo añadido |
|-------|----------------|
| `general_ac_basica` | `hrs. Básica` |
| `general_ac_media` | `hrs. Media` |
| `pie_ac_basica` | `hrs. Básica` |
| `pie_ac_media` | `hrs. Media` |
| `sep_ac_basica` | `hrs. Básica` |
| `sep_ac_media` | `hrs. Media` |

### Ocultamiento de filas con ambos valores en cero

Si un par de campos básica/media es `(0, 0)`, el párrafo XML completo que
contiene ese par se elimina del DOCX generado:

| Par | Se elimina si ambos son 0 |
|-----|--------------------------|
| `general_ac_basica` + `general_ac_media` | Fila "A contrata Subv. Normal" |
| `pie_ac_basica` + `pie_ac_media` | Fila "Subvención PIE" |
| `sep_ac_basica` + `sep_ac_media` | Fila "Subvención SEP" |

---

## Estructura de salida

```
output/resoluciones/contratos/
└── {job_id}/
    └── {establecimiento}/
        ├── docx/
        │   └── {rut}_{nombre}.docx
        └── pdf/
            └── {rut}_{nombre}.pdf
```

Ejemplo real:
```
output/resoluciones/contratos/
├── contrata_docente/
│   ├── escuela_america/
│   │   ├── docx/
│   │   │   └── 12345678-9_perez_gonzalez_juan.docx
│   │   └── pdf/
│   │       └── 12345678-9_perez_gonzalez_juan.pdf
│   └── liceo_atacama/
│       └── ...
└── anexo_asistente/
    └── escuela_america/
        └── ...
```

---

## Reporte de ejecución

Cada ejecución genera un CSV en `logs/resumen_{timestamp}.csv` con el
resultado de cada fila procesada.

**Columnas del CSV:**

| Columna | Descripción |
|---------|-------------|
| `job` | ID del job |
| `excel` | Ruta al Excel de entrada |
| `sheet` | Nombre de la hoja |
| `row` | Número de fila en el Excel (1-based) |
| `rut` | RUT del funcionario |
| `nombre` | Nombre completo |
| `docx` | Ruta al DOCX generado |
| `pdf` | Ruta al PDF generado (vacío si solo DOCX) |
| `status` | Ver tabla de estados |
| `error` | Mensaje de error (solo cuando status = ERROR) |

**Estados posibles:**

| Status | Significado |
|--------|-------------|
| `OK` | Resolución generada correctamente |
| `DRY_RUN` | Fila elegible (no se generó por `--dry-run`) |
| `ERROR` | Fallo al generar — ver columna `error` |
| `SKIP_EXISTING` | PDF ya existía y se usó `--skip-existing` |
| `SKIP_TERMINO` | `verificacion == "Termino de Contrata"` |

Al final de cada ejecución se imprime un resumen:
```
Resumen: OK=142, SKIP_TERMINO=8, ERROR=0
```

---

## Limpieza de salidas

```bash
# Ver qué se borraría sin borrar nada
python3 src/generar_resoluciones.py --clean all

# Borrar todo el directorio de contratos
python3 src/generar_resoluciones.py --clean all --yes

# Borrar solo los DOCX de un job específico
python3 src/generar_resoluciones.py --clean docx --job contrata_docente --yes

# Borrar solo los PDF
python3 src/generar_resoluciones.py --clean pdf --yes

# Borrar logs de ejecución
python3 src/generar_resoluciones.py --clean logs --yes
```

| Modo | Qué borra |
|------|-----------|
| `all` | `output/resoluciones/contratos/` completo (o solo el job si se usa `--job`) |
| `docx` | Carpetas `docx/` dentro de cada job |
| `pdf` | Carpetas `pdf/` dentro de cada job |
| `logs` | Directorio `logs/` |

> **Nota de seguridad:** el borrado solo opera dentro de `output/resoluciones/contratos/`
> y `logs/`. No puede borrar nada fuera de esas rutas aunque se especifique
> `--yes`.

---

## Conversión a PDF

### LibreOffice (default)

Requiere LibreOffice instalado. Funciona en headless sin entorno gráfico.

```bash
# Verificar instalación
libreoffice --version

# Instalar en Ubuntu/Debian
sudo apt install libreoffice
```

### Pandoc

```bash
# Verificar instalación
pandoc --version

# Usar pandoc como backend
python3 src/generar_resoluciones.py --pdf-backend pandoc
```

### Solo DOCX (sin PDF)

```bash
python3 src/generar_resoluciones.py --pdf-backend none
```

---

## Ejemplos de flujo completo

```bash
# 1. Generar el consolidado primero
python3 src/generador_consolidado_docentes.py --anio 2026

# 2. Verificar cuántas filas elegibles hay
python3 src/generar_resoluciones.py --job contrata_docente --dry-run

# 3. Generar DOCX para revisar antes de PDF
python3 src/generar_resoluciones.py --job contrata_docente --pdf-backend none --limit 5

# 4. Generar todo si está OK
python3 src/generar_resoluciones.py --job contrata_docente

# 5. Si algo falla, regenerar solo lo que faltó
python3 src/generar_resoluciones.py --job contrata_docente --skip-existing

# 6. Limpiar y regenerar desde cero
python3 src/generar_resoluciones.py --clean all --job contrata_docente --yes
python3 src/generar_resoluciones.py --job contrata_docente
```

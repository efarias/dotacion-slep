# Consolidados de Dotación - Estado y Lógica

## Estado Actual

| Consolidado              | Script                                          | Estado        |
|--------------------------|-------------------------------------------------|---------------|
| Jardines Infantiles      | `src/generador_consolidado_jardines.py`         | ✓ Implementado |
| Docentes (establecimientos) | `src/generador_consolidado_docentes.py`      | ✓ Implementado |
| Asistentes de la Educación  | `src/generador_consolidado_asistentes.py`    | ✓ Implementado |

---

## Consolidado de Jardines Infantiles

**Funcionando.** Ver `src/generador_consolidado_jardines.py`.

```bash
python3 src/generador_consolidado_jardines.py --anio 2026
# Output: output/consolidados/CONSOLIDADO_JARDINES_2026.xlsx
```

---

## TODO: Consolidado de Docentes (Establecimientos)

### Fuente de datos
Archivos en `data/establecimientos/{NOMBRE_DOTACIÓN}/`, uno por establecimiento.

### Estructura de cada planilla de dotación
Cada archivo Excel de establecimiento tiene (a verificar contra planillas reales):
- **Campo de horas asignadas:** columna `CU` — `"TOTAL horas 2025"`
- **Campo de estado del cargo:** columna `DC` — `"ESTADO AÑO 2026"`
  - Valores: `"Se Mantiene en EE"` / `"No se Mantiene en EE"`
- **Campo de verificación:** columna `DD` — `"VERIFICACIÓN"`
  - Valores: `"Termino de Contrata"` / *(otros por definir)*

### Lógica de negocio definida

#### Regla 1: Cargo que no se mantiene
Si `ESTADO AÑO 2026 = "No se Mantiene en EE"`:
- El cargo no se designa a un nuevo docente
- El establecimiento pierde esas horas

#### Regla 2: Término de contrato
Si `VERIFICACIÓN = "Termino de Contrata"`:
- El funcionario actual procede a **supresión de horas**
- El cargo queda vacante (no se reasigna)

#### Regla 3: Cargo que se mantiene
Si `ESTADO AÑO 2026 = "Se Mantiene en EE"` y `VERIFICACIÓN ≠ "Termino de Contrata"`:
- El funcionario continúa en el cargo
- Las horas se mantienen para el año siguiente

### Esquema de consolidado esperado

```
rut | nombre | escalafon | tipo_contrato | total_horas_2025 | estado_2026 | verificacion | establecimiento
```

> **Nota:** La lógica exacta se irá refinando a medida que se analicen las planillas reales.
> Documentar aquí los hallazgos al inspeccionar los Excel.

---

## Consolidado de Asistentes de la Educación

**Funcionando.** Ver `src/generador_consolidado_asistentes.py`.

```bash
python3 src/generador_consolidado_asistentes.py --anio 2026
# Output: output/consolidados/CONSOLIDADO_ASISTENTES_2026.xlsx
```

### Fuente de datos

Mismos archivos que docentes: `data/establecimientos/{NOMBRE_DOTACIÓN}/`.

### Estructura de la hoja `5.Asistentes`

- **Fila 5:** encabezados de sección (HORAS E. BÁSICA 2026, HORAS E. MEDIA 2026)
- **Fila 6:** subsecciones (PIE, SEP, GENERAL) + columnas de gestión
- **Fila 7:** subcolumnas (IND. = Indefinido, P/F = Plazo Fijo)
- **Fila 8+:** datos, **una fila por persona** (sin stride)

### Columnas de identificación

| Columna | Campo | Notas |
|---------|-------|-------|
| B | RUT | mismo que docentes |
| C | Nombre | mismo que docentes |
| D | **Escalafón** | TECNICO, ADMINISTRATIVO, AUXILIAR, PROFESIONAL — campo exclusivo asistentes |
| E | Función | cargo específico |

### Columnas de horas 2026

Inicio dinámico (detección en fila 5). Estructura fija a partir de esa columna:

| Offset | Campo | Descripción |
|--------|-------|-------------|
| 0 | pie_ind_basica | PIE Indefinido Básica |
| 1 | pie_pf_basica | PIE Plazo Fijo Básica |
| 2 | sep_ind_basica | SEP Indefinido Básica |
| 3 | sep_pf_basica | SEP Plazo Fijo Básica |
| 4 | general_ind_basica | General Indefinido Básica |
| 5 | general_pf_basica | General Plazo Fijo Básica |
| 6–11 | (misma estructura para Media) | |
| 12 | total_horas | TOTAL horas 2026 |

### Diferencias clave vs docentes

- **Sin stride:** 1 fila por persona (docentes usa 10 filas/persona)
- **Nomenclatura:** IND./P/F en vez de Titular/A Contrata
- **Campo nuevo:** escalafón (col D)
- **Gestión en fila 6** (no fila 8 como docentes)
- **"REUBICACIÓN"** en vez de "DESTINACION" (misma clave de salida: `establecimiento_destinacion`)

---

## Notas para Desarrollo Futuro

- Al analizar las planillas de establecimientos, documentar aquí los nombres exactos
  de columnas, hojas y rangos encontrados.
- La lógica de "supresión de horas" puede requerir generar un listado separado
  de funcionarios afectados, no solo un consolidado de cargos activos.
- Considerar si los consolidados de docentes y asistentes deben ser archivos
  separados o pestañas distintas en un mismo archivo.

# Consolidados de Dotación - Estado y Lógica

## Estado Actual

| Consolidado              | Script                                      | Estado        |
|--------------------------|---------------------------------------------|---------------|
| Jardines Infantiles      | `src/generador_consolidado_jardines.py`     | ✓ Implementado |
| Docentes (establecimientos) | —                                        | TODO          |
| Asistentes de la Educación  | —                                        | TODO          |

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

## TODO: Consolidado de Asistentes de la Educación

La estructura y lógica de los asistentes está por definir. Probablemente comparte
la misma planilla que los docentes en una hoja diferente, o tiene un archivo separado.

> **Pendiente:** Inspeccionar un Excel de establecimiento real para determinar
> en qué hoja están los asistentes y qué campos aplican.

---

## Notas para Desarrollo Futuro

- Al analizar las planillas de establecimientos, documentar aquí los nombres exactos
  de columnas, hojas y rangos encontrados.
- La lógica de "supresión de horas" puede requerir generar un listado separado
  de funcionarios afectados, no solo un consolidado de cargos activos.
- Considerar si los consolidados de docentes y asistentes deben ser archivos
  separados o pestañas distintas en un mismo archivo.

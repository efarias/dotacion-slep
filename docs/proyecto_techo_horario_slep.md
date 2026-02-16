# Proyecto: Automatización Techo Horario SLEP Chinchorro

**Responsable:** Eduardo Farías Reyes  
**Unidad Solicitante:** Unidad de Apoyo Técnico Pedagógico (UATP)  
**Fecha Inicio:** Febrero 2026  
**Estado:** En Desarrollo

---

## 📋 Descripción del Proyecto

Automatización del proceso de cálculo y consolidación del techo horario (hourly ceiling) para los 75 establecimientos educacionales del SLEP Chinchorro. El proyecto utiliza scripts Python desarrollados con asistencia de agentes de IA (Claude Code, Codex) para procesar planillas Excel individuales por establecimiento y generar consolidados por categoría de funcionarios, además de las resoluciones administrativas correspondientes (contratos/despidos).

---

## 🎯 Objetivos del Proyecto

### Objetivo General
Desarrollar un sistema automatizado de procesamiento de planillas Excel del techo horario que genere:
- Consolidados por categoría de funcionarios
- Resoluciones administrativas (contratos y despidos) automatizadas
- Reducción de tiempo y errores en el proceso manual

### Objetivos Específicos

1. **Consolidación Docentes** ✅ 
   - Status: Completado
   - Script Python funcional para consolidar planillas de docentes
   - Generación automática de resoluciones

2. **Consolidación Asistentes de la Educación** 🔄
   - Status: Pendiente
   - Desarrollar script para procesamiento y consolidación
   - Implementar generación de resoluciones

3. **Consolidación Personal JUNJI** 🔄
   - Status: 75% Completado
   - Incluye: Educadoras encargadas de jardín, educadoras parvularias, técnicos parvularia
   - Completar script y validación de datos

---

## 📊 Estado Actual del Proyecto

| Categoría | Progreso | Script Python | Consolidado | Resoluciones |
|-----------|----------|---------------|-------------|--------------|
| Docentes | 100% | ✅ | ✅ | ✅ |
| Asistentes Educación | 0% | ❌ | ❌ | ❌ |
| Personal JUNJI | 75% | 🔄 | 🔄 | 🔄 |

---

## 🔧 Stack Tecnológico

- **Lenguaje:** Python 3.x
- **Librerías principales:**
  - `pandas`: Procesamiento de datos Excel
  - `openpyxl`: Manipulación de archivos Excel
  - `python-docx` / `reportlab`: Generación de documentos (resoluciones)
- **Asistentes de IA:**
  - Claude Code (desarrollo de scripts)
  - Codex (automatización de procesos)
- **Gestión:** Obsidian + Git

---

## 📝 Desglose de Tareas

### 🎯 Fase 1: Consolidación Asistentes de la Educación

#### Tarea 1.1: Análisis de Estructura de Planillas
- [ ] Revisar formato de planillas Excel de asistentes de educación
- [ ] Identificar columnas clave: RUT, nombre, horas contrato, especialidad, establecimiento
- [ ] Documentar diferencias con planilla de docentes
- [ ] Definir reglas de negocio específicas para asistentes
- **Herramienta:** Análisis manual + Python pandas
- **Tiempo estimado:** 2-3 horas

#### Tarea 1.2: Desarrollo Script de Consolidación
- [ ] Crear script `consolidar_asistentes.py`
- [ ] Implementar lectura de múltiples archivos Excel (75 establecimientos)
- [ ] Validar datos: RUT duplicados, horas válidas, campos obligatorios
- [ ] Aplicar lógica de cálculo de techo horario para asistentes
- [ ] Generar DataFrame consolidado
- **Herramienta:** Claude Code / Python
- **Tiempo estimado:** 4-6 horas

#### Tarea 1.3: Generación de Resoluciones Asistentes
- [ ] Definir plantilla (template) de resolución para asistentes
- [ ] Implementar lógica de identificación: contratos vs despidos
- [ ] Generar documentos automáticamente (Word/PDF)
- [ ] Validar formato y contenido legal
- **Herramienta:** Python (python-docx/reportlab)
- **Tiempo estimado:** 3-4 horas

#### Tarea 1.4: Testing y Validación
- [ ] Ejecutar script con datos de prueba
- [ ] Validar consolidado con UATP
- [ ] Ajustar según feedback
- [ ] Documentar proceso en README
- **Tiempo estimado:** 2-3 horas

---

### 🎯 Fase 2: Finalización Personal JUNJI (25% restante)

#### Tarea 2.1: Revisión Estado Actual
- [ ] Revisar script `consolidar_junji.py` existente
- [ ] Identificar qué falta del 25% pendiente
- [ ] Listar bugs o funcionalidades incompletas
- **Tiempo estimado:** 1-2 horas

#### Tarea 2.2: Completar Categorías JUNJI
- [ ] Verificar procesamiento de:
  - [ ] Educadoras encargadas de jardín
  - [ ] Educadoras parvularias
  - [ ] Técnicos parvularia
- [ ] Validar cálculos específicos por categoría
- [ ] Ajustar lógica de consolidación si es necesario
- **Herramienta:** Claude Code / Python
- **Tiempo estimado:** 2-3 horas

#### Tarea 2.3: Generación de Resoluciones JUNJI
- [ ] Completar plantillas de resolución para cada sub-categoría
- [ ] Implementar diferenciación por tipo de funcionaria
- [ ] Validar documentos generados
- **Tiempo estimado:** 2-3 horas

#### Tarea 2.4: Testing Final JUNJI
- [ ] Pruebas con datos reales
- [ ] Validación con UATP
- [ ] Documentación de casos especiales
- **Tiempo estimado:** 2 horas

---

### 🎯 Fase 3: Integración y Optimización

#### Tarea 3.1: Unificación de Scripts
- [ ] Crear script maestro `procesar_techo_horario.py`
- [ ] Integrar los 3 procesadores: docentes, asistentes, JUNJI
- [ ] Implementar CLI (Command Line Interface) para selección de categoría
- [ ] Agregar logging para trazabilidad
- **Tiempo estimado:** 3-4 horas

#### Tarea 3.2: Validación Cruzada
- [ ] Verificar que no hay duplicados entre categorías
- [ ] Validar totales de horas por establecimiento
- [ ] Generar reportes de inconsistencias
- **Tiempo estimado:** 2-3 horas

#### Tarea 3.3: Documentación Técnica
- [ ] Crear README.md con instrucciones de uso
- [ ] Documentar estructura de datos esperada
- [ ] Incluir ejemplos de ejecución
- [ ] Agregar troubleshooting común
- **Tiempo estimado:** 2-3 horas

#### Tarea 3.4: Pipeline de Automatización
- [ ] Considerar automatización con GitHub Actions / cron
- [ ] Implementar notificaciones de éxito/error
- [ ] Backup automático de consolidados generados
- **Tiempo estimado:** 3-4 horas

---

### 🎯 Fase 4: Entrega y Capacitación

#### Tarea 4.1: Preparación de Entrega
- [ ] Generar consolidados finales de las 3 categorías
- [ ] Revisar todas las resoluciones generadas
- [ ] Preparar presentación de resultados
- **Tiempo estimado:** 2-3 horas

#### Tarea 4.2: Capacitación UATP
- [ ] Preparar material de capacitación
- [ ] Demostración de uso de scripts
- [ ] Transferencia de conocimiento
- [ ] Documentar preguntas frecuentes
- **Tiempo estimado:** 3-4 horas

#### Tarea 4.3: Feedback y Mejoras
- [ ] Recopilar feedback de UATP
- [ ] Implementar ajustes solicitados
- [ ] Documentar mejoras futuras
- **Tiempo estimado:** 2-3 horas

---

## 📈 Cronograma Estimado

| Fase | Duración | Inicio | Fin |
|------|----------|--------|-----|
| Fase 1: Asistentes Educación | 11-16 horas | Semana 1 | Semana 2 |
| Fase 2: Finalización JUNJI | 7-10 horas | Semana 2 | Semana 3 |
| Fase 3: Integración | 10-14 horas | Semana 3 | Semana 4 |
| Fase 4: Entrega | 7-10 horas | Semana 4 | Semana 5 |

**Tiempo Total Estimado:** 35-50 horas

---

## 🚀 Próximos Pasos Inmediatos

1. **Hoy:** Iniciar análisis de estructura de planillas de asistentes de educación
2. **Esta Semana:** Desarrollar script de consolidación para asistentes
3. **Siguiente:** Completar el 25% restante de personal JUNJI

---

## 📌 Notas Importantes

- Cada script debe incluir manejo de errores robusto
- Validar RUT chileno usando módulo `rut-chile` o similar
- Mantener copias de seguridad de planillas originales
- Usar control de versiones (Git) para todos los scripts
- Considerar migración futura a módulo Odoo para gestión integrada

---

## 🔗 Recursos y Referencias

- Planillas Excel originales: `[Ruta en servidor SLEP]`
- Scripts completados: `[Repositorio Git]`
- Documentación UATP: `[Link interno]`
- Normativa techo horario: `[Documentos legales]`

---

## 📊 Indicadores de Éxito

- [ ] 100% de establecimientos procesados correctamente
- [ ] 0% de errores en consolidados vs planillas originales
- [ ] Reducción de 80%+ en tiempo de procesamiento manual
- [ ] Aprobación de UATP de consolidados y resoluciones generadas

---

**Última actualización:** 15 de febrero de 2026  
**Próxima revisión:** Al completar Fase 1

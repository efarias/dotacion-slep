# Proyecto: Automatización Techo Horario SLEP Chinchorro

**Autor:** Eduardo Farías Reyes  
**Institución:** SLEP Chinchorro (Servicio Local de Educación Pública Chinchorro)  
**Región:** Arica y Parinacota, Chile

---

## 📋 Descripción

Sistema de automatización para el procesamiento del **techo horario** (hourly ceiling) de los 75 establecimientos educacionales del SLEP Chinchorro. El proyecto automatiza:

- ✅ Consolidación de planillas Excel por establecimiento
- ✅ Generación automática de resoluciones administrativas (contratos/despidos)
- ✅ Validación de datos (RUT, horas, campos obligatorios)
- ✅ Reportes y anexos documentales

### Categorías de funcionarios procesadas:
1. **Docentes** - Profesores y educadores
2. **Asistentes de la Educación** - Personal de apoyo educativo
3. **Personal JUNJI** - Educadoras y técnicos de educación parvularia

---

## 🚀 Inicio Rápido

### 1. Clonar el repositorio

```bash
git clone https://github.com/tu-usuario/techo-horario-slep.git
cd techo-horario-slep
```

### 2. Configurar entorno Python

```bash
# Crear entorno virtual
python3 -m venv venv

# Activar entorno (Linux/macOS)
source venv/bin/activate

# Activar entorno (Windows)
venv\Scripts\activate

# Instalar dependencias
pip install -r requirements.txt
```

### 3. Configurar archivos

```bash
# Copiar configuración de ejemplo
cp config.example.json config.json

# Editar config.json con tus rutas locales
nano config.json  # o tu editor preferido
```

### 4. Crear estructura de carpetas

```bash
# Ejecutar script de inicialización
python setup_project.py
```

Esto creará:
```
techo-horario-slep/
├── data/              # Planillas Excel (NO versionado)
├── output/            # Archivos generados (NO versionado)
├── backups/           # Respaldos automáticos (NO versionado)
├── logs/              # Archivos de log (NO versionado)
└── templates/         # Plantillas DOCX (SÍ versionado)
```

---

## 📁 Estructura del Proyecto

```
techo-horario-slep/
│
├── src/                              # Código fuente (VERSIONADO)
│   ├── consolidar_docentes.py
│   ├── consolidar_asistentes.py
│   ├── consolidar_junji.py
│   ├── utils/
│   │   ├── validaciones.py
│   │   ├── generador_resoluciones.py
│   │   └── logger.py
│   └── main.py
│
├── templates/                        # Plantillas DOCX (VERSIONADO)
│   ├── resolucion_contrato.docx
│   ├── resolucion_despido.docx
│   └── anexo_base.docx
│
├── data/                             # Datos sensibles (NO VERSIONADO)
│   └── establecimientos/
│       ├── escuela_01/
│       │   ├── planilla_docentes.xlsx
│       │   ├── planilla_asistentes.xlsx
│       │   └── planilla_junji.xlsx
│       └── liceo_02/
│           └── ...
│
├── output/                           # Archivos generados (NO VERSIONADO)
│   ├── consolidados/
│   │   ├── consolidado_docentes_20260215.xlsx
│   │   ├── consolidado_asistentes_20260215.xlsx
│   │   └── consolidado_junji_20260215.xlsx
│   └── resoluciones/
│       ├── contratos/
│       └── despidos/
│
├── backups/                          # Respaldos (NO VERSIONADO)
├── logs/                             # Logs de ejecución (NO VERSIONADO)
│
├── backup_data.py                    # Script de backup (VERSIONADO)
├── config.example.json               # Ejemplo de configuración (VERSIONADO)
├── config.json                       # Tu configuración local (NO VERSIONADO)
├── requirements.txt                  # Dependencias Python (VERSIONADO)
├── .gitignore                        # Reglas Git (VERSIONADO)
└── README.md                         # Este archivo (VERSIONADO)
```

---

## 🔧 Uso de Scripts

### Consolidar Docentes

```bash
python src/consolidar_docentes.py
```

**Output:**
- `output/consolidados/consolidado_docentes_YYYYMMDD.xlsx`
- `output/resoluciones/contratos/docentes/` (múltiples archivos DOCX)
- `output/resoluciones/despidos/docentes/` (múltiples archivos DOCX)

### Consolidar Asistentes de la Educación

```bash
python src/consolidar_asistentes.py
```

### Consolidar Personal JUNJI

```bash
python src/consolidar_junji.py
```

### Procesar todas las categorías

```bash
python src/main.py --all
```

---

## 💾 Sistema de Backup

### Realizar backup manual

```bash
# Backup simple (copia carpetas)
python backup_data.py

# Backup comprimido en ZIP
python backup_data.py --compress

# Backup con retención de 60 días
python backup_data.py --keep-days 60

# Backup comprimido con retención personalizada
python backup_data.py --compress --keep-days 90
```

### Listar backups existentes

```bash
python backup_data.py --list
```

**Output ejemplo:**
```
================================================================================
Backups disponibles (5):
================================================================================
backup_techo_horario_20260215_143022      | ZIP      |    187.45 MB | 2026-02-15 14:30
backup_techo_horario_20260210_091500      | Carpeta  |    203.12 MB | 2026-02-10 09:15
backup_techo_horario_20260205_160032      | ZIP      |    185.67 MB | 2026-02-05 16:00
...
```

### Configurar backup automático

#### Linux/macOS con cron

```bash
# Editar crontab
crontab -e

# Agregar línea para backup diario a las 02:00 AM
0 2 * * * cd /ruta/proyecto && /ruta/proyecto/venv/bin/python backup_data.py --compress
```

#### Windows con Task Scheduler

1. Abrir "Programador de tareas"
2. Crear tarea básica
3. Acción: Iniciar programa
4. Programa: `C:\ruta\proyecto\venv\Scripts\python.exe`
5. Argumentos: `C:\ruta\proyecto\backup_data.py --compress`
6. Configurar horario (ej: diario a las 02:00 AM)

---

## 🔐 Gestión de Versionado con Git

### Configuración inicial

El archivo `.gitignore` está configurado para **NO versionar**:
- ❌ Planillas Excel con datos personales
- ❌ Archivos generados (consolidados, resoluciones)
- ❌ Backups
- ❌ Logs
- ❌ Configuración local (`config.json`)

Y **SÍ versionar**:
- ✅ Scripts Python (`src/`)
- ✅ Plantillas DOCX (`templates/`)
- ✅ Documentación (README, etc.)
- ✅ Configuración de ejemplo (`config.example.json`)

### Workflow recomendado

```bash
# 1. Verificar estado antes de commit
git status

# 2. Agregar solo archivos de código
git add src/ templates/ README.md requirements.txt

# 3. Verificar que NO se incluyan datos sensibles
git status
# NO debe aparecer: data/, *.xlsx, output/, backups/

# 4. Hacer commit
git commit -m "feat: Implementar consolidación de asistentes de educación"

# 5. Push a repositorio privado
git push origin main
```

### Verificación de seguridad

```bash
# Ver qué archivos están siendo rastreados
git ls-files

# Buscar archivos Excel accidentalmente trackeados
git ls-files | grep -E '\.(xlsx|xls)$'

# Si encuentra alguno, eliminarlo del tracking
git rm --cached ruta/archivo.xlsx
git commit -m "Remove sensitive data from tracking"
```

---

## 📊 Validaciones Implementadas

El sistema incluye validaciones automáticas:

1. **Validación de RUT chileno**
   - Formato correcto (XX.XXX.XXX-X)
   - Dígito verificador válido
   - Sin duplicados (configurable)

2. **Validación de horas**
   - Horas dentro de rangos permitidos (0-44)
   - Sin valores negativos
   - Detección de inconsistencias

3. **Validación de campos obligatorios**
   - Nombre completo
   - RUT
   - Establecimiento
   - Categoría/especialidad

4. **Validación de integridad**
   - Archivos Excel bien formados
   - Hojas con nombres esperados
   - Columnas requeridas presentes

---

## 🐛 Troubleshooting

### Error: "No se encontraron carpetas para respaldar"

**Solución:** Verifica que exista la carpeta `data/` con planillas Excel.

```bash
ls -la data/
# Debe mostrar carpetas de establecimientos
```

### Error: "ModuleNotFoundError: No module named 'pandas'"

**Solución:** Instala las dependencias.

```bash
pip install -r requirements.txt
```

### Error: "Permission denied" al ejecutar backup

**Solución Linux/macOS:**
```bash
chmod +x backup_data.py
```

### Las planillas Excel no se procesan correctamente

**Verificaciones:**
1. Nombres de hojas Excel coinciden con `config.json`
2. Columnas requeridas están presentes
3. No hay celdas combinadas (merged cells) problemáticas
4. Formato de RUT es consistente

### Git está intentando versionar archivos Excel

**Solución:**
```bash
# Eliminar del tracking SIN borrar el archivo
git rm --cached data/planillas/*.xlsx

# Verificar que .gitignore incluye *.xlsx
cat .gitignore | grep xlsx

# Agregar si falta
echo "*.xlsx" >> .gitignore
git add .gitignore
git commit -m "fix: Ignore Excel files"
```

---

## 📚 Dependencias

**requirements.txt:**
```
pandas>=2.0.0
openpyxl>=3.1.0
python-docx>=0.8.11
reportlab>=4.0.0
rut-chile>=1.0.0
python-dateutil>=2.8.2
```

Para instalar:
```bash
pip install -r requirements.txt
```

---

## 🔄 Roadmap

### Fase 1: Implementación Core ✅
- [x] Script de consolidación docentes
- [ ] Script de consolidación asistentes
- [ ] Completar script JUNJI (75% → 100%)

### Fase 2: Integración 🔄
- [ ] Script maestro unificado
- [ ] CLI interactivo
- [ ] Validaciones robustas

### Fase 3: Automatización ⏳
- [ ] Backup automático programado
- [ ] Notificaciones por email
- [ ] Dashboard de métricas

### Fase 4: Migración a Odoo ⏳
- [ ] Módulo Odoo 18 CE personalizado
- [ ] Interfaz web para UATP
- [ ] Integración con sistema de contratos existente

---

## 👨‍💻 Desarrollo con IA

Este proyecto utiliza **agentes de IA** para acelerar el desarrollo:

- **Claude Code CLI:** Desarrollo asistido de scripts Python
- **GitHub Copilot:** Autocompletado de código
- **Claude.ai:** Diseño de arquitectura y debugging

### Comandos útiles con Claude Code

```bash
# Generar script nuevo
claude-code "Crear script para validar RUT chileno"

# Refactorizar código existente
claude-code "Refactorizar consolidar_junji.py usando pandas"

# Debugging
claude-code "Debuggear error en línea 45 de validaciones.py"
```

---

## 🤝 Contribuciones

Este es un proyecto interno del SLEP Chinchorro. Para cambios o mejoras:

1. Crear feature branch: `git checkout -b feature/nueva-funcionalidad`
2. Hacer commits descriptivos
3. Crear Pull Request con descripción detallada
4. Solicitar revisión de código

---

## 📄 Licencia

Proyecto de uso interno - SLEP Chinchorro  
No distribuir fuera de la institución sin autorización.

---

## 📞 Contacto

**Eduardo Farías Reyes**  
Technical IT Specialist - SLEP Chinchorro  
Email: [tu-email]@slepChinchorro.cl  
LinkedIn: [linkedin.com/in/efariasr](https://linkedin.com/in/efariasr)

---

## 📝 Notas Importantes

⚠️ **SEGURIDAD:** Este repositorio contiene código, NO datos. Las planillas Excel con información personal NUNCA deben commitearse a Git.

⚠️ **BACKUPS:** Configura backups automáticos en almacenamiento institucional seguro (SharePoint/Google Drive SLEP).

⚠️ **VALIDACIÓN:** Siempre valida los consolidados generados con la UATP antes de generar resoluciones oficiales.

---

**Última actualización:** 15 de febrero de 2026

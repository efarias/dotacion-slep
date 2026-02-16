# Guía de Primeros Pasos - Sincronización SLEP Chinchorro

**Estado actual:** ✅ rclone configurado correctamente con `gdrive_slep`

---

## 🚀 Próximos Pasos (orden recomendado)

### **Paso 1: Hacer una prueba con UN solo establecimiento** ⭐

Antes de sincronizar todo, prueba con una carpeta pequeña:

```bash
# 1. Descargar scripts
cd ~/Descargas  # O donde hayas descargado los scripts

# 2. Dar permisos de ejecución
chmod +x prueba_sync.sh sync_slep_interactivo.sh

# 3. Ejecutar prueba
./prueba_sync.sh
```

**Esto hará:**
- ✅ Preview de lo que se va a descargar (dry-run)
- ✅ Te pide confirmación
- ✅ Descarga a tu Escritorio (no interfiere con nada)
- ✅ Muestra estadísticas

**Duración:** ~1-2 minutos

---

### **Paso 2: Ver qué contiene cada carpeta**

Para decidir qué necesitas sincronizar:

```bash
# Ver contenido de un establecimiento específico
rclone ls gdrive_slep:AMÉRICA_DOTACIÓN

# Contar archivos Excel en una carpeta
rclone ls gdrive_slep:AMÉRICA_DOTACIÓN | grep -i "\.xlsx\|\.xls" | wc -l

# Ver tamaño de una carpeta
rclone size gdrive_slep:AMÉRICA_DOTACIÓN

# Listar solo archivos Excel de un establecimiento
rclone lsf gdrive_slep:AMÉRICA_DOTACIÓN --include "*.xlsx" --include "*.xls"
```

**Ejemplos prácticos:**

```bash
# ¿Cuántos archivos hay en Jardines Infantiles?
rclone ls "gdrive_slep:JARDINES INFANTILES SLEPCH" | wc -l

# ¿Qué archivos Excel hay en Consolidados?
rclone lsf "gdrive_slep:*Consolidados GP*" --include "*.xlsx"

# Tamaño total que ocuparía sincronizar TODO
rclone size gdrive_slep:
```

---

### **Paso 3: Decidir estrategia de sincronización**

Basándome en tu proyecto (docentes, asistentes, JUNJI), tienes estas opciones:

#### **Opción A: Sincronizar SOLO lo que necesitas** ✅ Recomendado

```bash
# Ejemplo: Solo 5 establecimientos específicos que estás procesando ahora
rclone sync gdrive_slep:AMÉRICA_DOTACIÓN ~/techo-horario/data/AMÉRICA_DOTACIÓN
rclone sync gdrive_slep:ESPAÑA_DOTACIÓN ~/techo-horario/data/ESPAÑA_DOTACIÓN
# ... y así sucesivamente
```

#### **Opción B: Sincronizar TODO de una vez**

```bash
# Sincronizar todas las carpetas _DOTACIÓN
./sync_slep_interactivo.sh
# Seleccionar opción 2
```

#### **Opción C: Solo Jardines (para JUNJI)**

```bash
rclone sync "gdrive_slep:JARDINES INFANTILES SLEPCH" \
    ~/techo-horario/data/jardines \
    --progress
```

---

### **Paso 4: Configurar ruta del proyecto**

Decide dónde va a vivir tu proyecto:

```bash
# Opción 1: En tu home
PROJECT_PATH="/home/efarias/proyectos/techo-horario-slep"

# Opción 2: En Documentos
PROJECT_PATH="/home/efarias/Documentos/techo-horario-slep"

# Crear estructura
mkdir -p $PROJECT_PATH/{data,output,logs,src,templates}
```

Luego edita los scripts:

```bash
nano sync_slep_interactivo.sh

# Cambiar línea:
PROJECT_BASE="/home/efarias/proyectos/techo-horario-slep"
# Por tu ruta real
```

---

### **Paso 5: Primera sincronización completa**

Una vez que hayas probado y decidido tu estrategia:

```bash
# Ejecutar script interactivo
./sync_slep_interactivo.sh

# Seleccionar opción según tu necesidad:
# - Opción 2: Solo establecimientos (más común)
# - Opción 1: TODO (primera vez, respaldo completo)
```

---

## 📊 Estimaciones de tiempo y espacio

Basándome en las 48 carpetas que viste:

| Qué sincronizar | Archivos aprox | Tamaño aprox | Tiempo |
|-----------------|----------------|--------------|--------|
| 1 establecimiento | 3-10 | 5-20 MB | 30 seg |
| 10 establecimientos | 30-100 | 50-200 MB | 3-5 min |
| Todos (48) | 150-500 | 200-500 MB | 10-20 min |
| Jardines Infantiles | 50-100 | 100-200 MB | 5-10 min |

*Nota: Depende de tu velocidad de internet*

---

## 🎯 Mi recomendación para TU proyecto específico

Según tu descripción (75 establecimientos, 3 categorías):

### **Plan de sincronización sugerido:**

1. **Fase de prueba** (AHORA):
   ```bash
   ./prueba_sync.sh  # Probar con AMÉRICA_DOTACIÓN
   ```

2. **Sincronización inicial** (Cuando estés listo):
   ```bash
   # Sincronizar SOLO establecimientos _DOTACIÓN
   ./sync_slep_interactivo.sh
   # → Seleccionar opción 2
   ```

3. **Si trabajas con JUNJI** (después):
   ```bash
   # Sincronizar Jardines por separado
   rclone sync "gdrive_slep:JARDINES INFANTILES SLEPCH" \
       ~/techo-horario/data/jardines --progress
   ```

4. **Mantener actualizado** (diario/semanal):
   ```bash
   # Automatizar con systemd o cron (ya tienes los archivos)
   ```

---

## 🔍 Comandos útiles para explorar

```bash
# Ver cuántos Excel hay en CADA establecimiento
for folder in $(rclone lsf gdrive_slep: | grep "_DOTACIÓN"); do
    count=$(rclone lsf "gdrive_slep:$folder" --include "*.xlsx" --include "*.xls" | wc -l)
    echo "$folder: $count archivos Excel"
done

# Buscar archivos específicos por nombre
rclone lsf gdrive_slep: --include "*docentes*" --recursive

# Ver archivos modificados en últimos 7 días
rclone lsf gdrive_slep:AMÉRICA_DOTACIÓN --max-age 7d

# Comparar Drive vs Local (si ya tienes archivos)
rclone check gdrive_slep:AMÉRICA_DOTACIÓN ~/techo-horario/data/AMÉRICA_DOTACIÓN
```

---

## ⚠️ Recordatorios importantes

### **Antes de sincronizar:**
- ✅ Asegúrate de tener suficiente espacio en disco (al menos 1 GB libre)
- ✅ Revisa que estés sincronizando la carpeta correcta (dry-run primero)
- ✅ Ten una carpeta separada de pruebas

### **Durante la sincronización:**
- ✅ No cierres la terminal mientras se sincroniza
- ✅ Si se interrumpe, simplemente vuelve a ejecutar (rclone es inteligente)

### **Después de sincronizar:**
- ✅ Verifica que los archivos se vean bien
- ✅ Revisa los logs si algo no funcionó
- ✅ Haz backup local antes de procesar con tus scripts Python

---

## 🐛 Si algo sale mal

### Sincronización muy lenta
```bash
# Limitar archivos grandes si hay
rclone sync gdrive_slep:CARPETA local/ --max-size 50M
```

### Error de permisos
```bash
# Verificar que puedas leer
rclone lsd gdrive_slep:

# Si falla, re-autenticar
rclone config reconnect gdrive_slep:
```

### Archivos que no aparecen
```bash
# Ver TODOS los archivos (sin filtros)
rclone ls gdrive_slep:CARPETA

# Ver archivos ocultos también
rclone ls gdrive_slep:CARPETA --include "*"
```

---

## 📞 Siguiente acción

**AHORA mismo ejecuta:**

```bash
cd ~/Descargas  # O donde estén los scripts
chmod +x prueba_sync.sh
./prueba_sync.sh
```

Esto te descargará UNA carpeta pequeña en tu Escritorio para que veas cómo funciona.

Una vez que lo pruebes y veas que funciona bien, me cuentas y configuramos la sincronización completa según lo que necesites.

---

## 🎓 Referencia rápida de comandos

```bash
# Listar remotes
rclone listremotes

# Listar carpetas raíz
rclone lsd gdrive_slep:

# Listar archivos de una carpeta
rclone ls gdrive_slep:CARPETA

# Sincronizar (descargar)
rclone sync gdrive_slep:ORIGEN /local/destino

# Ver qué se sincronizaría (sin descargar)
rclone sync gdrive_slep:ORIGEN /local/destino --dry-run

# Copiar (no elimina archivos locales extra)
rclone copy gdrive_slep:ORIGEN /local/destino

# Ver tamaño
rclone size gdrive_slep:CARPETA

# Verificar integridad
rclone check gdrive_slep:CARPETA /local/carpeta
```

---

**¿Listo para probar?** Ejecuta `./prueba_sync.sh` y me cuentas cómo te va! 🚀

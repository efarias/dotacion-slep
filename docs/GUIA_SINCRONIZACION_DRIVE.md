# Guía Completa: Sincronización Unidireccional Google Drive → Kubuntu 24.04

**Proyecto:** Techo Horario SLEP Chinchorro  
**Autor:** Eduardo Farías Reyes  
**Sistema:** Kubuntu 24.04 LTS  
**Herramienta:** rclone

---

## 📋 Tabla de Contenidos

1. [Instalación de rclone](#instalación)
2. [Configuración inicial](#configuración)
3. [Scripts de sincronización](#scripts)
4. [Automatización](#automatización)
5. [Filtros avanzados](#filtros)
6. [Monitoreo](#monitoreo)
7. [Troubleshooting](#troubleshooting)
8. [Alternativas](#alternativas)

---

## 🚀 Instalación {#instalación}

### Opción 1: Desde repositorios Ubuntu (más simple)

```bash
sudo apt update
sudo apt install rclone
```

**Versión:** Puede ser algo antigua (ej: 1.56)

### Opción 2: Última versión oficial (recomendado)

```bash
# Descargar e instalar última versión
curl https://rclone.org/install.sh | sudo bash

# Verificar instalación
rclone version
```

**Ventajas:** Última versión con todas las features y bugfixes

---

## 🔧 Configuración Inicial {#configuración}

### Paso 1: Configurar Google Drive

```bash
rclone config
```

**Respuestas interactivas:**

```
n/s/q> n                          # New remote
name> gdrive_slep                 # Nombre descriptivo
Storage> drive                    # Selecciona Google Drive (número puede variar)
client_id>                        # [Enter - dejar vacío para usar app de rclone]
client_secret>                    # [Enter - dejar vacío]
scope> 1                          # Full access (necesario para leer/escribir)
root_folder_id>                   # [Enter - acceso a todo el Drive]
service_account_file>             # [Enter - no usar service account]
Edit advanced config? n           # No necesario
Use auto config? y                # Si tienes navegador en tu máquina

# Se abrirá navegador para autenticar con tu cuenta @slepChinchorro.cl
# Acepta los permisos solicitados
```

### Paso 2: Verificar configuración

```bash
# Listar remotes configurados
rclone listremotes

# Debe aparecer: gdrive_slep:

# Listar contenido raíz de tu Drive
rclone lsd gdrive_slep:

# Listar carpeta específica
rclone ls gdrive_slep:TechoHorario/
```

### Configuración sin interfaz gráfica (SSH/remoto)

Si trabajas vía SSH sin interfaz gráfica:

```bash
rclone config

# Cuando pregunte "Use auto config?"
Use auto config? n

# Te dará un link como:
# https://accounts.google.com/o/oauth2/auth?client_id=...

# 1. Copia ese link
# 2. Ábrelo en tu navegador (en otra máquina si es necesario)
# 3. Autentica con tu cuenta Google
# 4. Copia el código de autorización
# 5. Pégalo en la terminal cuando lo pida
```

---

## 📜 Scripts de Sincronización {#scripts}

### Script 1: Sincronización Interactiva

**Archivo:** `sync_drive_to_local.sh`

**Uso:**
```bash
chmod +x sync_drive_to_local.sh
./sync_drive_to_local.sh
```

**Características:**
- Muestra preview de cambios (dry-run)
- Pide confirmación antes de sincronizar
- Logging detallado
- Ideal para sincronización manual

### Script 2: Sincronización Automática

**Archivo:** `sync_drive_auto.sh`

**Uso:**
```bash
chmod +x sync_drive_auto.sh
./sync_drive_auto.sh
```

**Características:**
- Sin interacción del usuario
- Notificaciones de escritorio (opcional)
- Logging automático
- Ideal para cron/systemd

### Personalizar los scripts

**IMPORTANTE:** Edita las variables de configuración al inicio de cada script:

```bash
nano sync_drive_auto.sh

# Modifica estas líneas:
REMOTE_NAME="gdrive_slep"                    # Tu nombre de remote
REMOTE_PATH="TechoHorario/Planillas"         # Carpeta en Drive
LOCAL_PATH="/home/tu-usuario/proyecto/data"  # Tu carpeta local
LOG_FILE="/home/tu-usuario/proyecto/logs/sync.log"
```

---

## ⏰ Automatización {#automatización}

### Opción A: systemd (recomendado para Kubuntu)

**Ventajas:**
- Más moderno y robusto
- Mejor logging (journalctl)
- Recuperación automática de fallos
- No requiere que el usuario esté logueado

**Instalación:**

```bash
# 1. Copiar archivos a systemd
sudo cp sync-drive-slep.service /etc/systemd/system/
sudo cp sync-drive-slep.timer /etc/systemd/system/

# 2. Editar service para tu usuario
sudo nano /etc/systemd/system/sync-drive-slep.service
# Cambiar User=eduardo por tu usuario
# Cambiar ExecStart= a la ruta correcta de tu script

# 3. Recargar systemd
sudo systemctl daemon-reload

# 4. Habilitar el timer
sudo systemctl enable sync-drive-slep.timer

# 5. Iniciar el timer
sudo systemctl start sync-drive-slep.timer

# 6. Verificar estado
sudo systemctl status sync-drive-slep.timer
```

**Comandos útiles:**

```bash
# Ver estado del timer
systemctl status sync-drive-slep.timer

# Ver próximas ejecuciones programadas
systemctl list-timers sync-drive-slep.timer

# Ver logs de sincronizaciones
journalctl -u sync-drive-slep.service -f

# Ejecutar sincronización manualmente
sudo systemctl start sync-drive-slep.service

# Deshabilitar
sudo systemctl stop sync-drive-slep.timer
sudo systemctl disable sync-drive-slep.timer
```

**Modificar frecuencia de sincronización:**

```bash
sudo nano /etc/systemd/system/sync-drive-slep.timer

# Cambiar línea OnCalendar
# Ejemplos:
OnCalendar=*-*-* 08,10,12,14,16,18:00:00  # Cada 2h de 8am a 6pm
OnCalendar=*-*-* 08..18:00:00             # Cada hora de 8am a 6pm
OnCalendar=*-*-* *:00:00                  # Cada hora todo el día
OnCalendar=*-*-* *:00,30:00               # Cada 30 minutos

# Recargar después de cambios
sudo systemctl daemon-reload
sudo systemctl restart sync-drive-slep.timer
```

### Opción B: cron (alternativa tradicional)

**Ventajas:**
- Más simple
- Familiar para administradores Unix/Linux

**Instalación:**

```bash
# Editar crontab
crontab -e

# Agregar línea según frecuencia deseada:

# Cada 2 horas de 8am a 6pm
0 8,10,12,14,16,18 * * * /home/eduardo/proyectos/techo-horario-slep/sync_drive_auto.sh

# Cada hora durante horario laboral (8am-6pm)
0 8-18 * * * /home/eduardo/proyectos/techo-horario-slep/sync_drive_auto.sh

# Cada 30 minutos
*/30 * * * * /home/eduardo/proyectos/techo-horario-slep/sync_drive_auto.sh

# Solo lunes a viernes a las 8am
0 8 * * 1-5 /home/eduardo/proyectos/techo-horario-slep/sync_drive_auto.sh
```

**Ver logs de cron:**

```bash
grep CRON /var/log/syslog
```

---

## 🎯 Filtros Avanzados {#filtros}

### Crear archivo de filtros

```bash
# Crear carpeta de configuración de rclone
mkdir -p ~/.config/rclone

# Copiar archivo de filtros
cp filter-rules.txt ~/.config/rclone/filter-rules.txt

# Editar según necesites
nano ~/.config/rclone/filter-rules.txt
```

### Usar filtros en sincronización

**Modificar scripts para incluir filtros:**

```bash
nano sync_drive_auto.sh

# En la línea del comando rclone sync, agregar:
rclone sync \
    "${REMOTE_NAME}:${REMOTE_PATH}" \
    "${LOCAL_PATH}" \
    --filter-from ~/.config/rclone/filter-rules.txt \
    --log-file="${LOG_FILE}" \
    ...
```

### Probar filtros antes de aplicar

```bash
# Ver qué archivos se incluirían
rclone ls gdrive_slep:TechoHorario/ \
    --filter-from ~/.config/rclone/filter-rules.txt

# Contar archivos que se sincronizarían
rclone ls gdrive_slep:TechoHorario/ \
    --filter-from ~/.config/rclone/filter-rules.txt \
    | wc -l
```

---

## 📊 Monitoreo {#monitoreo}

### Ver logs en tiempo real

```bash
# Con systemd
journalctl -u sync-drive-slep.service -f

# Con archivo de log directo
tail -f /ruta/al/proyecto/logs/sync_drive.log
```

### Dashboard de sincronización

```bash
# Script simple de status
cat > ~/check_sync_status.sh << 'EOF'
#!/bin/bash
echo "=== Estado de Sincronización Drive SLEP ==="
echo ""
echo "Última sincronización:"
tail -1 /home/eduardo/proyectos/techo-horario-slep/logs/sync_drive.log
echo ""
echo "Archivos en local:"
find /home/eduardo/proyectos/techo-horario-slep/data/establecimientos -name "*.xlsx" | wc -l
echo ""
echo "Tamaño total:"
du -sh /home/eduardo/proyectos/techo-horario-slep/data/establecimientos
echo ""
echo "Próxima sincronización programada:"
systemctl list-timers sync-drive-slep.timer --no-pager
EOF

chmod +x ~/check_sync_status.sh
./check_sync_status.sh
```

### Notificaciones de escritorio

**Instalar notify-send (si no está):**

```bash
sudo apt install libnotify-bin
```

El script `sync_drive_auto.sh` ya incluye notificaciones automáticas.

---

## 🔍 Troubleshooting {#troubleshooting}

### Problema: "Failed to create file system"

**Causa:** El remote no está configurado o el nombre es incorrecto

**Solución:**
```bash
rclone listremotes  # Ver remotes disponibles
rclone config show  # Ver configuración completa
```

### Problema: "403 Forbidden" o "401 Unauthorized"

**Causa:** Token de autenticación expirado

**Solución:**
```bash
# Re-autenticar
rclone config reconnect gdrive_slep:
```

### Problema: Archivos no se sincronizan

**Diagnóstico:**
```bash
# Ver qué archivos detecta rclone
rclone ls gdrive_slep:TechoHorario/

# Comparar con local
rclone check gdrive_slep:TechoHorario/ /ruta/local/

# Ver diferencias
rclone sync gdrive_slep:TechoHorario/ /ruta/local/ --dry-run -vv
```

### Problema: Sincronización muy lenta

**Optimizaciones:**

```bash
# En el comando rclone sync, agregar:
rclone sync ... \
    --fast-list \           # Lista más rápida
    --transfers 4 \         # 4 transferencias paralelas (ajustar según ancho de banda)
    --checkers 8 \          # 8 verificadores paralelos
    --buffer-size 16M       # Buffer más grande
```

### Problema: Consume mucho ancho de banda

**Limitar velocidad:**

```bash
rclone sync ... \
    --bwlimit 10M           # Limitar a 10 MB/s
```

### Problema: Script no ejecuta desde systemd

**Verificar:**

```bash
# 1. Permisos del script
chmod +x /ruta/al/script.sh

# 2. Ver errores en journalctl
journalctl -u sync-drive-slep.service -n 50

# 3. Ejecutar manualmente como el servicio lo haría
sudo -u eduardo /ruta/al/script.sh

# 4. Verificar que rclone esté en el PATH del servicio
which rclone
# Agregar ruta completa en service si es necesario
```

---

## 🔄 Alternativas a rclone {#alternativas}

### 1. google-drive-ocamlfuse

**Ventajas:**
- Monta Drive como carpeta del sistema
- Acceso transparente como filesystem

**Desventajas:**
- Más lento
- Requiere FUSE
- Menos confiable que rclone

**Instalación:**
```bash
sudo add-apt-repository ppa:alessandro-strada/ppa
sudo apt update
sudo apt install google-drive-ocamlfuse
```

### 2. Insync

**Ventajas:**
- Interfaz gráfica intuitiva
- Sincronización bidireccional nativa
- Soporte técnico

**Desventajas:**
- Comercial (pago)
- ~$40 USD licencia perpetua

**Sitio:** https://www.insynchq.com/

### 3. grive2

**Ventajas:**
- Open source
- Simple

**Desventajas:**
- Poco mantenido
- Limitado en features

```bash
sudo apt install grive
```

---

## 📝 Comandos Útiles de rclone

```bash
# Listar archivos
rclone ls gdrive_slep:carpeta/

# Listar directorios
rclone lsd gdrive_slep:

# Tamaño total
rclone size gdrive_slep:carpeta/

# Copiar un archivo específico
rclone copy gdrive_slep:carpeta/archivo.xlsx /local/

# Verificar integridad (checksum)
rclone check gdrive_slep:carpeta/ /local/carpeta/

# Ver diferencias sin sincronizar
rclone sync source: dest: --dry-run -vv

# Sincronizar eliminando archivos locales que no están en Drive
rclone sync gdrive_slep:carpeta/ /local/ --delete-during

# Mover archivos en lugar de copiar (CUIDADO: elimina de origen)
rclone move gdrive_slep:carpeta/ /local/

# Crear carpeta remota
rclone mkdir gdrive_slep:NuevaCarpeta/
```

---

## ⚠️ Consideraciones Importantes

### Seguridad

1. **Token de autenticación:** El archivo `~/.config/rclone/rclone.conf` contiene tu token de autenticación. Protégelo:
   ```bash
   chmod 600 ~/.config/rclone/rclone.conf
   ```

2. **No versionar config:** Nunca agregues `rclone.conf` a Git

3. **Auditoría:** Revisa periódicamente los logs de sincronización

### Sincronización unidireccional

- **`rclone sync`** hace que el destino sea idéntico al origen
- **CUIDADO:** Archivos locales que no estén en Drive serán ELIMINADOS
- Si modificas archivos localmente y luego sincronizas, tus cambios se perderán
- Usa `--dry-run` antes para verificar qué hará

### Backup antes de cambios importantes

```bash
# Hacer backup local antes de sincronización masiva
tar -czf backup_data_$(date +%Y%m%d).tar.gz data/
```

---

## 🎯 Resumen de Workflow Recomendado

1. **Instalación inicial:**
   ```bash
   curl https://rclone.org/install.sh | sudo bash
   rclone config  # Configurar Google Drive
   ```

2. **Setup de scripts:**
   ```bash
   chmod +x sync_drive_auto.sh
   ./sync_drive_auto.sh  # Probar manualmente
   ```

3. **Automatización:**
   ```bash
   sudo cp sync-drive-slep.* /etc/systemd/system/
   sudo systemctl enable sync-drive-slep.timer
   sudo systemctl start sync-drive-slep.timer
   ```

4. **Monitoreo:**
   ```bash
   journalctl -u sync-drive-slep.service -f
   ```

5. **Mantenimiento:**
   - Revisar logs semanalmente
   - Verificar espacio en disco
   - Actualizar rclone trimestralmente

---

## 📞 Soporte y Recursos

- **Documentación oficial rclone:** https://rclone.org/docs/
- **Foro de rclone:** https://forum.rclone.org/
- **Google Drive específico:** https://rclone.org/drive/

---

**Última actualización:** Febrero 2026  
**Autor:** Eduardo Farías Reyes - SLEP Chinchorro

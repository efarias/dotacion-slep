#!/bin/bash
###############################################################################
# Sincronización Automática Google Drive → Local (Sin Confirmación)
###############################################################################
# Proyecto: Dotación SLEP Chinchorro
# Autor: Eduardo Farías Reyes
# Descripción: Sincroniza automáticamente sin interacción del usuario
# Uso: ./sync_drive_auto.sh
# Ideal para: cron, systemd timers, automatización
###############################################################################

# ===== RUTAS DINÁMICAS =====
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"

# ===== LEER CONFIGURACIÓN =====
CONFIG_FILE="${PROJECT_ROOT}/config.json"

if [ ! -f "$CONFIG_FILE" ]; then
    echo "ERROR: No se encuentra config.json en ${PROJECT_ROOT}" >&2
    exit 1
fi

if ! command -v jq &> /dev/null; then
    echo "ERROR: jq no está instalado" >&2
    exit 1
fi

REMOTE_NAME=$(jq -r '.sync.remote_name' "$CONFIG_FILE")
REMOTE_PATH=$(jq -r '.sync.remote_path' "$CONFIG_FILE")
FILTER_RULES="${PROJECT_ROOT}/$(jq -r '.sync.filtros' "$CONFIG_FILE")"
DIR_ESTABLECIMIENTOS="${PROJECT_ROOT}/$(jq -r '.sync.mapeo.dotacion' "$CONFIG_FILE")"
DIR_RURALES="${PROJECT_ROOT}/$(jq -r '.sync.mapeo.rurales' "$CONFIG_FILE")"
DIR_JARDINES="${PROJECT_ROOT}/$(jq -r '.sync.mapeo.jardines' "$CONFIG_FILE")"

# Construir prefijo remoto
if [ -n "$REMOTE_PATH" ]; then
    REMOTE_PREFIX="${REMOTE_NAME}:${REMOTE_PATH}/"
else
    REMOTE_PREFIX="${REMOTE_NAME}:"
fi

# Logging
LOG_FILE="${PROJECT_ROOT}/logs/sync_drive.log"
LOG_LEVEL="INFO"

# Notificaciones (opcional - requiere notify-send)
ENABLE_NOTIFICATIONS=true

# ===== PREPARAR =====
mkdir -p "$(dirname "$LOG_FILE")"
mkdir -p "$DIR_ESTABLECIMIENTOS"
mkdir -p "$DIR_RURALES"
mkdir -p "$DIR_JARDINES"

log() {
    echo "[$(date '+%Y-%m-%d %H:%M:%S')] $1" >> "$LOG_FILE"
}

notify() {
    if [ "$ENABLE_NOTIFICATIONS" = true ] && command -v notify-send &> /dev/null; then
        notify-send "Sync Drive SLEP" "$1"
    fi
}

log "=================================================="
log "Iniciando sincronización automática"
log "Proyecto: ${PROJECT_ROOT}"
log "Remote: ${REMOTE_PREFIX}"
log "=================================================="

# Verificar conectividad
if ! rclone lsd "${REMOTE_NAME}:" &> /dev/null; then
    log "ERROR: No se puede conectar a ${REMOTE_NAME}"
    notify "Error de conexión con Google Drive"
    exit 1
fi

# Preparar argumentos de filtro
filter_args=()
if [ -f "$FILTER_RULES" ]; then
    filter_args=(--filter-from "$FILTER_RULES")
fi

ERRORS=0

# Sincronizar establecimientos _DOTACIÓN
log "Sincronizando establecimientos _DOTACIÓN..."
mapfile -t establecimientos < <(rclone lsf "${REMOTE_PREFIX}" | grep "_DOTACIÓN/$")
log "Encontrados ${#establecimientos[@]} establecimientos _DOTACIÓN"

for establecimiento in "${establecimientos[@]}"; do
    est_name="${establecimiento%/}"
    local_path="${DIR_ESTABLECIMIENTOS}/${est_name}"
    mkdir -p "$local_path"

    rclone sync \
        "${REMOTE_PREFIX}${est_name}" \
        "${local_path}" \
        --log-file="${LOG_FILE}" \
        --log-level "${LOG_LEVEL}" \
        --checksum \
        --track-renames \
        --delete-during \
        --fast-list \
        --use-server-modtime \
        "${filter_args[@]}"

    if [ $? -ne 0 ]; then
        log "ERROR sincronizando ${est_name}"
        ERRORS=$((ERRORS + 1))
    fi
done

# Sincronizar Rurales Unidocentes
log "Sincronizando Rurales Unidocentes..."
rclone sync \
    "${REMOTE_PREFIX}RURALES UNIDOCENTES" \
    "$DIR_RURALES" \
    --log-file="${LOG_FILE}" \
    --log-level "${LOG_LEVEL}" \
    --checksum \
    --track-renames \
    --delete-during \
    --fast-list \
    --use-server-modtime \
    "${filter_args[@]}" || ERRORS=$((ERRORS + 1))

# Sincronizar Jardines Infantiles
log "Sincronizando Jardines Infantiles..."
rclone sync \
    "${REMOTE_PREFIX}JARDINES INFANTILES SLEPCH" \
    "$DIR_JARDINES" \
    --log-file="${LOG_FILE}" \
    --log-level "${LOG_LEVEL}" \
    --checksum \
    --track-renames \
    --delete-during \
    --fast-list \
    --use-server-modtime \
    "${filter_args[@]}" || ERRORS=$((ERRORS + 1))

# Resultado final
if [ $ERRORS -eq 0 ]; then
    log "Sincronización completada exitosamente"

    NUM_FILES=$(find "$DIR_ESTABLECIMIENTOS" "$DIR_RURALES" "$DIR_JARDINES" -type f -name "*.xlsx" 2>/dev/null | wc -l)
    TOTAL_SIZE=$(du -sh "${PROJECT_ROOT}/data" 2>/dev/null | cut -f1)

    log "Archivos Excel sincronizados: ${NUM_FILES}"
    log "Tamaño total: ${TOTAL_SIZE}"

    notify "Sincronización completada: ${NUM_FILES} archivos (${TOTAL_SIZE})"
else
    log "Sincronización completada con ${ERRORS} errores"
    notify "Sincronización con ${ERRORS} errores"
fi

log "Finalizado a las $(date '+%Y-%m-%d %H:%M:%S')"
log "=================================================="

exit $ERRORS

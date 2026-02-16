#!/bin/bash
###############################################################################
# Sincronización Unidireccional Google Drive → Local
###############################################################################
# Proyecto: Dotación SLEP Chinchorro
# Autor: Eduardo Farías Reyes
# Descripción: Sincroniza carpeta de Drive hacia local SIN subir cambios
#              Soporta: establecimientos _DOTACIÓN, rurales, jardines, o todos
# Uso: ./sync_drive_to_local.sh [establecimientos|rurales|jardines|todo]
#      Sin argumento muestra menú interactivo
###############################################################################

# Colores para output
RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
BLUE='\033[0;34m'
NC='\033[0m'

# ===== RUTAS DINÁMICAS =====
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"

# ===== LEER CONFIGURACIÓN =====
CONFIG_FILE="${PROJECT_ROOT}/config.json"

if [ ! -f "$CONFIG_FILE" ]; then
    echo -e "${RED}ERROR: No se encuentra config.json en ${PROJECT_ROOT}${NC}"
    echo -e "${YELLOW}Copia config.example.json a config.json${NC}"
    exit 1
fi

if ! command -v jq &> /dev/null; then
    echo -e "${RED}ERROR: jq no está instalado${NC}"
    echo -e "${YELLOW}Instala con: sudo apt install jq${NC}"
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

# Nombres remotos de las carpetas en Drive
REMOTE_RURALES="RURALES UNIDOCENTES"
REMOTE_JARDINES="JARDINES INFANTILES SLEPCH"

# Archivo de log
LOG_FILE="${PROJECT_ROOT}/logs/sync_drive.log"

# ===== PREPARAR =====
mkdir -p "$(dirname "$LOG_FILE")"

# Función de logging
log() {
    echo "[$(date '+%Y-%m-%d %H:%M:%S')] $1" | tee -a "$LOG_FILE"
}

# Preparar argumentos de filtro
filter_args=()
if [ -f "$FILTER_RULES" ]; then
    filter_args=(--filter-from "$FILTER_RULES")
fi

# ===== FUNCIONES DE SYNC =====

sync_dry_run() {
    local remote="$1"
    local local_path="$2"
    local label="$3"

    echo -e "  ${BLUE}[dry-run] ${label}${NC}"
    mkdir -p "$local_path"

    rclone sync \
        "${remote}" \
        "${local_path}" \
        --dry-run \
        -v \
        --use-server-modtime \
        "${filter_args[@]}" 2>&1 | tee -a "${LOG_FILE}"
}

sync_real() {
    local remote="$1"
    local local_path="$2"
    local label="$3"

    echo -e "  ${GREEN}Sincronizando: ${label}${NC}"
    mkdir -p "$local_path"

    rclone sync \
        "${remote}" \
        "${local_path}" \
        --progress \
        --stats 5s \
        --log-file="${LOG_FILE}" \
        --log-level INFO \
        --use-server-modtime \
        --track-renames \
        --delete-during \
        "${filter_args[@]}"

    local exit_code=$?
    if [ $exit_code -eq 0 ]; then
        local num_files
        num_files=$(find "$local_path" -name "*.xlsx" -o -name "*.xls" 2>/dev/null | wc -l)
        echo -e "  ${GREEN}✓${NC} ${label} ($num_files archivos Excel)"
    else
        echo -e "  ${RED}✗${NC} Error en ${label}"
    fi
    return $exit_code
}

show_stats() {
    local path="$1"
    local label="$2"

    if [ -d "$path" ]; then
        local size
        size=$(du -sh "$path" 2>/dev/null | cut -f1)
        local num_xlsx
        num_xlsx=$(find "$path" -name "*.xlsx" 2>/dev/null | wc -l)
        echo -e "  ${label}: ${GREEN}${num_xlsx}${NC} archivos Excel, ${GREEN}${size}${NC}"
    fi
}

# ===== BANNER =====
echo -e "${BLUE}========================================${NC}"
echo -e "${BLUE}Sincronización Google Drive → Local${NC}"
echo -e "${BLUE}========================================${NC}"
log "Iniciando sincronización..."

# Verificar que rclone esté instalado
if ! command -v rclone &> /dev/null; then
    echo -e "${RED}ERROR: rclone no está instalado${NC}"
    log "ERROR: rclone no instalado"
    exit 1
fi

# Verificar que el remote exista
if ! rclone listremotes | grep -q "^${REMOTE_NAME}:$"; then
    echo -e "${RED}ERROR: Remote '${REMOTE_NAME}' no configurado${NC}"
    echo -e "${YELLOW}Ejecuta: rclone config${NC}"
    log "ERROR: Remote ${REMOTE_NAME} no encontrado"
    exit 1
fi

# ===== DETERMINAR MODO =====
# Acepta argumento de línea de comandos o muestra menú
MODE="${1:-}"

if [ -z "$MODE" ]; then
    echo ""
    echo -e "${BLUE}¿Qué deseas sincronizar?${NC}"
    echo ""
    echo "  1) Solo establecimientos _DOTACIÓN    → ${DIR_ESTABLECIMIENTOS}"
    echo "  2) Solo Rurales Unidocentes            → ${DIR_RURALES}"
    echo "  3) Solo Jardines Infantiles             → ${DIR_JARDINES}"
    echo "  4) Todos (establecimientos + rurales + jardines)"
    echo ""
    echo -e "${YELLOW}Selecciona [1-4]:${NC} "
    read -r choice

    case $choice in
        1) MODE="establecimientos" ;;
        2) MODE="rurales" ;;
        3) MODE="jardines" ;;
        4) MODE="todo" ;;
        *)
            echo -e "${RED}Opción inválida${NC}"
            exit 1
            ;;
    esac
fi

# Validar modo
case $MODE in
    establecimientos|rurales|jardines|todo) ;;
    *)
        echo -e "${RED}Modo inválido: ${MODE}${NC}"
        echo "Uso: $0 [establecimientos|rurales|jardines|todo]"
        exit 1
        ;;
esac

log "Modo seleccionado: ${MODE}"

# ===== CONSTRUIR LISTA DE SYNCS =====
# Cada entrada: "remote_path|local_path|label"
declare -a SYNC_LIST=()

if [ "$MODE" = "establecimientos" ] || [ "$MODE" = "todo" ]; then
    echo -e "${BLUE}Obteniendo lista de establecimientos _DOTACIÓN...${NC}"
    mapfile -t establecimientos < <(rclone lsf "${REMOTE_PREFIX}" | grep "_DOTACIÓN/$")
    echo -e "${GREEN}Encontrados ${#establecimientos[@]} establecimientos${NC}"

    for est in "${establecimientos[@]}"; do
        est_name="${est%/}"
        SYNC_LIST+=("${REMOTE_PREFIX}${est_name}|${DIR_ESTABLECIMIENTOS}/${est_name}|${est_name}")
    done
fi

if [ "$MODE" = "rurales" ] || [ "$MODE" = "todo" ]; then
    echo -e "${BLUE}Preparando Rurales Unidocentes...${NC}"
    SYNC_LIST+=("${REMOTE_PREFIX}${REMOTE_RURALES}|${DIR_RURALES}|Rurales Unidocentes")
fi

if [ "$MODE" = "jardines" ] || [ "$MODE" = "todo" ]; then
    echo -e "${BLUE}Preparando Jardines Infantiles...${NC}"
    SYNC_LIST+=("${REMOTE_PREFIX}${REMOTE_JARDINES}|${DIR_JARDINES}|Jardines Infantiles")
fi

if [ ${#SYNC_LIST[@]} -eq 0 ]; then
    echo -e "${YELLOW}No hay carpetas para sincronizar${NC}"
    exit 0
fi

# Mostrar configuración
echo ""
echo -e "${BLUE}Configuración:${NC}"
echo -e "  Remote: ${GREEN}${REMOTE_PREFIX}${NC}"
echo -e "  Carpetas a sincronizar: ${GREEN}${#SYNC_LIST[@]}${NC}"
echo ""

# ===== DRY-RUN =====
echo -e "${YELLOW}Verificando cambios (dry-run)...${NC}"
log "Ejecutando dry-run (${#SYNC_LIST[@]} carpetas)..."

for entry in "${SYNC_LIST[@]}"; do
    IFS='|' read -r remote local_path label <<< "$entry"
    sync_dry_run "$remote" "$local_path" "$label"
done

echo ""
echo -e "${YELLOW}¿Deseas continuar con la sincronización real? [y/N]${NC}"
read -r response

if [[ ! "$response" =~ ^[Yy]$ ]]; then
    echo -e "${RED}Sincronización cancelada${NC}"
    log "Sincronización cancelada por usuario"
    exit 0
fi

# ===== SINCRONIZACIÓN REAL =====
echo ""
echo -e "${GREEN}Sincronizando...${NC}"
log "Iniciando sincronización real..."

ERRORS=0
for entry in "${SYNC_LIST[@]}"; do
    IFS='|' read -r remote local_path label <<< "$entry"
    sync_real "$remote" "$local_path" "$label" || ERRORS=$((ERRORS + 1))
done

# ===== RESULTADO =====
echo ""
if [ $ERRORS -eq 0 ]; then
    echo -e "${GREEN}✓ Sincronización completada exitosamente${NC}"
    log "Sincronización completada exitosamente"
else
    echo -e "${YELLOW}⚠ Sincronización completada con ${ERRORS} errores${NC}"
    log "Sincronización completada con ${ERRORS} errores"
fi

# Estadísticas
echo ""
echo -e "${BLUE}Estadísticas:${NC}"

if [ "$MODE" = "establecimientos" ] || [ "$MODE" = "todo" ]; then
    show_stats "$DIR_ESTABLECIMIENTOS" "Establecimientos"
fi
if [ "$MODE" = "rurales" ] || [ "$MODE" = "todo" ]; then
    show_stats "$DIR_RURALES" "Rurales"
fi
if [ "$MODE" = "jardines" ] || [ "$MODE" = "todo" ]; then
    show_stats "$DIR_JARDINES" "Jardines"
fi

echo -e "  Log: ${YELLOW}${LOG_FILE}${NC}"

# Resumen en log
log "=========================================="
log "Sincronización finalizada (errores: ${ERRORS})"
log "=========================================="

exit $ERRORS

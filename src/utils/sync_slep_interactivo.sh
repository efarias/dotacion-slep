#!/bin/bash
###############################################################################
# Sincronización Google Drive SLEP Chinchorro → Local
###############################################################################
# Autor: Eduardo Farías Reyes
# Configurado para: gdrive_slep con estructura de dotación SLEP
###############################################################################

# Colores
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
DIR_MAESTROS="${PROJECT_ROOT}/$(jq -r '.sync.mapeo.maestros' "$CONFIG_FILE")"
DIR_CONSOLIDADOS_GP="${PROJECT_ROOT}/$(jq -r '.sync.mapeo.consolidados_gp' "$CONFIG_FILE")"
DIR_CONSOLIDADOS="${PROJECT_ROOT}/$(jq -r '.sync.mapeo.consolidados_raiz' "$CONFIG_FILE")"

# Construir prefijo remoto
if [ -n "$REMOTE_PATH" ]; then
    REMOTE_PREFIX="${REMOTE_NAME}:${REMOTE_PATH}/"
else
    REMOTE_PREFIX="${REMOTE_NAME}:"
fi

# Crear estructura de carpetas si no existe
mkdir -p "$DIR_ESTABLECIMIENTOS"
mkdir -p "$DIR_RURALES"
mkdir -p "$DIR_JARDINES"
mkdir -p "$DIR_CONSOLIDADOS"
mkdir -p "$DIR_MAESTROS"
mkdir -p "$DIR_CONSOLIDADOS_GP"
mkdir -p "${PROJECT_ROOT}/logs"

LOG_FILE="${PROJECT_ROOT}/logs/sync_drive_$(date +%Y%m%d).log"

# ===== FUNCIONES =====
log() {
    echo "[$(date '+%Y-%m-%d %H:%M:%S')] $1" | tee -a "$LOG_FILE"
}

sync_folder() {
    local remote_path="$1"
    local local_path="$2"
    local description="$3"

    echo ""
    echo -e "${BLUE}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"
    echo -e "${BLUE}Sincronizando: $description${NC}"
    echo -e "${BLUE}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"
    log "Sincronizando $description"
    log "  Remote: ${remote_path}"
    log "  Local: ${local_path}"

    mkdir -p "$local_path"

    local filter_args=()
    if [ -f "$FILTER_RULES" ]; then
        filter_args=(--filter-from "$FILTER_RULES")
    fi

    # Marcar posición en el log antes del sync para extraer cambios después
    local log_start
    log_start=$(wc -l < "$LOG_FILE" 2>/dev/null || echo 0)

    rclone sync \
        "${remote_path}" \
        "${local_path}" \
        --progress \
        --stats 5s \
        --log-file="${LOG_FILE}" \
        --log-level DEBUG \
        --use-server-modtime \
        --track-renames \
        --delete-during \
        "${filter_args[@]}"

    if [ $? -eq 0 ]; then
        # Extraer archivos copiados/eliminados/movidos del log
        local updated_files
        updated_files=$(tail -n +"$((log_start + 1))" "$LOG_FILE" \
            | grep -iE "(Copied|Deleted|Moved \(server-side\))" \
            | grep -vE "(directory|Skipped)" \
            | sed 's/.*INFO  : //' \
            | sed 's/.*NOTICE: //' \
            || true)

        if [ -n "$updated_files" ]; then
            local count
            count=$(echo "$updated_files" | wc -l)
            echo -e "${GREEN}✓ Completado — ${count} archivo(s) actualizado(s):${NC}"
            echo "$updated_files" | while IFS= read -r line; do
                echo -e "  ${YELLOW}→${NC} $line"
            done
        else
            echo -e "${GREEN}✓ Completado — sin cambios${NC}"
        fi

        log "✓ $description sincronizado exitosamente"

        # Estadísticas
        num_files=$(find "$local_path" -name "*.xlsx" -o -name "*.xls" 2>/dev/null | wc -l)
        size=$(du -sh "$local_path" 2>/dev/null | cut -f1)
        echo -e "  Archivos Excel: $num_files"
        echo -e "  Tamaño total: $size"
        log "  Archivos: $num_files | Tamaño: $size"
    else
        echo -e "${RED}✗ Error${NC}"
        log "✗ ERROR en sincronización de $description"
        return 1
    fi
}

# ===== BANNER =====
clear
echo -e "${BLUE}"
cat << "EOF"
╔═══════════════════════════════════════════════════════════╗
║     Sincronización Google Drive SLEP Chinchorro          ║
║     Dotación - Establecimientos Educacionales            ║
╚═══════════════════════════════════════════════════════════╝
EOF
echo -e "${NC}"

log "=========================================="
log "Iniciando sincronización"
log "Proyecto: ${PROJECT_ROOT}"
log "=========================================="

# Verificar conectividad
echo -e "${YELLOW}Verificando conexión con Google Drive...${NC}"
if ! rclone lsd "${REMOTE_NAME}:" &> /dev/null; then
    echo -e "${RED}ERROR: No se puede conectar a ${REMOTE_NAME}${NC}"
    log "ERROR: Fallo de conexión"
    exit 1
fi
echo -e "${GREEN}✓ Conexión establecida${NC}"

# ===== MENÚ INTERACTIVO =====
echo ""
echo -e "${BLUE}Opciones de sincronización:${NC}"
echo ""
echo "  1) Sincronizar TODO (recomendado primera vez)"
echo "  2) Solo establecimientos con _DOTACIÓN"
echo "  3) Solo Jardines Infantiles"
echo "  4) Solo Consolidados GP"
echo "  5) Solo Archivos Maestros"
echo "  6) Personalizado (seleccionar carpetas)"
echo "  7) Solo Consolidados de raíz (CONSOLIDADO*.xlsx)"
echo "  8) Solo Rurales Unidocentes"
echo ""
echo -e "${YELLOW}Selecciona una opción [1-8]:${NC} "
read -r option

case $option in
    1)
        # TODO
        log "Opción seleccionada: Sincronizar TODO"
        echo ""
        echo -e "${YELLOW}Esto sincronizará:${NC}"
        echo "  - Carpetas *_DOTACIÓN → data/establecimientos/"
        echo "  - RURALES UNIDOCENTES → data/establecimientos/rurales/"
        echo "  - JARDINES INFANTILES SLEPCH → data/jardines/"
        echo "  - ARCHIVOS MAESTROS → data/maestros/"
        echo "  - consolidados_gp → data/consolidados_gp/"
        echo "  - CONSOLIDADO*.xlsx → data/consolidados/"
        echo ""
        echo -e "${YELLOW}⚠ Puede tomar varios minutos${NC}"
        echo ""
        echo -e "¿Continuar? [y/N]: "
        read -r confirm

        if [[ ! "$confirm" =~ ^[Yy]$ ]]; then
            echo -e "${RED}Cancelado${NC}"
            exit 0
        fi

        # Sincronizar establecimientos _DOTACIÓN
        echo -e "${BLUE}Obteniendo lista de establecimientos...${NC}"
        mapfile -t establecimientos < <(rclone lsf "${REMOTE_PREFIX}" | grep "_DOTACIÓN/$")
        echo -e "${GREEN}Encontrados ${#establecimientos[@]} establecimientos _DOTACIÓN${NC}"

        for establecimiento in "${establecimientos[@]}"; do
            est_name="${establecimiento%/}"
            sync_folder "${REMOTE_PREFIX}${est_name}" "${DIR_ESTABLECIMIENTOS}/${est_name}" "$est_name"
        done

        # Rurales
        sync_folder "${REMOTE_PREFIX}RURALES UNIDOCENTES" "$DIR_RURALES" "Rurales Unidocentes"

        # Jardines
        sync_folder "${REMOTE_PREFIX}JARDINES INFANTILES SLEPCH" "$DIR_JARDINES" "Jardines Infantiles"

        # Maestros
        sync_folder "${REMOTE_PREFIX}ARCHIVOS MAESTROS" "$DIR_MAESTROS" "Archivos Maestros"

        # Consolidados GP
        sync_folder "${REMOTE_PREFIX}consolidados_gp" "$DIR_CONSOLIDADOS_GP" "Consolidados GP"

        # Consolidados de raíz (archivos sueltos CONSOLIDADO*.xlsx)
        echo ""
        echo -e "${BLUE}Sincronizando consolidados de raíz...${NC}"
        mkdir -p "$DIR_CONSOLIDADOS"
        rclone copy \
            "${REMOTE_PREFIX}" \
            "$DIR_CONSOLIDADOS" \
            --include "CONSOLIDADO*.xlsx" \
            --progress \
            --log-file="${LOG_FILE}" \
            --log-level INFO
        echo -e "${GREEN}✓ Consolidados de raíz completados${NC}"
        ;;

    2)
        # Solo establecimientos _DOTACIÓN
        log "Opción seleccionada: Solo establecimientos _DOTACIÓN"

        echo -e "${BLUE}Obteniendo lista de establecimientos...${NC}"
        mapfile -t establecimientos < <(rclone lsf "${REMOTE_PREFIX}" | grep "_DOTACIÓN/$")

        echo -e "${GREEN}Encontrados ${#establecimientos[@]} establecimientos${NC}"
        echo ""

        # Mostrar lista
        for i in "${!establecimientos[@]}"; do
            echo "  $((i+1)). ${establecimientos[$i]%/}"
        done
        echo ""
        echo -e "¿Sincronizar todos? [y/N]: "
        read -r confirm

        if [[ ! "$confirm" =~ ^[Yy]$ ]]; then
            echo -e "${RED}Cancelado${NC}"
            exit 0
        fi

        for establecimiento in "${establecimientos[@]}"; do
            est_name="${establecimiento%/}"
            sync_folder "${REMOTE_PREFIX}${est_name}" "${DIR_ESTABLECIMIENTOS}/${est_name}" "$est_name"
        done
        ;;

    3)
        # Jardines
        log "Opción seleccionada: Jardines Infantiles"
        sync_folder "${REMOTE_PREFIX}JARDINES INFANTILES SLEPCH" "$DIR_JARDINES" "Jardines Infantiles"
        ;;

    4)
        # Consolidados GP
        log "Opción seleccionada: Consolidados GP"
        sync_folder "${REMOTE_PREFIX}consolidados_gp" "$DIR_CONSOLIDADOS_GP" "Consolidados GP"
        ;;

    5)
        # Maestros
        log "Opción seleccionada: Archivos Maestros"
        sync_folder "${REMOTE_PREFIX}ARCHIVOS MAESTROS" "$DIR_MAESTROS" "Archivos Maestros"
        ;;

    6)
        # Personalizado - selección múltiple
        log "Opción seleccionada: Personalizado"
        echo -e "${BLUE}Carpetas disponibles en el Drive:${NC}"
        echo ""

        mapfile -t carpetas < <(rclone lsf "${REMOTE_PREFIX}" --dirs-only)

        for i in "${!carpetas[@]}"; do
            echo "  $((i+1)). ${carpetas[$i]%/}"
        done

        echo ""
        echo -e "${YELLOW}Ingresa los números de carpetas separados por espacio (ej: 1 3 5):${NC} "
        read -r selected

        if [ -z "$selected" ]; then
            echo -e "${RED}No se seleccionó ninguna carpeta${NC}"
            exit 0
        fi

        for num in $selected; do
            idx=$((num - 1))
            if [ "$idx" -ge 0 ] && [ "$idx" -lt "${#carpetas[@]}" ]; then
                carpeta="${carpetas[$idx]%/}"
                # Determinar destino local según tipo de carpeta
                if [[ "$carpeta" == *"_DOTACIÓN" ]]; then
                    local_dest="${DIR_ESTABLECIMIENTOS}/${carpeta}"
                elif [[ "$carpeta" == "JARDINES INFANTILES SLEPCH" ]]; then
                    local_dest="$DIR_JARDINES"
                elif [[ "$carpeta" == "RURALES UNIDOCENTES" ]]; then
                    local_dest="$DIR_RURALES"
                elif [[ "$carpeta" == "ARCHIVOS MAESTROS" ]]; then
                    local_dest="$DIR_MAESTROS"
                elif [[ "$carpeta" == "consolidados_gp" ]]; then
                    local_dest="$DIR_CONSOLIDADOS_GP"
                else
                    local_dest="${DIR_ESTABLECIMIENTOS}/${carpeta}"
                fi
                sync_folder "${REMOTE_PREFIX}${carpeta}" "$local_dest" "$carpeta"
            else
                echo -e "${YELLOW}Número $num fuera de rango, ignorado${NC}"
            fi
        done
        ;;

    7)
        # Consolidados de raíz
        log "Opción seleccionada: Consolidados de raíz"
        echo -e "${BLUE}Sincronizando archivos CONSOLIDADO*.xlsx de la raíz...${NC}"
        mkdir -p "$DIR_CONSOLIDADOS"
        rclone copy \
            "${REMOTE_PREFIX}" \
            "$DIR_CONSOLIDADOS" \
            --include "CONSOLIDADO*.xlsx" \
            --progress \
            --log-file="${LOG_FILE}" \
            --log-level INFO

        num_files=$(find "$DIR_CONSOLIDADOS" -name "*.xlsx" 2>/dev/null | wc -l)
        echo -e "${GREEN}✓ Completado ($num_files archivos)${NC}"
        ;;

    8)
        # Rurales
        log "Opción seleccionada: Rurales Unidocentes"
        sync_folder "${REMOTE_PREFIX}RURALES UNIDOCENTES" "$DIR_RURALES" "Rurales Unidocentes"
        ;;

    *)
        echo -e "${RED}Opción inválida${NC}"
        exit 1
        ;;
esac

# ===== RESUMEN FINAL =====
echo ""
echo -e "${BLUE}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"
echo -e "${GREEN}✓ Sincronización completada${NC}"
echo -e "${BLUE}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"

# Estadísticas globales
total_files=$(find "${PROJECT_ROOT}/data" -name "*.xlsx" -o -name "*.xls" 2>/dev/null | wc -l)
total_size=$(du -sh "${PROJECT_ROOT}/data" 2>/dev/null | cut -f1)

echo ""
echo -e "${BLUE}Estadísticas generales:${NC}"
echo -e "  Total archivos Excel: ${GREEN}$total_files${NC}"
echo -e "  Espacio ocupado: ${GREEN}$total_size${NC}"
echo -e "  Log guardado en: ${YELLOW}$LOG_FILE${NC}"

log "=========================================="
log "Sincronización finalizada"
log "Total archivos: $total_files | Tamaño: $total_size"
log "=========================================="

echo ""
echo -e "${BLUE}Siguiente paso:${NC}"
echo "  Ejecuta tus scripts de consolidación en: ${PROJECT_ROOT}/data/"
echo ""

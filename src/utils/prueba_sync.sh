#!/bin/bash
###############################################################################
# Script de PRUEBA - Sincroniza UN solo establecimiento
###############################################################################
# Usa este script primero para probar que todo funcione bien
# Autor: Eduardo Farías Reyes
###############################################################################

# Colores
GREEN='\033[0;32m'
RED='\033[0;31m'
YELLOW='\033[1;33m'
BLUE='\033[0;34m'
NC='\033[0m'

echo -e "${BLUE}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"
echo -e "${BLUE}PRUEBA de Sincronización - Un establecimiento${NC}"
echo -e "${BLUE}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"
echo ""

# ===== RUTAS DINÁMICAS =====
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"

# ===== LEER CONFIGURACIÓN =====
CONFIG_FILE="${PROJECT_ROOT}/config.json"

if [ ! -f "$CONFIG_FILE" ]; then
    echo -e "${RED}ERROR: No se encuentra config.json en ${PROJECT_ROOT}${NC}"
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

# Construir prefijo remoto
if [ -n "$REMOTE_PATH" ]; then
    REMOTE_PREFIX="${REMOTE_NAME}:${REMOTE_PATH}/"
else
    REMOTE_PREFIX="${REMOTE_NAME}:"
fi

# Carpeta de prueba dentro del proyecto
TEST_REMOTE="AMÉRICA_DOTACIÓN"
LOCAL_PATH="${PROJECT_ROOT}/data/test_sync"

echo -e "${YELLOW}Configuración:${NC}"
echo "  Remote: ${REMOTE_PREFIX}${TEST_REMOTE}"
echo "  Local: ${LOCAL_PATH}"
echo ""

# Crear carpeta de prueba
mkdir -p "$LOCAL_PATH"

# Preparar argumentos de filtro
filter_args=()
if [ -f "$FILTER_RULES" ]; then
    filter_args=(--filter-from "$FILTER_RULES")
fi

echo -e "${YELLOW}Paso 1: DRY RUN (preview sin descargar)${NC}"
echo "Verificando qué archivos se sincronizarían..."
echo ""

rclone sync \
    "${REMOTE_PREFIX}${TEST_REMOTE}" \
    "${LOCAL_PATH}" \
    --dry-run \
    --verbose \
    "${filter_args[@]}"

echo ""
echo -e "${YELLOW}¿Todo se ve bien? ¿Deseas continuar con la sincronización real? [y/N]:${NC} "
read -r response

if [[ ! "$response" =~ ^[Yy]$ ]]; then
    echo "Cancelado. No se descargó nada."
    exit 0
fi

echo ""
echo -e "${GREEN}Paso 2: Sincronización REAL${NC}"
echo "Descargando archivos..."
echo ""

rclone sync \
    "${REMOTE_PREFIX}${TEST_REMOTE}" \
    "${LOCAL_PATH}" \
    --progress \
    --stats 5s \
    "${filter_args[@]}"

if [ $? -eq 0 ]; then
    echo ""
    echo -e "${GREEN}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"
    echo -e "${GREEN}✓ Prueba exitosa!${NC}"
    echo -e "${GREEN}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"
    echo ""
    echo "Archivos descargados en:"
    echo "  ${LOCAL_PATH}"
    echo ""
    echo "Archivos Excel encontrados:"
    find "$LOCAL_PATH" -name "*.xlsx" -o -name "*.xls" | wc -l
    echo ""
    echo "Tamaño total:"
    du -sh "$LOCAL_PATH"
    echo ""
    echo -e "${BLUE}Siguiente paso:${NC}"
    echo "  Si todo está correcto, usa el script completo:"
    echo "  bash ${SCRIPT_DIR}/sync_slep_interactivo.sh"
else
    echo ""
    echo -e "${RED}✗ Error en la sincronización${NC}"
    exit 1
fi

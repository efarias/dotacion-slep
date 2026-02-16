#!/bin/bash
###############################################################################
# Script de PRUEBA - Sincroniza UN solo establecimiento
###############################################################################
# Usa este script primero para probar que todo funcione bien
# Autor: Eduardo Farías Reyes
###############################################################################

# Colores
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
BLUE='\033[0;34m'
NC='\033[0m'

echo -e "${BLUE}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"
echo -e "${BLUE}PRUEBA de Sincronización - Un establecimiento${NC}"
echo -e "${BLUE}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${NC}"
echo ""

# Configuración
REMOTE_NAME="gdrive_slep"
REMOTE_PATH="AMÉRICA_DOTACIÓN"  # ← Cambiar por el establecimiento que quieras probar
LOCAL_PATH="/home/efarias/Desktop/prueba_sync"  # ← Prueba en el escritorio primero

echo -e "${YELLOW}Configuración:${NC}"
echo "  Remote: ${REMOTE_NAME}:${REMOTE_PATH}"
echo "  Local: ${LOCAL_PATH}"
echo ""

# Crear carpeta de prueba
mkdir -p "$LOCAL_PATH"

echo -e "${YELLOW}Paso 1: DRY RUN (preview sin descargar)${NC}"
echo "Verificando qué archivos se sincronizarían..."
echo ""

rclone sync \
    "${REMOTE_NAME}:${REMOTE_PATH}" \
    "${LOCAL_PATH}" \
    --dry-run \
    --verbose \
    --filter '+ *.xlsx' \
    --filter '+ *.xls' \
    --filter '+ *.pdf' \
    --filter '- *'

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
    "${REMOTE_NAME}:${REMOTE_PATH}" \
    "${LOCAL_PATH}" \
    --progress \
    --stats 5s \
    --filter '+ *.xlsx' \
    --filter '+ *.xls' \
    --filter '+ *.pdf' \
    --filter '- *'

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
    echo "  ./sync_slep_interactivo.sh"
else
    echo ""
    echo -e "${RED}✗ Error en la sincronización${NC}"
    exit 1
fi

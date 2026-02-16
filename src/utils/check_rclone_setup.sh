#!/bin/bash
###############################################################################
# Verificación de Configuración rclone
###############################################################################
# Verifica que rclone esté correctamente configurado para sincronización
# Uso: ./check_rclone_setup.sh
###############################################################################

# Colores
GREEN='\033[0;32m'
RED='\033[0;31m'
YELLOW='\033[1;33m'
BLUE='\033[0;34m'
NC='\033[0m'

# ===== RUTAS DINÁMICAS =====
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"

echo -e "${BLUE}═══════════════════════════════════════════════${NC}"
echo -e "${BLUE}Verificación de Configuración rclone${NC}"
echo -e "${BLUE}Proyecto: ${PROJECT_ROOT}${NC}"
echo -e "${BLUE}═══════════════════════════════════════════════${NC}"
echo ""

# Contador de checks
total=0
passed=0

# 1. Verificar que rclone esté instalado
echo -n "1. rclone instalado: "
total=$((total+1))
if command -v rclone &> /dev/null; then
    echo -e "${GREEN}✓${NC}"
    passed=$((passed+1))
    version=$(rclone version | head -1)
    echo "   Versión: $version"
else
    echo -e "${RED}✗${NC}"
    echo "   Instala con: curl https://rclone.org/install.sh | sudo bash"
fi
echo ""

# 2. Verificar que jq esté instalado
echo -n "2. jq instalado: "
total=$((total+1))
if command -v jq &> /dev/null; then
    echo -e "${GREEN}✓${NC}"
    passed=$((passed+1))
    echo "   Versión: $(jq --version)"
else
    echo -e "${RED}✗${NC}"
    echo "   Instala con: sudo apt install jq"
fi
echo ""

# 3. Verificar configuración de rclone
echo -n "3. Archivo de configuración rclone existe: "
total=$((total+1))
if [ -f ~/.config/rclone/rclone.conf ]; then
    echo -e "${GREEN}✓${NC}"
    passed=$((passed+1))
    echo "   Ubicación: ~/.config/rclone/rclone.conf"

    # Verificar permisos
    perms=$(stat -c %a ~/.config/rclone/rclone.conf)
    if [ "$perms" = "600" ]; then
        echo -e "   Permisos: ${GREEN}✓ 600 (seguro)${NC}"
    else
        echo -e "   Permisos: ${YELLOW}⚠ $perms (recomendado: 600)${NC}"
        echo "   Ejecuta: chmod 600 ~/.config/rclone/rclone.conf"
    fi
else
    echo -e "${RED}✗${NC}"
    echo "   Ejecuta: rclone config"
fi
echo ""

# 4. Listar remotes configurados
echo "4. Remotes configurados:"
total=$((total+1))
remotes=$(rclone listremotes 2>/dev/null)
if [ -n "$remotes" ]; then
    echo -e "${GREEN}✓${NC}"
    passed=$((passed+1))
    echo "$remotes" | while read -r remote; do
        echo "   → $remote"
    done
else
    echo -e "${RED}✗ No hay remotes configurados${NC}"
    echo "   Ejecuta: rclone config"
fi
echo ""

# 5. Verificar config.json del proyecto
echo "5. Configuración del proyecto:"
total=$((total+1))
CONFIG_FILE="${PROJECT_ROOT}/config.json"
if [ -f "$CONFIG_FILE" ]; then
    echo -e "   config.json: ${GREEN}✓${NC}"
    passed=$((passed+1))

    if command -v jq &> /dev/null; then
        remote_name=$(jq -r '.sync.remote_name // empty' "$CONFIG_FILE" 2>/dev/null)
        if [ -n "$remote_name" ]; then
            echo -e "   Sección sync: ${GREEN}✓${NC}"
            echo "   Remote name: $remote_name"
        else
            echo -e "   Sección sync: ${RED}✗ No encontrada en config.json${NC}"
        fi
    fi
else
    echo -e "   config.json: ${RED}✗ No encontrado${NC}"
    echo "   Copia: cp config.example.json config.json"
fi
echo ""

# 6. Verificar conectividad (si existe remote)
if [ -n "$remotes" ]; then
    echo "6. Prueba de conectividad:"
    total=$((total+1))

    first_remote=$(echo "$remotes" | head -1)

    echo -n "   Probando conexión a $first_remote "
    if rclone lsd "$first_remote" &> /dev/null; then
        echo -e "${GREEN}✓${NC}"
        passed=$((passed+1))
    else
        echo -e "${RED}✗${NC}"
        echo "   No se pudo conectar. Verifica tu autenticación."
        echo "   Ejecuta: rclone config reconnect $first_remote"
    fi
    echo ""
fi

# 7. Verificar scripts de sincronización
echo "7. Scripts de sincronización:"
total=$((total+1))

scripts_found=0
for script in sync_drive_auto.sh sync_drive_to_local.sh sync_slep_interactivo.sh prueba_sync.sh; do
    script_path="${SCRIPT_DIR}/${script}"
    if [ -f "$script_path" ]; then
        if [ -x "$script_path" ]; then
            echo -e "   ${script}: ${GREEN}✓${NC}"
        else
            echo -e "   ${script}: ${YELLOW}✓ (no ejecutable)${NC}"
            echo "     Ejecuta: chmod +x ${script_path}"
        fi
        scripts_found=$((scripts_found + 1))
    else
        echo -e "   ${script}: ${RED}✗ No encontrado${NC}"
    fi
done

if [ "$scripts_found" -gt 0 ]; then
    passed=$((passed+1))
fi
echo ""

# 8. Verificar archivo de filtros
echo "8. Archivo de filtros:"
total=$((total+1))
FILTER_FILE="${PROJECT_ROOT}/src/filter-rules.txt"
if [ -f "$FILTER_FILE" ]; then
    echo -e "   ${GREEN}✓${NC} ${FILTER_FILE}"
    passed=$((passed+1))
else
    echo -e "   ${YELLOW}⚠ No encontrado: ${FILTER_FILE}${NC}"
fi
echo ""

# 9. Verificar carpeta de logs
echo "9. Carpeta de logs:"
total=$((total+1))
LOGS_DIR="${PROJECT_ROOT}/logs"
if [ -d "$LOGS_DIR" ]; then
    echo -e "   ${GREEN}✓${NC} ${LOGS_DIR}/"
    passed=$((passed+1))

    log_count=$(find "$LOGS_DIR" -name "*.log" 2>/dev/null | wc -l)
    if [ "$log_count" -gt 0 ]; then
        echo "   Archivos de log: $log_count"
    fi
else
    echo -e "   ${YELLOW}⚠${NC} No existe"
    echo "   Crea: mkdir -p ${LOGS_DIR}"
fi
echo ""

# Resumen
echo -e "${BLUE}═══════════════════════════════════════════════${NC}"
echo -e "${BLUE}RESUMEN${NC}"
echo -e "${BLUE}═══════════════════════════════════════════════${NC}"

percentage=$((passed * 100 / total))
echo "Checks pasados: $passed/$total ($percentage%)"
echo ""

if [ $percentage -eq 100 ]; then
    echo -e "${GREEN}✓ Configuración completa!${NC}"
    echo ""
    echo "Prueba la sincronización con:"
    echo "  bash ${SCRIPT_DIR}/prueba_sync.sh"
elif [ $percentage -ge 60 ]; then
    echo -e "${YELLOW}⚠ Configuración funcional pero incompleta${NC}"
    echo ""
    echo "Revisa los items marcados en amarillo arriba"
else
    echo -e "${RED}✗ Configuración incompleta${NC}"
    echo ""
    echo "Pasos sugeridos:"
    echo "  1. Instala rclone: curl https://rclone.org/install.sh | sudo bash"
    echo "  2. Instala jq: sudo apt install jq"
    echo "  3. Configura rclone: rclone config"
    echo "  4. Copia config: cp config.example.json config.json"
    echo "  5. Haz ejecutables los scripts: chmod +x ${SCRIPT_DIR}/sync_*.sh"
fi

echo ""

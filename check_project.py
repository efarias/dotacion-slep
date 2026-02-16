#!/usr/bin/env python3
"""
Script de Verificación - Proyecto Techo Horario SLEP
====================================================
Verifica que el proyecto esté correctamente configurado.

Uso: python check_project.py
"""

import os
import sys
from pathlib import Path
import json

class Colors:
    GREEN = '\033[92m'
    YELLOW = '\033[93m'
    RED = '\033[91m'
    BLUE = '\033[94m'
    ENDC = '\033[0m'
    BOLD = '\033[1m'

def check_mark(condition):
    if condition:
        return f"{Colors.GREEN}✓{Colors.ENDC}"
    else:
        return f"{Colors.RED}✗{Colors.ENDC}"

def warning_mark():
    return f"{Colors.YELLOW}⚠{Colors.ENDC}"

print(f"{Colors.BOLD}{Colors.BLUE}")
print("=" * 60)
print("Verificación de Proyecto - Techo Horario SLEP Chinchorro")
print("=" * 60)
print(f"{Colors.ENDC}\n")

# Contadores
total_checks = 0
passed_checks = 0
warnings = 0

# ===== 1. ESTRUCTURA DE CARPETAS =====
print(f"{Colors.BOLD}1. Estructura de Carpetas{Colors.ENDC}")

required_folders = {
    "src": "Código fuente",
    "src/utils": "Módulos de utilidades",
    "templates": "Plantillas DOCX",
    "data": "Datos de entrada",
    "data/establecimientos": "Planillas por establecimiento",
    "data/jardines": "Planillas jardines infantiles",
    "data/maestros": "Archivos maestros",
    "data/consolidados": "Consolidados de raíz",
    "data/consolidados_gp": "Consolidados GP",
    "output": "Archivos generados",
    "backups": "Respaldos",
    "logs": "Archivos de log"
}

for folder, description in required_folders.items():
    total_checks += 1
    exists = Path(folder).exists()
    if exists:
        passed_checks += 1
    print(f"  {check_mark(exists)} {folder:20} - {description}")

print()

# ===== 2. ARCHIVOS CLAVE =====
print(f"{Colors.BOLD}2. Archivos Clave{Colors.ENDC}")

key_files = {
    ".gitignore": "Configuración Git (crítico)",
    "config.json": "Configuración local",
    "config.example.json": "Ejemplo de configuración",
    "requirements.txt": "Dependencias Python",
    "backup_data.py": "Script de backup",
    "README.md": "Documentación"
}

for file, description in key_files.items():
    total_checks += 1
    exists = Path(file).exists()
    
    if file == "config.json" and not exists:
        print(f"  {warning_mark()} {file:25} - {description} (crea desde config.example.json)")
        warnings += 1
    else:
        if exists:
            passed_checks += 1
        print(f"  {check_mark(exists)} {file:25} - {description}")

print()

# ===== 3. CONFIGURACIÓN =====
print(f"{Colors.BOLD}3. Configuración{Colors.ENDC}")

config_path = Path("config.json")
if config_path.exists():
    total_checks += 1
    try:
        with open(config_path, 'r', encoding='utf-8') as f:
            config = json.load(f)
        print(f"  {check_mark(True)} config.json es JSON válido")
        passed_checks += 1
        
        # Verificar rutas clave en config
        if "rutas" in config:
            total_checks += 1
            passed_checks += 1
            print(f"  {check_mark(True)} Sección 'rutas' encontrada")

            # Mostrar rutas configuradas
            for key, value in config.get("rutas", {}).items():
                print(f"      → {key}: {value}")
        else:
            total_checks += 1
            print(f"  {check_mark(False)} Falta sección 'rutas' en config.json")

        # Verificar sección sync
        if "sync" in config:
            total_checks += 1
            passed_checks += 1
            print(f"  {check_mark(True)} Sección 'sync' encontrada")
            sync_cfg = config["sync"]
            print(f"      → remote_name: {sync_cfg.get('remote_name', 'NO DEFINIDO')}")
            print(f"      → remote_path: '{sync_cfg.get('remote_path', 'NO DEFINIDO')}'")
            print(f"      → filtros: {sync_cfg.get('filtros', 'NO DEFINIDO')}")
        else:
            total_checks += 1
            print(f"  {check_mark(False)} Falta sección 'sync' en config.json")
            
    except json.JSONDecodeError:
        total_checks += 1
        print(f"  {check_mark(False)} config.json tiene errores de sintaxis JSON")
else:
    print(f"  {warning_mark()} config.json no existe - copia desde config.example.json")
    warnings += 1

print()

# ===== 4. SCRIPTS PYTHON =====
print(f"{Colors.BOLD}4. Scripts Python{Colors.ENDC}")

python_scripts = [
    "backup_data.py",
    "setup_project.py"
]

for script in python_scripts:
    total_checks += 1
    script_path = Path(script)
    exists = script_path.exists()
    if exists:
        passed_checks += 1
        # Verificar si es ejecutable
        is_executable = os.access(script_path, os.X_OK)
        exec_status = "ejecutable" if is_executable else "no ejecutable"
        print(f"  {check_mark(exists)} {script:25} ({exec_status})")
    else:
        print(f"  {check_mark(exists)} {script}")

print()

# ===== 5. DEPENDENCIAS PYTHON =====
print(f"{Colors.BOLD}5. Dependencias Python{Colors.ENDC}")

try:
    import pandas
    total_checks += 1
    passed_checks += 1
    print(f"  {check_mark(True)} pandas instalado (versión {pandas.__version__})")
except ImportError:
    total_checks += 1
    print(f"  {check_mark(False)} pandas NO instalado")

try:
    import openpyxl
    total_checks += 1
    passed_checks += 1
    print(f"  {check_mark(True)} openpyxl instalado (versión {openpyxl.__version__})")
except ImportError:
    total_checks += 1
    print(f"  {check_mark(False)} openpyxl NO instalado")

try:
    from docx import Document
    total_checks += 1
    passed_checks += 1
    print(f"  {check_mark(True)} python-docx instalado")
except ImportError:
    total_checks += 1
    print(f"  {check_mark(False)} python-docx NO instalado")

print()

# ===== 5b. DEPENDENCIAS DE SISTEMA =====
print(f"{Colors.BOLD}5b. Dependencias de Sistema{Colors.ENDC}")

total_checks += 1
jq_installed = os.system("command -v jq > /dev/null 2>&1") == 0
if jq_installed:
    passed_checks += 1
print(f"  {check_mark(jq_installed)} jq instalado (requerido por scripts de sync)")
if not jq_installed:
    print(f"      Instala con: sudo apt install jq")

total_checks += 1
rclone_installed = os.system("command -v rclone > /dev/null 2>&1") == 0
if rclone_installed:
    passed_checks += 1
print(f"  {check_mark(rclone_installed)} rclone instalado (requerido para sincronización)")

print()

# ===== 6. DATOS =====
print(f"{Colors.BOLD}6. Datos y Plantillas{Colors.ENDC}")

data_path = Path("data/establecimientos")
total_checks += 1
if data_path.exists():
    passed_checks += 1
    num_establecimientos = len([x for x in data_path.iterdir() if x.is_dir()])
    print(f"  {check_mark(True)} Carpeta de establecimientos ({num_establecimientos} carpetas)")
else:
    print(f"  {check_mark(False)} No hay carpeta data/establecimientos/")

templates_path = Path("templates")
total_checks += 1
if templates_path.exists():
    num_templates = len(list(templates_path.glob("*.docx")))
    if num_templates > 0:
        passed_checks += 1
        print(f"  {check_mark(True)} Plantillas DOCX encontradas ({num_templates} archivos)")
    else:
        print(f"  {warning_mark()} Carpeta templates/ existe pero está vacía")
        warnings += 1
else:
    print(f"  {check_mark(False)} No hay carpeta templates/")

print()

# ===== 7. GIT =====
print(f"{Colors.BOLD}7. Control de Versiones (Git){Colors.ENDC}")

git_folder = Path(".git")
total_checks += 1
if git_folder.exists():
    passed_checks += 1
    print(f"  {check_mark(True)} Repositorio Git inicializado")
    
    # Verificar que .gitignore funcione
    gitignore = Path(".gitignore")
    if gitignore.exists():
        with open(gitignore, 'r') as f:
            content = f.read()
            
        total_checks += 2
        has_xlsx = "*.xlsx" in content or ".xlsx" in content
        has_data = "data/" in content
        
        if has_xlsx:
            passed_checks += 1
        if has_data:
            passed_checks += 1
            
        print(f"  {check_mark(has_xlsx)} .gitignore ignora archivos Excel (*.xlsx)")
        print(f"  {check_mark(has_data)} .gitignore ignora carpeta data/")
else:
    print(f"  {check_mark(False)} Git no inicializado (ejecuta: git init)")

print()

# ===== RESUMEN =====
print(f"{Colors.BOLD}{'=' * 60}{Colors.ENDC}")
print(f"{Colors.BOLD}RESUMEN{Colors.ENDC}")
print(f"{Colors.BOLD}{'=' * 60}{Colors.ENDC}")

percentage = (passed_checks / total_checks * 100) if total_checks > 0 else 0

print(f"Verificaciones pasadas: {passed_checks}/{total_checks} ({percentage:.1f}%)")
print(f"Advertencias: {warnings}")

print()

if percentage == 100 and warnings == 0:
    print(f"{Colors.GREEN}{Colors.BOLD}✓ Proyecto perfectamente configurado!{Colors.ENDC}")
elif percentage >= 80:
    print(f"{Colors.YELLOW}{Colors.BOLD}⚠ Proyecto casi listo, revisa las advertencias{Colors.ENDC}")
else:
    print(f"{Colors.RED}{Colors.BOLD}✗ Proyecto requiere configuración adicional{Colors.ENDC}")
    print(f"\n{Colors.BOLD}Pasos sugeridos:{Colors.ENDC}")
    print(f"  1. Ejecuta: python setup_project.py")
    print(f"  2. Copia: cp config.example.json config.json")
    print(f"  3. Instala dependencias: pip install -r requirements.txt")
    print(f"  4. Copia plantillas DOCX a templates/")
    print(f"  5. Copia planillas Excel a data/establecimientos/")

print()

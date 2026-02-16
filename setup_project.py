#!/usr/bin/env python3
"""
Setup del Proyecto - Techo Horario SLEP Chinchorro
==================================================
Script para inicializar la estructura de carpetas y archivos del proyecto.

Autor: Eduardo Farías Reyes
Uso: python setup_project.py
"""

import os
from pathlib import Path
import shutil
import sys

# Colores para terminal
class Colors:
    GREEN = '\033[92m'
    YELLOW = '\033[93m'
    RED = '\033[91m'
    BLUE = '\033[94m'
    ENDC = '\033[0m'
    BOLD = '\033[1m'

def print_success(msg):
    print(f"{Colors.GREEN}✓{Colors.ENDC} {msg}")

def print_warning(msg):
    print(f"{Colors.YELLOW}⚠{Colors.ENDC} {msg}")

def print_error(msg):
    print(f"{Colors.RED}✗{Colors.ENDC} {msg}")

def print_info(msg):
    print(f"{Colors.BLUE}ℹ{Colors.ENDC} {msg}")

def print_header(msg):
    print(f"\n{Colors.BOLD}{Colors.BLUE}{'=' * 60}{Colors.ENDC}")
    print(f"{Colors.BOLD}{Colors.BLUE}{msg}{Colors.ENDC}")
    print(f"{Colors.BOLD}{Colors.BLUE}{'=' * 60}{Colors.ENDC}\n")


def create_directory_structure():
    """Crea la estructura de carpetas del proyecto"""
    
    print_header("Creando estructura de carpetas")
    
    # Estructura de carpetas a crear
    folders = [
        # Código fuente (versionado)
        "src",
        "src/utils",
        
        # Plantillas (versionado)
        "templates",
        
        # Datos (NO versionado)
        "data",
        "data/establecimientos",
        "data/jardines",
        "data/maestros",
        "data/consolidados",
        "data/consolidados_gp",

        # Outputs (NO versionado)
        "output",
        "output/consolidados",
        "output/resoluciones",
        "output/resoluciones/contratos",
        "output/resoluciones/despidos",
        
        # Backups (NO versionado)
        "backups",
        
        # Logs (NO versionado)
        "logs",
        
        # Tests (versionado)
        "tests",
        
        # Documentación (versionado)
        "docs"
    ]
    
    created_count = 0
    existed_count = 0
    
    for folder in folders:
        folder_path = Path(folder)
        if not folder_path.exists():
            folder_path.mkdir(parents=True, exist_ok=True)
            print_success(f"Carpeta creada: {folder}/")
            created_count += 1
        else:
            print_warning(f"Ya existe: {folder}/")
            existed_count += 1
    
    print(f"\n{Colors.BOLD}Resumen:{Colors.ENDC}")
    print(f"  Carpetas creadas: {created_count}")
    print(f"  Ya existían: {existed_count}")


def create_placeholder_files():
    """Crea archivos .gitkeep y README en carpetas vacías"""
    
    print_header("Creando archivos placeholder")
    
    # Carpetas que necesitan .gitkeep para ser trackeadas por Git
    gitkeep_folders = [
        "src/utils",
        "templates",
        "tests",
        "docs"
    ]
    
    for folder in gitkeep_folders:
        gitkeep_path = Path(folder) / ".gitkeep"
        if not gitkeep_path.exists():
            gitkeep_path.touch()
            print_success(f"Creado: {gitkeep_path}")
    
    # README para carpeta data (explicar qué va ahí)
    data_readme = Path("data") / "README.md"
    if not data_readme.exists():
        with open(data_readme, 'w', encoding='utf-8') as f:
            f.write("""# Carpeta de Datos

Esta carpeta contiene las planillas Excel de los establecimientos.

## ⚠️ IMPORTANTE

Esta carpeta está en `.gitignore` y NO debe versionarse en Git.

## Estructura esperada

```
data/
├── establecimientos/
│   ├── establecimiento_01/
│   │   ├── planilla_docentes.xlsx
│   │   ├── planilla_asistentes.xlsx
│   │   └── planilla_junji.xlsx
│   ├── establecimiento_02/
│   │   └── ...
│   └── ...
└── README.md (este archivo)
```

## Respaldo

Usa el script `backup_data.py` para respaldar esta carpeta regularmente.
""")
        print_success(f"Creado: {data_readme}")


def create_requirements_file():
    """Crea el archivo requirements.txt si no existe"""
    
    print_header("Creando requirements.txt")
    
    requirements_path = Path("requirements.txt")
    
    if requirements_path.exists():
        print_warning("requirements.txt ya existe")
        return
    
    requirements_content = """# Proyecto Techo Horario SLEP Chinchorro
# Dependencias Python

# Procesamiento de datos
pandas>=2.0.0
numpy>=1.24.0
openpyxl>=3.1.0

# Generación de documentos
python-docx>=0.8.11
reportlab>=4.0.0

# Validaciones
rut-chile>=1.0.0

# Utilidades
python-dateutil>=2.8.2
pytz>=2023.3

# CLI y logging
click>=8.1.0
colorama>=0.4.6

# Testing (opcional)
pytest>=7.4.0
pytest-cov>=4.1.0
"""
    
    with open(requirements_path, 'w', encoding='utf-8') as f:
        f.write(requirements_content)
    
    print_success("requirements.txt creado")
    print_info("Instala las dependencias con: pip install -r requirements.txt")


def create_gitignore_file():
    """Verifica o crea el archivo .gitignore"""
    
    print_header("Verificando .gitignore")
    
    gitignore_path = Path(".gitignore")
    
    if gitignore_path.exists():
        print_warning(".gitignore ya existe")
        print_info("Verifica que incluya: data/, *.xlsx, output/, backups/, logs/")
    else:
        print_error(".gitignore NO encontrado")
        print_info("Usa el archivo .gitignore proporcionado en el repositorio")


def create_config_example():
    """Verifica el archivo config.example.json"""
    
    print_header("Verificando configuración")
    
    config_example = Path("config.example.json")
    config_local = Path("config.json")
    
    if config_example.exists():
        print_success("config.example.json encontrado")
        
        if not config_local.exists():
            print_warning("config.json NO existe")
            print_info("Copia config.example.json a config.json:")
            print_info("  cp config.example.json config.json")
            print_info("Luego edita config.json con tus rutas locales")
        else:
            print_success("config.json existe")
    else:
        print_error("config.example.json NO encontrado")


def create_sample_scripts():
    """Crea scripts de ejemplo básicos"""
    
    print_header("Creando scripts de ejemplo")
    
    # Script de utilidades básicas
    utils_init = Path("src/utils/__init__.py")
    if not utils_init.exists():
        utils_init.touch()
        print_success("Creado: src/utils/__init__.py")
    
    # Script de validaciones básico
    validaciones_script = Path("src/utils/validaciones.py")
    if not validaciones_script.exists():
        with open(validaciones_script, 'w', encoding='utf-8') as f:
            f.write('''"""
Módulo de validaciones para datos del techo horario
"""

def validar_rut_chileno(rut: str) -> bool:
    """
    Valida formato y dígito verificador de RUT chileno.
    
    Args:
        rut: RUT en formato XX.XXX.XXX-X o XXXXXXXX-X
        
    Returns:
        True si el RUT es válido, False en caso contrario
    """
    # Implementación pendiente
    # Usar librería rut-chile o implementar algoritmo
    pass


def validar_horas(horas: float, max_horas: int = 44) -> bool:
    """
    Valida que las horas estén en rango válido.
    
    Args:
        horas: Cantidad de horas
        max_horas: Máximo de horas permitidas
        
    Returns:
        True si las horas son válidas
    """
    return 0 <= horas <= max_horas
''')
        print_success("Creado: src/utils/validaciones.py")


def print_next_steps():
    """Imprime los siguientes pasos después del setup"""
    
    print_header("Setup completado ✓")
    
    print(f"{Colors.BOLD}Siguientes pasos:{Colors.ENDC}\n")
    
    steps = [
        ("1", "Copiar configuración", "cp config.example.json config.json"),
        ("2", "Editar configuración", "nano config.json  # o tu editor preferido"),
        ("3", "Crear entorno virtual", "python3 -m venv venv"),
        ("4", "Activar entorno virtual", "source venv/bin/activate  # Linux/macOS"),
        ("5", "Instalar dependencias", "pip install -r requirements.txt"),
        ("6", "Copiar planillas Excel", "Copiar planillas a data/establecimientos/"),
        ("7", "Copiar plantillas DOCX", "Copiar plantillas a templates/"),
        ("8", "Ejecutar script", "python src/consolidar_docentes.py"),
    ]
    
    for num, desc, cmd in steps:
        print(f"{Colors.BOLD}{num}.{Colors.ENDC} {desc}")
        print(f"   {Colors.BLUE}{cmd}{Colors.ENDC}\n")
    
    print(f"{Colors.BOLD}Recursos:{Colors.ENDC}")
    print(f"  📖 README.md - Documentación completa")
    print(f"  💾 backup_data.py - Script de respaldo")
    print(f"  🔧 config.example.json - Plantilla de configuración")


def main():
    """Función principal"""
    
    print(f"{Colors.BOLD}{Colors.BLUE}")
    print("""
╔═══════════════════════════════════════════════════════════════╗
║  Setup - Proyecto Techo Horario SLEP Chinchorro              ║
║  Autor: Eduardo Farías Reyes                                  ║
╚═══════════════════════════════════════════════════════════════╝
    """)
    print(f"{Colors.ENDC}")
    
    try:
        # Ejecutar pasos de setup
        create_directory_structure()
        create_placeholder_files()
        create_requirements_file()
        create_gitignore_file()
        create_config_example()
        create_sample_scripts()
        
        # Mostrar próximos pasos
        print_next_steps()
        
        return 0
        
    except Exception as e:
        print_error(f"Error durante el setup: {e}")
        import traceback
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    sys.exit(main())

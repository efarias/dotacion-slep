#!/usr/bin/env python3
"""
Backup Automático - Proyecto Techo Horario SLEP Chinchorro
==========================================================
Script para realizar respaldos (backups) automáticos de las planillas Excel
y datos sensibles del proyecto de techo horario.

Autor: Eduardo Farías Reyes
Fecha: Febrero 2026
Uso: python backup_data.py [--compress] [--keep-days N]
"""

import os
import sys
import shutil
import argparse
import logging
from datetime import datetime, timedelta
from pathlib import Path
import zipfile
import json

# ===== CONFIGURACIÓN =====
class BackupConfig:
    """Configuración centralizada del sistema de backup"""
    
    # Carpetas a respaldar
    FOLDERS_TO_BACKUP = [
        "data",
        "datos", 
        "planillas",
        "establecimientos"
    ]
    
    # Carpeta destino de backups
    BACKUP_DIR = "backups"
    
    # Días de retención de backups (por defecto 30)
    RETENTION_DAYS = 30
    
    # Tamaño máximo de backup sin advertencia (en MB)
    MAX_SIZE_WARNING = 500
    
    # Archivo de log
    LOG_FILE = "backup.log"
    
    # Archivo de configuración (opcional)
    CONFIG_FILE = "backup_config.json"


# ===== CONFIGURACIÓN DE LOGGING =====
def setup_logging(log_file: str = BackupConfig.LOG_FILE) -> logging.Logger:
    """
    Configura el sistema de logging para el backup.
    
    Args:
        log_file: Ruta del archivo de log
        
    Returns:
        Logger configurado
    """
    logger = logging.getLogger('BackupTechoHorario')
    logger.setLevel(logging.INFO)
    
    # Handler para archivo
    file_handler = logging.FileHandler(log_file, encoding='utf-8')
    file_handler.setLevel(logging.INFO)
    
    # Handler para consola
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    
    # Formato de log
    formatter = logging.Formatter(
        '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )
    
    file_handler.setFormatter(formatter)
    console_handler.setFormatter(formatter)
    
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    
    return logger


# ===== FUNCIONES DE UTILIDAD =====
def get_folder_size(folder_path: Path) -> int:
    """
    Calcula el tamaño total de una carpeta en bytes.
    
    Args:
        folder_path: Ruta de la carpeta
        
    Returns:
        Tamaño en bytes
    """
    total_size = 0
    try:
        for dirpath, dirnames, filenames in os.walk(folder_path):
            for filename in filenames:
                filepath = os.path.join(dirpath, filename)
                if os.path.exists(filepath):
                    total_size += os.path.getsize(filepath)
    except Exception as e:
        logger = logging.getLogger('BackupTechoHorario')
        logger.warning(f"Error calculando tamaño de {folder_path}: {e}")
    
    return total_size


def format_bytes(bytes_size: int) -> str:
    """
    Formatea bytes a formato legible (KB, MB, GB).
    
    Args:
        bytes_size: Tamaño en bytes
        
    Returns:
        String formateado (ej: "150.5 MB")
    """
    for unit in ['B', 'KB', 'MB', 'GB', 'TB']:
        if bytes_size < 1024.0:
            return f"{bytes_size:.2f} {unit}"
        bytes_size /= 1024.0
    return f"{bytes_size:.2f} PB"


def load_custom_config() -> dict:
    """
    Carga configuración personalizada desde archivo JSON si existe.
    
    Returns:
        Diccionario con configuración personalizada o vacío
    """
    config_path = Path(BackupConfig.CONFIG_FILE)
    if config_path.exists():
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception as e:
            logger = logging.getLogger('BackupTechoHorario')
            logger.warning(f"No se pudo cargar {BackupConfig.CONFIG_FILE}: {e}")
    return {}


# ===== FUNCIÓN PRINCIPAL DE BACKUP =====
def create_backup(compress: bool = False, 
                 retention_days: int = BackupConfig.RETENTION_DAYS) -> bool:
    """
    Crea un backup de las carpetas configuradas.
    
    Args:
        compress: Si True, comprime el backup en archivo ZIP
        retention_days: Días de retención de backups antiguos
        
    Returns:
        True si el backup fue exitoso, False en caso contrario
    """
    logger = logging.getLogger('BackupTechoHorario')
    
    # Timestamp para el backup
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_name = f"backup_techo_horario_{timestamp}"
    
    # Crear directorio de backups si no existe
    backup_base_dir = Path(BackupConfig.BACKUP_DIR)
    backup_base_dir.mkdir(exist_ok=True)
    
    # Cargar configuración personalizada
    custom_config = load_custom_config()
    folders_to_backup = custom_config.get('folders_to_backup', 
                                          BackupConfig.FOLDERS_TO_BACKUP)
    
    logger.info("=" * 60)
    logger.info(f"Iniciando backup: {backup_name}")
    logger.info("=" * 60)
    
    # Verificar que existan carpetas para respaldar
    existing_folders = []
    for folder_name in folders_to_backup:
        folder_path = Path(folder_name)
        if folder_path.exists() and folder_path.is_dir():
            existing_folders.append(folder_path)
            size = get_folder_size(folder_path)
            logger.info(f"✓ Carpeta encontrada: {folder_name} ({format_bytes(size)})")
        else:
            logger.warning(f"✗ Carpeta no encontrada: {folder_name}")
    
    if not existing_folders:
        logger.error("No se encontraron carpetas para respaldar. Abortando.")
        return False
    
    # Calcular tamaño total
    total_size = sum(get_folder_size(f) for f in existing_folders)
    logger.info(f"Tamaño total a respaldar: {format_bytes(total_size)}")
    
    # Advertencia si el tamaño es muy grande
    if total_size > BackupConfig.MAX_SIZE_WARNING * 1024 * 1024:
        logger.warning(f"⚠ El backup supera {BackupConfig.MAX_SIZE_WARNING} MB")
    
    try:
        if compress:
            # ===== BACKUP COMPRIMIDO (ZIP) =====
            zip_path = backup_base_dir / f"{backup_name}.zip"
            logger.info(f"Creando backup comprimido: {zip_path}")
            
            with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
                for folder in existing_folders:
                    logger.info(f"Comprimiendo: {folder}")
                    for root, dirs, files in os.walk(folder):
                        for file in files:
                            file_path = Path(root) / file
                            arcname = file_path.relative_to(Path.cwd())
                            zipf.write(file_path, arcname)
                            
            final_size = zip_path.stat().st_size
            compression_ratio = (1 - final_size / total_size) * 100 if total_size > 0 else 0
            
            logger.info(f"✓ Backup comprimido creado: {format_bytes(final_size)}")
            logger.info(f"  Ratio de compresión: {compression_ratio:.1f}%")
            
        else:
            # ===== BACKUP SIN COMPRIMIR (CARPETA) =====
            backup_dir = backup_base_dir / backup_name
            logger.info(f"Creando backup en carpeta: {backup_dir}")
            
            for folder in existing_folders:
                dest_folder = backup_dir / folder.name
                logger.info(f"Copiando: {folder} → {dest_folder}")
                shutil.copytree(folder, dest_folder, dirs_exist_ok=True)
                
            logger.info(f"✓ Backup creado exitosamente")
        
        # ===== LIMPIEZA DE BACKUPS ANTIGUOS =====
        cleanup_old_backups(retention_days)
        
        logger.info("=" * 60)
        logger.info(f"Backup completado exitosamente: {backup_name}")
        logger.info("=" * 60)
        
        return True
        
    except Exception as e:
        logger.error(f"✗ Error durante el backup: {e}", exc_info=True)
        return False


def cleanup_old_backups(retention_days: int):
    """
    Elimina backups más antiguos que el período de retención.
    
    Args:
        retention_days: Número de días a mantener los backups
    """
    logger = logging.getLogger('BackupTechoHorario')
    
    if retention_days <= 0:
        logger.info("Limpieza de backups antiguos deshabilitada (retention_days <= 0)")
        return
    
    backup_dir = Path(BackupConfig.BACKUP_DIR)
    if not backup_dir.exists():
        return
    
    cutoff_date = datetime.now() - timedelta(days=retention_days)
    logger.info(f"Eliminando backups anteriores a: {cutoff_date.strftime('%Y-%m-%d')}")
    
    deleted_count = 0
    deleted_size = 0
    
    # Buscar backups antiguos (carpetas y archivos ZIP)
    for item in backup_dir.iterdir():
        if item.name.startswith("backup_techo_horario_"):
            try:
                # Extraer fecha del nombre
                date_str = item.name.replace("backup_techo_horario_", "").replace(".zip", "")
                backup_date = datetime.strptime(date_str.split("_")[0], "%Y%m%d")
                
                if backup_date < cutoff_date:
                    if item.is_file():
                        size = item.stat().st_size
                        item.unlink()
                    else:
                        size = get_folder_size(item)
                        shutil.rmtree(item)
                    
                    deleted_count += 1
                    deleted_size += size
                    logger.info(f"  Eliminado: {item.name} ({format_bytes(size)})")
                    
            except Exception as e:
                logger.warning(f"No se pudo eliminar {item.name}: {e}")
    
    if deleted_count > 0:
        logger.info(f"✓ Backups eliminados: {deleted_count} ({format_bytes(deleted_size)} liberados)")
    else:
        logger.info("No hay backups antiguos para eliminar")


# ===== FUNCIÓN DE LISTA DE BACKUPS =====
def list_backups():
    """Lista todos los backups existentes con sus detalles"""
    logger = logging.getLogger('BackupTechoHorario')
    backup_dir = Path(BackupConfig.BACKUP_DIR)
    
    if not backup_dir.exists():
        logger.info("No existen backups todavía")
        return
    
    backups = []
    for item in sorted(backup_dir.iterdir(), reverse=True):
        if item.name.startswith("backup_techo_horario_"):
            if item.is_file():
                size = item.stat().st_size
                tipo = "ZIP"
            else:
                size = get_folder_size(item)
                tipo = "Carpeta"
            
            modified_time = datetime.fromtimestamp(item.stat().st_mtime)
            backups.append((item.name, tipo, size, modified_time))
    
    if backups:
        logger.info("=" * 80)
        logger.info(f"Backups disponibles ({len(backups)}):")
        logger.info("=" * 80)
        for name, tipo, size, modified in backups:
            logger.info(f"{name:50} | {tipo:8} | {format_bytes(size):12} | {modified.strftime('%Y-%m-%d %H:%M')}")
        logger.info("=" * 80)
    else:
        logger.info("No hay backups disponibles")


# ===== CREAR ARCHIVO DE CONFIGURACIÓN EJEMPLO =====
def create_example_config():
    """Crea un archivo de configuración de ejemplo"""
    example_config = {
        "folders_to_backup": [
            "data",
            "planillas",
            "establecimientos"
        ],
        "backup_dir": "backups",
        "retention_days": 30,
        "max_size_warning_mb": 500,
        "compress_by_default": False
    }
    
    config_file = "backup_config.example.json"
    with open(config_file, 'w', encoding='utf-8') as f:
        json.dump(example_config, f, indent=2, ensure_ascii=False)
    
    print(f"✓ Archivo de ejemplo creado: {config_file}")
    print(f"  Copia a '{BackupConfig.CONFIG_FILE}' y personaliza según necesites")


# ===== MAIN =====
def main():
    """Función principal con parseo de argumentos CLI"""
    parser = argparse.ArgumentParser(
        description='Backup automático de datos - Proyecto Techo Horario SLEP',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Ejemplos de uso:
  python backup_data.py                    # Backup simple sin comprimir
  python backup_data.py --compress         # Backup comprimido en ZIP
  python backup_data.py --keep-days 60     # Mantener backups por 60 días
  python backup_data.py --list             # Listar backups existentes
  python backup_data.py --create-config    # Crear archivo de configuración ejemplo
        """
    )
    
    parser.add_argument(
        '--compress', '-c',
        action='store_true',
        help='Comprimir el backup en archivo ZIP'
    )
    
    parser.add_argument(
        '--keep-days', '-k',
        type=int,
        default=BackupConfig.RETENTION_DAYS,
        metavar='N',
        help=f'Días de retención de backups (default: {BackupConfig.RETENTION_DAYS})'
    )
    
    parser.add_argument(
        '--list', '-l',
        action='store_true',
        help='Listar todos los backups existentes'
    )
    
    parser.add_argument(
        '--create-config',
        action='store_true',
        help='Crear archivo de configuración de ejemplo'
    )
    
    args = parser.parse_args()
    
    # Setup logging
    logger = setup_logging()
    
    # Ejecutar acción solicitada
    if args.create_config:
        create_example_config()
        return
    
    if args.list:
        list_backups()
        return
    
    # Crear backup
    success = create_backup(
        compress=args.compress,
        retention_days=args.keep_days
    )
    
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()

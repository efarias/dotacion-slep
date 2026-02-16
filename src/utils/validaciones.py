"""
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

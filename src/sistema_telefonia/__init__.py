"""Herramientas para comparar el directorio telefónico con los internos."""

from .telefonia import (
    CAMPOS_RESULTADO, COLORES_CATEGORIA, CATEGORIAS_SOLO_REPORTE,
    COLOR_TELEFONO_FALTANTE, ErrorTelefonia, TelefoniaConfig,
    analizar_telefonia, guardar_reporte_telefonia, generar_reporte_telefonia,
)

__all__ = ["ErrorTelefonia", "TelefoniaConfig", "generar_reporte_telefonia",
           "analizar_telefonia", "guardar_reporte_telefonia",
           "CAMPOS_RESULTADO", "COLORES_CATEGORIA", "CATEGORIAS_SOLO_REPORTE",
           "COLOR_TELEFONO_FALTANTE"]

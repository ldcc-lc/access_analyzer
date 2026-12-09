"""Comparación de cargos entre SGA y la matriz de accesos."""

from .comparador import (
    analizar_sga_matriz_archivos,
    analizar_sga_matriz_registros,
    analizar_sga_matriz_pegado,
    comparar_sga_matriz,
    comparar_sga_matriz_pegado,
)

__all__ = [
    "analizar_sga_matriz_archivos",
    "analizar_sga_matriz_registros",
    "analizar_sga_matriz_pegado",
    "comparar_sga_matriz",
    "comparar_sga_matriz_pegado",
]

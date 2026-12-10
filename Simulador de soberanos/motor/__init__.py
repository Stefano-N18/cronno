"""
motor
=====
Cálculos financieros del simulador. No depende de la interfaz ni de Excel:
recibe datos y devuelve números.
"""

from motor.modelos import DatosSimulacion, FilaCronograma, ResultadoSimulacion
from motor.valorizacion import valorizar_soberano

__all__ = ["DatosSimulacion", "FilaCronograma", "ResultadoSimulacion", "valorizar_soberano"]

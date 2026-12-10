"""
modelos.py
==========
Las "fichas" de datos que se pasan entre módulos.
"""

from dataclasses import dataclass, field
from datetime import date

from config import TIPO_POR_DEFECTO


@dataclass(frozen=True)
class DatosSimulacion:
    """Inputs de la simulación, ya validados."""
    nombre: str
    fecha_liquidacion: date
    fecha_vencimiento: date
    tasa_cupon: float           # % anual, p. ej. 6.35
    nominal: float
    tir_compra: float           # % anual, p. ej. 6.10
    tipo: str = TIPO_POR_DEFECTO


@dataclass(frozen=True)
class FilaCronograma:
    """Una fila de la tabla del cronograma."""
    numero: int
    fecha: date
    dias: int                   # Días desde la liquidación hasta el pago
    amortizacion: float
    intereses: float
    pago_total: float
    factor_descuento: float     # 1 / (1 + TIR) ^ (días / 360)
    valor_presente: float       # pago_total × factor_descuento
    aporte_duracion: float      # Peso del flujo × años hasta el pago


@dataclass(frozen=True)
class ResultadoSimulacion:
    """Todo lo que devuelve el motor para una simulación."""
    cronograma: list[FilaCronograma] = field(repr=False)
    ultimo_cupon: date | None
    proximo_cupon: date
    intereses_corridos: float
    precio_limpio: float        # % del nominal, redondeado a 4 decimales
    precio_sucio: float         # % del nominal
    monto_a_pagar: float        # Valor presente total (precio sucio × nominal)
    prima_descuento: float      # + prima / − descuento respecto al nominal
    duracion: float             # Años
    duracion_modificada: float
    dv01: float                 # Pérdida en dinero si la TIR sube 1 pb
    ajuste_redondeo: float      # Diferencia por redondear el precio (celda J4 del Excel)

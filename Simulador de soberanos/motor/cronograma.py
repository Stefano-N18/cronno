"""
cronograma.py
=============
Arma la lista de pagos pendientes de un bono (sin valorizarlos).
"""

from dataclasses import dataclass
from datetime import date

from motor.fechas import fechas_cupon


@dataclass(frozen=True)
class Flujo:
    """Un pago pendiente del bono."""
    fecha: date
    amortizacion: float
    intereses: float

    @property
    def pago_total(self) -> float:
        return self.amortizacion + self.intereses


def generar_cronograma(nominal: float, tasa_cupon: float, vencimiento: date,
                       liquidacion: date, frecuencia: int):
    """Devuelve (flujos pendientes, último cupón pagado, próximo cupón).

    - Cupón de cada periodo = nominal × tasa / frecuencia
    - El capital se devuelve completo en el vencimiento (bullet)
    - Los pagos con fecha <= liquidación ya se cobraron y se descartan
    """
    fechas = fechas_cupon(vencimiento, liquidacion, frecuencia)
    cupon = nominal * tasa_cupon / 100 / frecuencia

    flujos = [
        Flujo(f, nominal if f == vencimiento else 0.0, cupon)
        for f in fechas
        if f > liquidacion
    ]
    ultimo = max((f for f in fechas if f <= liquidacion), default=None)
    return flujos, ultimo, flujos[0].fecha

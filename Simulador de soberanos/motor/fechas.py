"""
fechas.py
=========
Funciones de fechas: calendario de cupones, conteo 30/360 y días hábiles.
"""

from datetime import date
from functools import lru_cache

import holidays
from dateutil.relativedelta import relativedelta

from config import PAIS_FERIADOS


def dias360(d1: date, d2: date) -> int:
    """Días entre dos fechas con meses de 30 días (igual a DIAS360 de Excel)."""
    dd1, dd2 = min(d1.day, 30), d2.day
    if dd2 == 31 and dd1 == 30:
        dd2 = 30
    return (d2.year - d1.year) * 360 + (d2.month - d1.month) * 30 + (dd2 - dd1)


def dias_entre(d1: date, d2: date, base: str) -> int:
    """Días entre dos fechas según la base: "30/360" o días reales (ACT)."""
    return dias360(d1, d2) if base == "30/360" else (d2 - d1).days


def fechas_cupon(vencimiento: date, liquidacion: date, frecuencia: int) -> list[date]:
    """Fechas de cupón, retrocediendo desde el vencimiento hasta pasar la liquidación.

    Incluye el último cupón ya pagado (se necesita para los intereses corridos).
    Ejemplo: vence 12-feb-29, liquidación 27-nov-26 →
        [12-ago-26, 12-feb-27, 12-ago-27, 12-feb-28, 12-ago-28, 12-feb-29]
    """
    meses = 12 // frecuencia
    fechas = [vencimiento]
    while fechas[-1] > liquidacion:
        # Siempre se resta desde el vencimiento (no desde la fecha anterior)
        # para no "arrastrar" ajustes de fin de mes.
        fechas.append(vencimiento - relativedelta(months=meses * len(fechas)))
    return sorted(fechas)


@lru_cache(maxsize=None)
def _feriados(anio: int):
    return holidays.country_holidays(PAIS_FERIADOS, years=anio)


def es_dia_habil(fecha: date) -> bool:
    """True si la fecha es de lunes a viernes y no es feriado en Perú."""
    return fecha.weekday() < 5 and fecha not in _feriados(fecha.year)


def motivo_no_habil(fecha: date) -> str:
    """Texto corto que explica por qué la fecha no es hábil."""
    if fecha.weekday() >= 5:
        return "fin de semana"
    return f"feriado: {_feriados(fecha.year).get(fecha)}"

"""
validaciones.py
===============
Convierte el texto de la interfaz en datos y revisa que tengan sentido
antes de calcular.

- Errores:      impiden calcular (p. ej. vencimiento antes de la liquidación).
- Advertencias: se calcula igual, pero se avisa (p. ej. liquidación en feriado).
"""

from dataclasses import dataclass, field
from datetime import date, datetime

from config import (CUPON_MAX, CUPON_MIN, FORMATO_FECHA, PLAZO_MAX_ANIOS,
                    TIPO_POR_DEFECTO, TIR_MAX, TIR_MIN, UMBRAL_DECIMAL)
from motor.fechas import es_dia_habil, motivo_no_habil
from motor.modelos import DatosSimulacion


@dataclass
class ResultadoValidacion:
    datos: DatosSimulacion | None = None
    errores: list[str] = field(default_factory=list)
    advertencias: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.errores


# -----------------------------------------------------------------------------
# Lectura de textos
# -----------------------------------------------------------------------------
def leer_fecha(texto: str, campo: str, errores: list[str]) -> date | None:
    texto = (texto or "").strip()
    if not texto:
        errores.append(f"{campo}: está vacío.")
        return None
    try:
        return datetime.strptime(texto, FORMATO_FECHA).date()
    except ValueError:
        errores.append(f"{campo}: '{texto}' no es una fecha válida (formato dd/mm/aaaa).")
        return None


def leer_numero(texto: str, campo: str, errores: list[str]) -> float | None:
    """Acepta '1,000,000' o '1000000' y '6.35'. Los decimales van con punto."""
    texto = (texto or "").strip().replace(",", "").replace(" ", "").replace("%", "")
    if not texto:
        errores.append(f"{campo}: está vacío.")
        return None
    try:
        return float(texto)
    except ValueError:
        errores.append(f"{campo}: '{texto}' no es un número válido (decimales con punto).")
        return None


# -----------------------------------------------------------------------------
# Validación completa
# -----------------------------------------------------------------------------
def validar_simulacion(entradas: dict[str, str]) -> ResultadoValidacion:
    """Recibe los textos de la interfaz y devuelve datos validados + mensajes.

    Claves esperadas: nombre, fecha_liquidacion, fecha_vencimiento,
                      tasa_cupon, nominal, tir_compra
    """
    r = ResultadoValidacion()
    e, a = r.errores, r.advertencias

    nombre = (entradas.get("nombre") or "").strip().upper()
    if not nombre:
        e.append("Nombre: escribe el nombre del instrumento (p. ej. SB12AGO32).")

    liq = leer_fecha(entradas.get("fecha_liquidacion"), "Fecha de liquidación", e)
    venc = leer_fecha(entradas.get("fecha_vencimiento"), "Fecha de vencimiento", e)
    cupon = leer_numero(entradas.get("tasa_cupon"), "Tasa cupón", e)
    nominal = leer_numero(entradas.get("nominal"), "Nominal", e)
    tir = leer_numero(entradas.get("tir_compra"), "TIR compra", e)

    # --- Fechas ---
    if liq and venc:
        if venc <= liq:
            e.append("El vencimiento debe ser posterior a la fecha de liquidación.")
        elif (venc - liq).days > PLAZO_MAX_ANIOS * 366:
            e.append(f"El plazo supera {PLAZO_MAX_ANIOS} años; revisa las fechas.")
    if liq and not es_dia_habil(liq):
        a.append(f"La fecha de liquidación no es día hábil ({motivo_no_habil(liq)}).")
    if venc and not es_dia_habil(venc):
        a.append(f"El vencimiento cae en día no hábil ({motivo_no_habil(venc)}); "
                 "se usa la fecha contractual.")

    # --- Montos y tasas ---
    if nominal is not None and nominal <= 0:
        e.append("El nominal debe ser mayor a 0.")
    if cupon is not None:
        if not CUPON_MIN <= cupon <= CUPON_MAX:
            e.append(f"La tasa cupón debe estar entre {CUPON_MIN}% y {CUPON_MAX}%.")
        elif 0 < cupon < UMBRAL_DECIMAL:
            a.append(f"Tasa cupón {cupon}%: ¿la escribiste en decimal? (6.35 y no 0.0635)")
    if tir is not None:
        if not TIR_MIN < tir <= TIR_MAX:
            e.append(f"La TIR compra debe ser mayor a {TIR_MIN}% y hasta {TIR_MAX}%.")
        elif tir < UMBRAL_DECIMAL:
            a.append(f"TIR compra {tir}%: ¿la escribiste en decimal? (6.10 y no 0.061)")

    if r.ok:
        r.datos = DatosSimulacion(nombre, liq, venc, cupon, nominal, tir, TIPO_POR_DEFECTO)
    return r

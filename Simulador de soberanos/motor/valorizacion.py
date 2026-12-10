"""
valorizacion.py
===============
Valoriza un soberano con su TIR compra y calcula los indicadores.
Misma lógica validada en cronogramas.py (Excel Cronogramas_RentaFija).
"""

from config import BASES, DECIMALES_PRECIO, PUNTO_BASICO
from motor.cronograma import Flujo, generar_cronograma
from motor.fechas import dias_entre
from motor.modelos import DatosSimulacion, FilaCronograma, ResultadoSimulacion


# -----------------------------------------------------------------------------
# Piezas de cálculo
# -----------------------------------------------------------------------------
def _parametros_tasa(tir: float, cotizacion: str) -> tuple[float, int]:
    """Tasa por periodo y divisor de días. YTM: anual/360. BEY: semestral/180."""
    if cotizacion == "BEY":
        return tir / 200, 180
    return tir / 100, 360


def factores_descuento(flujos: list[Flujo], liquidacion, tir: float, base_vp: str,
                       cotizacion: str) -> list[float]:
    """Factor de descuento de cada flujo: 1 / (1 + tasa) ^ (días / divisor)."""
    tasa, divisor = _parametros_tasa(tir, cotizacion)
    return [
        1 / (1 + tasa) ** (dias_entre(liquidacion, f.fecha, base_vp) / divisor)
        for f in flujos
    ]


def suma_valor_presente(flujos, liquidacion, tir, base_vp, cotizacion) -> float:
    """Valor presente exacto (sin redondeo) de todos los flujos."""
    factores = factores_descuento(flujos, liquidacion, tir, base_vp, cotizacion)
    return sum(f.pago_total * fd for f, fd in zip(flujos, factores))


def intereses_corridos(flujos, ultimo, proximo, liquidacion, base_int, frecuencia) -> float:
    """Parte del próximo cupón ganada desde el último cupón hasta la liquidación."""
    if ultimo is None:
        return 0.0
    if base_int == "30/360":
        fraccion = dias_entre(ultimo, liquidacion, "30/360") / (360 / frecuencia)
    else:
        fraccion = (liquidacion - ultimo).days / (proximo - ultimo).days
    return flujos[0].intereses * fraccion


# -----------------------------------------------------------------------------
# Función principal
# -----------------------------------------------------------------------------
def valorizar_soberano(datos: DatosSimulacion) -> ResultadoSimulacion:
    """Arma el cronograma y calcula todos los indicadores con la TIR compra."""
    b = BASES[datos.tipo]
    liq, tir, nominal = datos.fecha_liquidacion, datos.tir_compra, datos.nominal

    # 1. Cronograma
    flujos, ultimo, proximo = generar_cronograma(
        nominal, datos.tasa_cupon, datos.fecha_vencimiento, liq, b["frecuencia"])

    # 2. Valor presente de cada flujo
    factores = factores_descuento(flujos, liq, tir, b["base_vp"], b["cotizacion"])
    vps = [f.pago_total * fd for f, fd in zip(flujos, factores)]
    suma_flujos = sum(vps)

    # 3. Intereses corridos
    corridos = intereses_corridos(flujos, ultimo, proximo, liq, b["base_int"], b["frecuencia"])

    # 4. Precio limpio redondeado y monto a pagar recalculado desde ese precio
    #    (igual que el Excel: de ahí sale el ajuste de la celda J4)
    precio_limpio = round((suma_flujos - corridos) / nominal * 100, DECIMALES_PRECIO)
    monto = nominal * precio_limpio / 100 + corridos

    # 5. Duración: promedio de años hasta cada pago, ponderado por su valor presente
    filas = []
    for i, (f, fd, vp) in enumerate(zip(flujos, factores, vps), start=1):
        dias = (f.fecha - liq).days
        aporte = vp / monto * dias / 360
        filas.append(FilaCronograma(i, f.fecha, dias, f.amortizacion, f.intereses,
                                    f.pago_total, fd, vp, aporte))
    duracion = sum(fila.aporte_duracion for fila in filas)

    # 6. DV01: se revaloriza con TIR + 1 pb y se resta (cálculo exacto, sin redondeo).
    #    Los intereses corridos no cambian con la TIR, por eso basta restar las sumas.
    suma_mas_1pb = suma_valor_presente(flujos, liq, tir + PUNTO_BASICO, b["base_vp"], b["cotizacion"])
    dv01 = suma_flujos - suma_mas_1pb

    return ResultadoSimulacion(
        cronograma=filas,
        ultimo_cupon=ultimo,
        proximo_cupon=proximo,
        intereses_corridos=corridos,
        precio_limpio=precio_limpio,
        precio_sucio=monto / nominal * 100,
        monto_a_pagar=monto,
        prima_descuento=nominal * (precio_limpio / 100 - 1),
        duracion=duracion,
        duracion_modificada=duracion / (1 + tir / 100),
        dv01=dv01,
        ajuste_redondeo=monto - suma_flujos,
    )

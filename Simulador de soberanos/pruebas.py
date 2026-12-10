"""
pruebas.py
==========
Pruebas rápidas del motor y de las validaciones (sin abrir la interfaz).

    python pruebas.py
"""

from datetime import date

from motor import DatosSimulacion, valorizar_soberano
from validaciones import validar_simulacion


def prueba_intereses_corridos():
    # Ejemplo del cronogramas.py: cupón 6%, vence 12-feb-29, liquidación 27-nov-26
    d = DatosSimulacion("SB12FEB29", date(2026, 11, 27), date(2029, 2, 12), 6.0, 1_000_000, 6.0)
    r = valorizar_soberano(d)
    assert r.ultimo_cupon == date(2026, 8, 12)
    assert r.proximo_cupon == date(2027, 2, 12)
    assert len(r.cronograma) == 5
    assert round(r.intereses_corridos, 2) == 17_445.65      # 30,000 × 107 / 184
    assert r.cronograma[-1].amortizacion == 1_000_000


def prueba_dv01_coherente():
    # El DV01 exacto debe parecerse a la aproximación: monto × dur. modificada × 0.0001
    d = DatosSimulacion("SB12AGO32", date(2026, 12, 10), date(2032, 8, 12), 6.15, 1_000_000, 6.10)
    r = valorizar_soberano(d)
    aproximado = r.monto_a_pagar * r.duracion_modificada * 0.0001
    assert r.dv01 > 0
    assert abs(r.dv01 - aproximado) / aproximado < 0.01


def prueba_liquidacion_en_fecha_de_cupon():
    # Si se liquida justo el día del cupón, no hay intereses corridos
    d = DatosSimulacion("SB12AGO32", date(2026, 8, 12), date(2032, 8, 12), 6.15, 1_000_000, 6.10)
    r = valorizar_soberano(d)
    assert r.intereses_corridos == 0
    assert r.cronograma[0].fecha == date(2027, 2, 12)


def prueba_precio_par():
    # Si la TIR es igual al cupón en una fecha de cupón, el precio queda cerca de 100
    d = DatosSimulacion("PAR", date(2026, 8, 12), date(2031, 8, 12), 6.0, 1_000_000, 6.0)
    r = valorizar_soberano(d)
    assert 99 < r.precio_limpio < 101


def prueba_validaciones():
    base = {"nombre": "sb12ago32", "fecha_liquidacion": "10/12/2026",
            "fecha_vencimiento": "12/08/2032", "tasa_cupon": "6.15",
            "nominal": "1,000,000", "tir_compra": "6.10"}
    ok = validar_simulacion(base)
    assert ok.ok and ok.datos.nombre == "SB12AGO32" and ok.datos.nominal == 1_000_000

    malo = validar_simulacion({**base, "fecha_vencimiento": "01/01/2020"})
    assert not malo.ok

    vacio = validar_simulacion({**base, "tir_compra": ""})
    assert not vacio.ok

    decimal = validar_simulacion({**base, "tir_compra": "0.061"})
    assert decimal.ok and decimal.advertencias

    sabado = validar_simulacion({**base, "fecha_liquidacion": "12/12/2026"})
    assert sabado.ok and any("fin de semana" in a for a in sabado.advertencias)


if __name__ == "__main__":
    pruebas = [v for k, v in list(globals().items()) if k.startswith("prueba_")]
    for prueba in pruebas:
        prueba()
        print(f"[OK] {prueba.__name__}")
    print(f"\n{len(pruebas)} pruebas pasaron.")

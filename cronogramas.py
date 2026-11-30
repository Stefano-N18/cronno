"""
cronogramas.py
==============

Valorización diaria de instrumentos de renta fija (bonos soberanos en soles,
bonos globales en dólares, CDV y CD BCRP).

Replica en Python la lógica del Excel de cronogramas: una hoja "DataKondor"
con los datos del día (columnas A:J) y una calculadora por instrumento que
devuelve los resultados (columnas K:O).

Entradas (hoja DataKondor, columnas A:J)
----------------------------------------
    A  Fecha          Fecha de valorización (= fecha de liquidación, T+0)
    B  Nombre         Identificador del instrumento (p. ej. SB12FEB29)
    C  Tipo           B_SOBERANO, B_GLOBAL, CDV o CDBCRP
    D  Tasa Cupon     Tasa cupón anual en % (0 para CDV / CD)
    E  Vencimiento    Fecha de vencimiento
    F  Dias           (no se usa; se recalcula)
    G  Duracion       (no se usa; se recalcula)
    H  TIR_Compra     TIR de compra en %
    I  Nominal        Valor nominal de la posición
    J  TIR mercado    TIR de mercado del día en %

Salidas (equivalentes a las columnas K:O)
-----------------------------------------
    K  Precio mercado     Precio limpio / 100, a TIR de mercado
    L  dur_modificada     Duración modificada, a TIR de mercado
    M  Costo Amortizado   Valor presente a TIR de compra
    N  Valor Mercado      Valor presente a TIR de mercado (MTM)
    O  Nueva_duracion     Duración de Macaulay, a TIR de mercado

Uso
---
    python cronogramas.py ruta/al/archivo.xlsx

Genera "resultado_valorizacion.xlsx" en la carpeta desde donde se ejecuta.
La metodología completa está en README.md.
"""

import sys
from dataclasses import dataclass
from datetime import date

import pandas as pd
from dateutil.relativedelta import relativedelta


# =============================================================================
# 1. CONFIGURACIÓN: reglas de cálculo por tipo de instrumento
# =============================================================================
# Equivalen al recuadro "Bases" (H5:H7) de cada calculadora en Excel.
#
#   frecuencia  N.º de cupones al año (2 = semestral; 0 = sin cupón)
#   base_int    Cómo se cuentan los días para los intereses corridos
#               - "ACT/ACT": días reales / días reales del periodo de cupón
#               - "30/360" : meses de 30 días, periodo de 180 días
#   base_vp     Cómo se cuentan los días para descontar los flujos
#               - "ACT/360": días reales
#               - "30/360" : días según DIAS360 de Excel
#   cotizacion  Cómo se expresa la TIR
#               - "YTM": tasa anual       → (1 + TIR)^(días/360)
#               - "BEY": tasa semestral   → (1 + TIR/2)^(días/180)
BASES = {
    # Bonos soberanos en soles
    "B_SOBERANO": {"frecuencia": 2, "base_int": "ACT/ACT", "base_vp": "ACT/360", "cotizacion": "YTM"},
    # Bonos globales en dólares (convención estadounidense)
    "B_GLOBAL":   {"frecuencia": 2, "base_int": "30/360",  "base_vp": "30/360",  "cotizacion": "BEY"},
    # Certificados de depósito: sin cupón ni cronograma (ver valorizar_descuento)
    "CDV":        {"frecuencia": 0, "base_int": None,      "base_vp": "ACT/360", "cotizacion": "YTM"},
    "CDBCRP":     {"frecuencia": 0, "base_int": None,      "base_vp": "ACT/360", "cotizacion": "YTM"},
}

# Decimales con los que se redondea el precio limpio (convención de cotización).
DECIMALES_PRECIO = 4


def tipo_base(tipo: str) -> dict:
    """Devuelve las reglas de cálculo según el texto de la columna Tipo.

    Compara solo el inicio del texto, para tolerar nombres cortados en la
    celda (p. ej. "B_SOBERAN"). Si el tipo no está configurado, se detiene
    con error para no valorizar un instrumento con reglas equivocadas.
    """
    t = str(tipo).upper().strip()
    if t.startswith("B_SOB"):
        return BASES["B_SOBERANO"]
    if t.startswith("B_GLOB"):
        return BASES["B_GLOBAL"]
    if t.startswith("CDV"):
        return BASES["CDV"]
    if t.startswith("CD"):          # CDBCRP (se evalúa después de CDV)
        return BASES["CDBCRP"]
    raise ValueError(f"Tipo no reconocido: {tipo}. Agrégalo en BASES y en tipo_base().")


# =============================================================================
# 2. FUNCIONES DE FECHAS
# =============================================================================
def dias360(d1: date, d2: date) -> int:
    """Días entre dos fechas con meses de 30 días.

    Equivale a DIAS360(d1, d2) de Excel con el método estadounidense (NASD):
    un día 31 se trata como 30.
    """
    dd1, dd2 = min(d1.day, 30), d2.day
    if dd2 == 31 and dd1 == 30:
        dd2 = 30
    return (d2.year - d1.year) * 360 + (d2.month - d1.month) * 30 + (dd2 - dd1)


def fechas_cupon(vencimiento: date, liquidacion: date, frecuencia: int) -> list[date]:
    """Fechas de cupón desde el último cupón pagado hasta el vencimiento.

    En Excel la columna A parte de la primera fecha de cupón (ingresada a mano)
    y suma 6 meses por fila: FECHA(AÑO(A), MES(A)+6, DIA(A)).
    Aquí se cuenta hacia atrás desde el vencimiento, así que no hace falta
    la fecha de emisión ni la del primer cupón, y el cronograma siempre
    termina en la fecha de vencimiento correcta.

    Se generan fechas hasta pasar la fecha de liquidación, para conocer
    también el último cupón ya pagado (necesario para los intereses corridos).
    """
    meses = 12 // frecuencia                       # 6 meses si es semestral
    fechas = [vencimiento]
    while fechas[-1] > liquidacion:
        fechas.append(vencimiento - relativedelta(months=meses * len(fechas)))
    return sorted(fechas)


# =============================================================================
# 3. CRONOGRAMA DE PAGOS
# =============================================================================
@dataclass
class Flujo:
    """Una fila del cronograma (columnas A, B, C y D del Excel)."""
    fecha: date             # A: fecha de cupón
    amortizacion: float     # B: devolución de capital (solo al vencimiento)
    intereses: float        # C: cupón

    @property
    def pago_total(self) -> float:
        """D: pago total = amortización + intereses."""
        return self.amortizacion + self.intereses


def cronograma(nominal, tasa_cupon, vencimiento, liquidacion, frecuencia):
    """Arma el cronograma de pagos pendientes de un bono bullet.

    Devuelve:
        flujos   Lista de Flujo posteriores a la liquidación
        ultimo   Fecha del último cupón pagado (o None)
        proximo  Fecha del próximo cupón
    """
    fechas = fechas_cupon(vencimiento, liquidacion, frecuencia)

    # Cupón de cada periodo: nominal × tasa anual / n.º de cupones al año.
    # Ej.: 5.94% semestral → 2.97% del nominal cada 6 meses.
    cupon = nominal * tasa_cupon / 100 / frecuencia

    # Solo cuentan los pagos posteriores a la liquidación: los anteriores
    # ya se cobraron. Equivale al SI(A33>$B$7, ...) de la columna E.
    # Bono bullet: todo el capital se devuelve en la fecha de vencimiento.
    flujos = [
        Flujo(f, nominal if f == vencimiento else 0.0, cupon)
        for f in fechas
        if f > liquidacion
    ]
    ultimo = max((f for f in fechas if f <= liquidacion), default=None)
    return flujos, ultimo, flujos[0].fecha


# =============================================================================
# 4. VALORIZACIÓN
# =============================================================================
def valor_presente(flujos, liquidacion, tir, base_vp="ACT/360", cotizacion="YTM"):
    """Valor presente de cada flujo (columna E del Excel).

    VP = pago total / (1 + tasa) ^ (días / divisor)

        YTM: tasa = TIR/100, divisor = 360
        BEY: tasa = TIR/200, divisor = 180
        días: reales (ACT/360) o DIAS360 (30/360), desde la liquidación
    """
    tasa = tir / 200 if cotizacion == "BEY" else tir / 100
    divisor = 180 if cotizacion == "BEY" else 360
    vps = []
    for f in flujos:
        if base_vp == "30/360":
            dias = dias360(liquidacion, f.fecha)
        else:
            dias = (f.fecha - liquidacion).days
        vps.append(f.pago_total / (1 + tasa) ** (dias / divisor))
    return vps


def intereses_corridos(flujos, ultimo, proximo, liquidacion, base_int, frecuencia):
    """Intereses acumulados desde el último cupón hasta la liquidación.

    Es la parte del próximo cupón que "ya ganó" el tenedor anterior y que el
    comprador le paga al liquidar la operación.

        ACT/ACT: cupón × días reales transcurridos / días reales del periodo
        30/360 : cupón × DIAS360 transcurridos / (360 / frecuencia)
    """
    if ultimo is None:
        return 0.0
    if base_int == "30/360":
        fraccion = dias360(ultimo, liquidacion) / (360 / frecuencia)
    else:
        fraccion = (liquidacion - ultimo).days / (proximo - ultimo).days
    return flujos[0].intereses * fraccion


def valorizar_bono(nominal, tasa_cupon, vencimiento, liquidacion, tir, b):
    """Valoriza un bono con cupones (un bloque de la calculadora de Excel)."""
    flujos, ultimo, proximo = cronograma(nominal, tasa_cupon, vencimiento, liquidacion, b["frecuencia"])
    vps = valor_presente(flujos, liquidacion, tir, b["base_vp"], b["cotizacion"])
    corridos = intereses_corridos(flujos, ultimo, proximo, liquidacion, b["base_int"], b["frecuencia"])

    # Precio limpio = (suma de VP − intereses corridos) / nominal, en %.
    # Se redondea a 4 decimales, como se cotiza en el mercado, y el valor
    # presente final se recalcula desde ese precio redondeado:
    #     VP = nominal × precio limpio + intereses corridos   (celda E9)
    # La pequeña diferencia con la suma exacta es la celda J4 del Excel.
    suma_flujos = sum(vps)
    precio_limpio = round((suma_flujos - corridos) / nominal * 100, DECIMALES_PRECIO)
    vp_total = nominal * precio_limpio / 100 + corridos

    # Duración de Macaulay: promedio de los plazos (en años, días reales/360)
    # ponderado por el peso de cada flujo en el valor total.
    # Cada término es la columna F del Excel; la duración es su suma.
    duracion = sum(
        vp / vp_total * (f.fecha - liquidacion).days / 360
        for f, vp in zip(flujos, vps)
    )

    return {
        "valor_presente": vp_total,
        "intereses_corridos": corridos,
        "precio_limpio": precio_limpio,
        "precio_sucio": vp_total / nominal * 100,
        "prima_descuento": nominal * (precio_limpio / 100 - 1),
        "duracion": duracion,
        # El Excel divide entre (1 + TIR anual) también para los globales (BEY)
        "dur_modificada": duracion / (1 + tir / 100),
        "ajuste_redondeo": vp_total - suma_flujos,   # celda J4
        "flujos": flujos,
        "vps": vps,
    }


def valorizar_descuento(nominal, vencimiento, liquidacion, tir):
    """Valoriza un instrumento sin cupón (CDV, CD BCRP). No usa cronograma.

    Tiene un solo pago, el nominal al vencimiento, así que:
        precio   = 100 / (1 + TIR) ^ (días / 360)   (redondeado a 4 decimales)
        valor    = nominal × precio / 100
        duración = días / 360                       (un solo flujo)
    """
    dias = (vencimiento - liquidacion).days
    precio = round(100 / (1 + tir / 100) ** (dias / 360), DECIMALES_PRECIO)
    vp = nominal * precio / 100
    duracion = dias / 360
    return {
        "valor_presente": vp,
        "intereses_corridos": 0.0,
        "precio_limpio": precio,
        "precio_sucio": precio,                 # sin cupón: limpio = sucio
        "prima_descuento": vp - nominal,        # siempre negativo: se compra bajo la par
        "duracion": duracion,
        "dur_modificada": duracion / (1 + tir / 100),
    }


def valorizar(nominal, tasa_cupon, vencimiento, liquidacion, tir, tipo):
    """Punto de entrada: elige el método según el tipo de instrumento."""
    b = tipo_base(tipo)
    if b["frecuencia"] == 0:
        return valorizar_descuento(nominal, vencimiento, liquidacion, tir)
    return valorizar_bono(nominal, tasa_cupon, vencimiento, liquidacion, tir, b)


# =============================================================================
# 5. PROCESO DE LA HOJA DATAKONDOR
# =============================================================================
def procesar_fila(fila) -> dict:
    """Valoriza una fila de DataKondor y devuelve las columnas K:O.

    Cada instrumento se valoriza dos veces con los mismos flujos:
        - a TIR de mercado → valor de mercado, precio y duraciones
        - a TIR de compra  → costo amortizado
    """
    liquidacion = pd.Timestamp(fila["Fecha"]).date()   # T+0: liquidación = negociación
    vencimiento = pd.Timestamp(fila["Vencimiento"]).date()
    datos = (fila["Nominal"], fila["Tasa Cupon"], vencimiento, liquidacion)

    mercado = valorizar(*datos, fila["TIR mercado"], fila["Tipo"])
    compra = valorizar(*datos, fila["TIR_Compra"], fila["Tipo"])

    return {
        "Precio mercado": mercado["precio_limpio"] / 100,   # K
        "dur_modificada": mercado["dur_modificada"],        # L
        "Costo Amortizado": compra["valor_presente"],       # M
        "Valor Mercado": mercado["valor_presente"],         # N
        "Nueva_duracion": mercado["duracion"],              # O
    }


def procesar_datakondor(df: pd.DataFrame) -> pd.DataFrame:
    """Aplica procesar_fila a toda la tabla y agrega las columnas K:O."""
    df = df.dropna(subset=["Nombre"]).copy()     # ignora filas vacías
    resultados = df.apply(procesar_fila, axis=1, result_type="expand")
    return pd.concat([df, resultados], axis=1)


def imprimir_cronograma(nombre, nominal, tasa_cupon, vencimiento, liquidacion, tir, tipo):
    """Muestra el cronograma en consola, con el mismo formato que la calculadora."""
    r = valorizar(nominal, tasa_cupon, vencimiento, liquidacion, tir, tipo)
    print(f"\n{nombre}  |  TIR {tir}%  |  liquidación {liquidacion}")
    if "flujos" not in r:
        print("Instrumento sin cupón: no tiene cronograma.")
    else:
        print(f"{'Fecha cupón':<12}{'Amortización':>18}{'Intereses':>16}"
              f"{'Pago total':>18}{'Valor presente':>18}{'Dur.':>7}")
        for f, vp in zip(r["flujos"], r["vps"]):
            aporte = vp / r["valor_presente"] * (f.fecha - liquidacion).days / 360
            print(f"{f.fecha!s:<12}{f.amortizacion:>18,.2f}{f.intereses:>16,.2f}"
                  f"{f.pago_total:>18,.2f}{vp:>18,.2f}{aporte:>7.2f}")
    print(f"Valor presente {r['valor_presente']:,.2f} | Precio limpio {r['precio_limpio']:.4f} | "
          f"Precio sucio {r['precio_sucio']:.4f} | Intereses corridos {r['intereses_corridos']:,.2f}")
    print(f"Prima/Descuento {r['prima_descuento']:,.2f} | Duración {r['duracion']:.3f} | "
          f"Dur. modificada {r['dur_modificada']:.2f}")


# =============================================================================
# 6. EJECUCIÓN
# =============================================================================
COLUMNAS = ["Fecha", "Nombre", "Tipo", "Tasa Cupon", "Vencimiento", "Dias",
            "Duracion", "TIR_Compra", "Nominal", "TIR mercado"]

if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("Uso: python cronogramas.py ruta/al/archivo.xlsx")

    # Lee A:J de DataKondor por posición y asigna nombres fijos a las columnas
    df = pd.read_excel(sys.argv[1], sheet_name="DataKondor", usecols="A:J")
    df.columns = COLUMNAS

    salida = procesar_datakondor(df)
    salida.to_excel("resultado_valorizacion.xlsx", index=False)

    print(salida[["Nombre", "Precio mercado", "dur_modificada", "Costo Amortizado",
                  "Valor Mercado", "Nueva_duracion"]].to_string(index=False))
    print("\nResultados guardados en resultado_valorizacion.xlsx")

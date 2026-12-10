"""
cronogramas.py
==============

¿Qué hace este programa?
------------------------
Calcula cada día cuánto valen los bonos y certificados de la cartera
(bonos soberanos en soles, bonos globales en dólares, CDV y CD BCRP).

Hace lo mismo que el Excel de cronogramas:
    1. Lee los datos del día de la hoja "DataKondor" (columnas A a J).
    2. Para cada instrumento arma su calendario de pagos y lo valoriza.
    3. Devuelve los resultados (equivalentes a las columnas K a O).

Datos que necesita (hoja DataKondor, columnas A:J)
--------------------------------------------------
    A  Fecha          Fecha de valorización (= fecha de liquidación, T+0)
    B  Nombre         Nombre del instrumento (p. ej. SB12FEB29)
    C  Tipo           B_SOBERANO, B_GLOBAL, CDV o CDBCRP
    D  Tasa Cupon     Interés anual que paga el bono, en % (0 para CDV / CD)
    E  Vencimiento    Fecha en que se devuelve el capital
    F  Dias           (no se usa; el programa lo calcula)
    G  Duracion       (no se usa; el programa lo calcula)
    H  TIR_Compra     Rentabilidad a la que el banco compró el bono, en %
    I  Nominal        Monto de la posición
    J  TIR mercado    Rentabilidad que exige el mercado hoy, en %

Resultados (equivalentes a las columnas K:O)
--------------------------------------------
    K  Precio mercado     Precio limpio / 100, con la TIR mercado
    L  dur_modificada     % que perdería si la TIR mercado sube 1 punto
    M  Costo Amortizado   Valor según la TIR compra (valor contable)
    N  Valor Mercado      Valor según la TIR mercado (MTM)
    O  Nueva_duracion     Plazo promedio en años en que se recupera el dinero

Cómo se usa
-----------
    python cronogramas.py ruta/al/archivo.xlsx

Crea el archivo "resultado_valorizacion.xlsx" con los resultados.
La explicación financiera completa está en README.md.
"""

# -----------------------------------------------------------------------------
# Herramientas que usa el programa (se cargan al inicio)
# -----------------------------------------------------------------------------
import sys                                      # Para leer la ruta del Excel que se escribe al ejecutar
from dataclasses import dataclass               # Para crear "fichas" con datos fijos (cada pago del cronograma)
from datetime import date                       # Para trabajar con fechas

import pandas as pd                             # Para leer y escribir archivos Excel
from dateutil.relativedelta import relativedelta  # Para sumar o restar meses a una fecha


# =============================================================================
# 1. REGLAS DE CÁLCULO POR TIPO DE INSTRUMENTO
# =============================================================================
# Cada tipo de instrumento se calcula con sus propias reglas.
# Es lo mismo que el recuadro "Bases" (celdas H5:H7) de cada calculadora en Excel.
#
#   frecuencia  Cuántas veces al año paga intereses (2 = cada 6 meses; 0 = nunca)
#   base_int    Cómo se cuentan los días para los intereses corridos
#               - "ACT/ACT": días reales del calendario
#               - "30/360" : como si todos los meses tuvieran 30 días
#   base_vp     Cómo se cuentan los días para traer los pagos a valor de hoy
#               - "ACT/360": días reales, año de 360 días
#               - "30/360" : meses de 30 días (función DIAS360 de Excel)
#   cotizacion  Cómo se expresa la TIR
#               - "YTM": tasa anual
#               - "BEY": tasa semestral (la TIR se divide entre 2)
BASES = {
    # Bonos soberanos en soles (convención del mercado peruano)
    "B_SOBERANO": {"frecuencia": 2, "base_int": "ACT/ACT", "base_vp": "ACT/360", "cotizacion": "YTM"},
    # Bonos globales en dólares (convención del mercado de EE.UU.)
    "B_GLOBAL":   {"frecuencia": 2, "base_int": "30/360",  "base_vp": "30/360",  "cotizacion": "BEY"},
    # Certificados del BCRP: no pagan intereses, tienen un solo pago al final
    "CDV":        {"frecuencia": 0, "base_int": None,      "base_vp": "ACT/360", "cotizacion": "YTM"},
    "CDBCRP":     {"frecuencia": 0, "base_int": None,      "base_vp": "ACT/360", "cotizacion": "YTM"},
}

# Cantidad de decimales del precio limpio (así se cotiza en el mercado)
DECIMALES_PRECIO = 4


def tipo_base(tipo: str) -> dict:
    """¿Qué hace? Mira el tipo del instrumento (columna C) y devuelve sus reglas.

    Solo revisa cómo empieza el texto, así funciona aunque en Excel el nombre
    esté cortado (por ejemplo "B_SOBERAN"). Si el tipo no existe en las reglas,
    el programa se detiene con un aviso, para no calcular con reglas equivocadas.
    """
    t = str(tipo).upper().strip()               # Pasa el texto a mayúsculas y quita espacios

    if t.startswith("B_SOB"):                   # ¿Es un bono soberano?
        return BASES["B_SOBERANO"]
    if t.startswith("B_GLOB"):                  # ¿Es un bono global?
        return BASES["B_GLOBAL"]
    if t.startswith("CDV"):                     # ¿Es un CDV? (se revisa antes que "CD")
        return BASES["CDV"]
    if t.startswith("CD"):                      # ¿Es un CD BCRP?
        return BASES["CDBCRP"]

    # Si llega aquí, el tipo no está en la lista: se detiene y avisa
    raise ValueError(f"Tipo no reconocido: {tipo}. Agrégalo en BASES y en tipo_base().")


# =============================================================================
# 2. FECHAS
# =============================================================================
def dias360(d1: date, d2: date) -> int:
    """¿Qué hace? Cuenta los días entre dos fechas como si todos los meses
    tuvieran 30 días. Es la misma función DIAS360 de Excel.

    Ejemplo: del 12-ago al 27-nov → 3 meses × 30 + 15 días = 105 días.
    """
    dd1, dd2 = min(d1.day, 30), d2.day          # Un día 31 se cuenta como 30
    if dd2 == 31 and dd1 == 30:
        dd2 = 30
    # años × 360 + meses × 30 + días
    return (d2.year - d1.year) * 360 + (d2.month - d1.month) * 30 + (dd2 - dd1)


def fechas_cupon(vencimiento: date, liquidacion: date, frecuencia: int) -> list[date]:
    """¿Qué hace? Arma el calendario de fechas de pago de intereses.

    Empieza en la fecha de vencimiento y va retrocediendo de 6 en 6 meses
    hasta pasar la fecha de hoy. Así el calendario siempre termina en el
    vencimiento correcto, sin necesitar la fecha de emisión.

    También incluye el último cupón ya pagado, porque se necesita para
    calcular los intereses corridos.

    Ejemplo: vence 12-feb-29, hoy 27-nov-26 →
        [12-ago-26, 12-feb-27, 12-ago-27, 12-feb-28, 12-ago-28, 12-feb-29]
    """
    meses = 12 // frecuencia                    # Cada cuántos meses se paga (6 si es semestral)
    fechas = [vencimiento]                      # Empieza con la fecha de vencimiento

    # Mientras la última fecha agregada sea posterior a hoy, retrocede 6 meses más
    while fechas[-1] > liquidacion:
        fechas.append(vencimiento - relativedelta(months=meses * len(fechas)))

    return sorted(fechas)                       # Ordena de la más antigua a la más reciente


# =============================================================================
# 3. CRONOGRAMA DE PAGOS
# =============================================================================
@dataclass
class Flujo:
    """¿Qué es? La "ficha" de un pago del cronograma.
    Es como una fila de la tabla del cronograma en Excel."""
    fecha: date             # Columna A: fecha del pago
    amortizacion: float     # Columna B: devolución del capital (solo al vencimiento)
    intereses: float        # Columna C: cupón (intereses del periodo)

    @property
    def pago_total(self) -> float:
        """Columna D: pago total = amortización + intereses (se calcula solo)."""
        return self.amortizacion + self.intereses


def cronograma(nominal, tasa_cupon, vencimiento, liquidacion, frecuencia):
    """¿Qué hace? Arma la lista de pagos que faltan cobrar del bono.

    Devuelve tres cosas:
        flujos   Los pagos pendientes (desde hoy hasta el vencimiento)
        ultimo   La fecha del último cupón que ya se pagó
        proximo  La fecha del próximo cupón
    """
    # Paso 1: obtiene las fechas de pago
    fechas = fechas_cupon(vencimiento, liquidacion, frecuencia)

    # Paso 2: calcula el cupón de cada periodo
    # Ej.: 1,000,000 × 6% ÷ 2 = 30,000 cada 6 meses
    cupon = nominal * tasa_cupon / 100 / frecuencia

    # Paso 3: crea una ficha por cada pago que todavía no se cobró
    #   - Las fechas anteriores o iguales a hoy se descartan (ya se pagaron)
    #   - En el vencimiento, además del cupón, se devuelve todo el capital
    flujos = [
        Flujo(f, nominal if f == vencimiento else 0.0, cupon)
        for f in fechas
        if f > liquidacion
    ]

    # Paso 4: identifica el último cupón ya pagado (la fecha más reciente hasta hoy)
    ultimo = max((f for f in fechas if f <= liquidacion), default=None)

    return flujos, ultimo, flujos[0].fecha


# =============================================================================
# 4. VALORIZACIÓN
# =============================================================================
def valor_presente(flujos, liquidacion, tir, base_vp="ACT/360", cotizacion="YTM"):
    """¿Qué hace? Calcula cuánto vale HOY cada pago futuro (columna E del Excel).

    Un sol futuro vale menos que un sol de hoy, por eso cada pago se "descuenta":

        Valor hoy = Pago / (1 + tasa) ^ (días / divisor)

    Mientras más lejos está el pago y más alta es la TIR, menos vale hoy.
    """
    # Si la TIR es semestral (BEY) se divide entre 2 y se cuenta en semestres;
    # si es anual (YTM) se usa tal cual y se cuenta en años
    tasa = tir / 200 if cotizacion == "BEY" else tir / 100
    divisor = 180 if cotizacion == "BEY" else 360

    vps = []                                    # Aquí se guarda el valor de hoy de cada pago
    for f in flujos:                            # Recorre los pagos uno por uno
        # Días que faltan para el pago, según la regla de conteo
        if base_vp == "30/360":
            dias = dias360(liquidacion, f.fecha)
        else:
            dias = (f.fecha - liquidacion).days

        # Trae el pago a valor de hoy
        vps.append(f.pago_total / (1 + tasa) ** (dias / divisor))

    return vps


def intereses_corridos(flujos, ultimo, proximo, liquidacion, base_int, frecuencia):
    """¿Qué hace? Calcula los intereses acumulados desde el último cupón hasta hoy.

    Es la parte del próximo cupón que ya "se ganó". Si el bono se vende hoy,
    el comprador se la paga al vendedor, porque el comprador cobrará el cupón completo.

        Intereses corridos = Cupón × días transcurridos / días del periodo

    Ejemplo: 30,000 × 107 / 184 = 17,445.65
    """
    if ultimo is None:                          # Si no hubo cupón anterior, no hay nada acumulado
        return 0.0

    if base_int == "30/360":
        # Globales: meses de 30 días, periodo de 180 días
        fraccion = dias360(ultimo, liquidacion) / (360 / frecuencia)
    else:
        # Soberanos: días reales transcurridos / días reales del periodo
        fraccion = (liquidacion - ultimo).days / (proximo - ultimo).days

    return flujos[0].intereses * fraccion       # Parte proporcional del próximo cupón


def valorizar_bono(nominal, tasa_cupon, vencimiento, liquidacion, tir, b):
    """¿Qué hace? Valoriza un bono que paga cupones.
    Es un bloque completo de la calculadora de Excel (TIR de mercado o TIR de compra).

    Pasos:
        1. Arma el cronograma de pagos.
        2. Calcula el valor de hoy de cada pago.
        3. Calcula los intereses corridos.
        4. Obtiene el precio limpio, el valor total y la duración.
    """
    # Pasos 1, 2 y 3
    flujos, ultimo, proximo = cronograma(nominal, tasa_cupon, vencimiento, liquidacion, b["frecuencia"])
    vps = valor_presente(flujos, liquidacion, tir, b["base_vp"], b["cotizacion"])
    corridos = intereses_corridos(flujos, ultimo, proximo, liquidacion, b["base_int"], b["frecuencia"])

    # Paso 4a: suma el valor de hoy de todos los pagos
    suma_flujos = sum(vps)

    # Paso 4b: precio limpio = valor sin intereses corridos, como % del nominal.
    # Se redondea a 4 decimales, como se cotiza en el mercado.
    precio_limpio = round((suma_flujos - corridos) / nominal * 100, DECIMALES_PRECIO)

    # Paso 4c: valor total del bono, recalculado desde el precio redondeado
    # (igual que la celda E9 del Excel). La pequeña diferencia con la suma
    # exacta es la que muestra la celda J4.
    vp_total = nominal * precio_limpio / 100 + corridos

    # Paso 4d: duración = plazo promedio en años en que se recupera el dinero.
    # Cada pago "pesa" según cuánto vale hoy; se multiplica su peso por los
    # años que faltan y se suman (es la columna F del Excel).
    duracion = sum(
        vp / vp_total * (f.fecha - liquidacion).days / 360
        for f, vp in zip(flujos, vps)
    )

    # Devuelve todos los resultados juntos
    return {
        "valor_presente": vp_total,                             # Valor total hoy (precio sucio en dinero)
        "intereses_corridos": corridos,                         # Intereses acumulados desde el último cupón
        "precio_limpio": precio_limpio,                         # Precio sin intereses corridos (%)
        "precio_sucio": vp_total / nominal * 100,               # Precio con intereses corridos (%)
        "prima_descuento": nominal * (precio_limpio / 100 - 1), # Cuánto más (+) o menos (−) que el nominal
        "duracion": duracion,                                   # Plazo promedio en años
        # Duración modificada: % que pierde el bono si la TIR sube 1 punto.
        # El Excel divide entre (1 + TIR anual) también para los globales.
        "dur_modificada": duracion / (1 + tir / 100),
        "ajuste_redondeo": vp_total - suma_flujos,              # Diferencia por redondeo (celda J4)
        "flujos": flujos,                                       # El cronograma (para mostrarlo)
        "vps": vps,                                             # Valor de hoy de cada pago
    }


def valorizar_descuento(nominal, vencimiento, liquidacion, tir):
    """¿Qué hace? Valoriza un CDV o CD BCRP.

    Estos instrumentos no pagan intereses ni tienen cronograma: se compran por
    debajo del nominal y al vencimiento se recibe el nominal completo.
    La ganancia es esa diferencia.

        Precio   = 100 / (1 + TIR) ^ (días / 360)
        Valor    = Nominal × Precio / 100
        Duración = días / 360   (como hay un solo pago, la duración es su plazo)
    """
    dias = (vencimiento - liquidacion).days                               # Días hasta el vencimiento
    precio = round(100 / (1 + tir / 100) ** (dias / 360), DECIMALES_PRECIO)  # Precio de hoy (%)
    vp = nominal * precio / 100                                           # Valor de hoy en dinero
    duracion = dias / 360                                                 # Plazo en años

    return {
        "valor_presente": vp,
        "intereses_corridos": 0.0,              # No hay cupones, no hay intereses corridos
        "precio_limpio": precio,
        "precio_sucio": precio,                 # Sin cupón, precio limpio = precio sucio
        "prima_descuento": vp - nominal,        # Siempre negativo: se compra por debajo del nominal
        "duracion": duracion,
        "dur_modificada": duracion / (1 + tir / 100),
    }


def valorizar(nominal, tasa_cupon, vencimiento, liquidacion, tir, tipo):
    """¿Qué hace? Decide cómo valorizar según el tipo de instrumento.

        - Si no paga cupones (CDV, CD BCRP) → valorizar_descuento
        - Si paga cupones (soberanos, globales) → valorizar_bono
    """
    b = tipo_base(tipo)                         # Busca las reglas del tipo
    if b["frecuencia"] == 0:                    # Sin cupones
        return valorizar_descuento(nominal, vencimiento, liquidacion, tir)
    return valorizar_bono(nominal, tasa_cupon, vencimiento, liquidacion, tir, b)


# =============================================================================
# 5. PROCESO DE LA HOJA DATAKONDOR
# =============================================================================
def procesar_fila(fila) -> dict:
    """¿Qué hace? Valoriza un instrumento (una fila de DataKondor) y
    devuelve sus 5 resultados (columnas K a O).

    Lo valoriza dos veces con el mismo cronograma, cambiando solo la tasa:
        - con la TIR mercado → valor de mercado, precio y duraciones
        - con la TIR compra  → costo amortizado
    """
    # Lee las fechas de la fila (la liquidación es el mismo día: T+0)
    liquidacion = pd.Timestamp(fila["Fecha"]).date()
    vencimiento = pd.Timestamp(fila["Vencimiento"]).date()

    # Agrupa los datos que se usan en los dos cálculos
    datos = (fila["Nominal"], fila["Tasa Cupon"], vencimiento, liquidacion)

    # Calcula con cada TIR (equivale a los dos bloques de la calculadora de Excel)
    mercado = valorizar(*datos, fila["TIR mercado"], fila["Tipo"])   # Bloque TIR DE MERCADO
    compra = valorizar(*datos, fila["TIR_Compra"], fila["Tipo"])     # Bloque TIR DE COMPRA

    # Arma las 5 columnas de resultados
    return {
        "Precio mercado": mercado["precio_limpio"] / 100,   # K
        "dur_modificada": mercado["dur_modificada"],        # L
        "Costo Amortizado": compra["valor_presente"],       # M
        "Valor Mercado": mercado["valor_presente"],         # N
        "Nueva_duracion": mercado["duracion"],              # O
    }


def procesar_datakondor(df: pd.DataFrame) -> pd.DataFrame:
    """¿Qué hace? Valoriza todas las filas de DataKondor y agrega los
    resultados al costado (como arrastrar las fórmulas de K a O hacia abajo)."""
    df = df.dropna(subset=["Nombre"]).copy()                          # Quita las filas vacías
    resultados = df.apply(procesar_fila, axis=1, result_type="expand")  # Valoriza fila por fila
    return pd.concat([df, resultados], axis=1)                        # Une datos + resultados


def imprimir_cronograma(nombre, nominal, tasa_cupon, vencimiento, liquidacion, tir, tipo):
    """¿Qué hace? Muestra en pantalla el cronograma de un bono, con el mismo
    formato que la calculadora de Excel. Sirve para revisar un bono en detalle;
    no cambia ningún resultado."""
    r = valorizar(nominal, tasa_cupon, vencimiento, liquidacion, tir, tipo)

    print(f"\n{nombre}  |  TIR {tir}%  |  liquidación {liquidacion}")

    if "flujos" not in r:
        # Los CDV y CD BCRP no tienen cronograma
        print("Instrumento sin cupón: no tiene cronograma.")
    else:
        # Encabezado de la tabla
        print(f"{'Fecha cupón':<12}{'Amortización':>18}{'Intereses':>16}"
              f"{'Pago total':>18}{'Valor presente':>18}{'Dur.':>7}")
        # Una línea por cada pago
        for f, vp in zip(r["flujos"], r["vps"]):
            aporte = vp / r["valor_presente"] * (f.fecha - liquidacion).days / 360
            print(f"{f.fecha!s:<12}{f.amortizacion:>18,.2f}{f.intereses:>16,.2f}"
                  f"{f.pago_total:>18,.2f}{vp:>18,.2f}{aporte:>7.2f}")

    # Resumen de resultados
    print(f"Valor presente {r['valor_presente']:,.2f} | Precio limpio {r['precio_limpio']:.4f} | "
          f"Precio sucio {r['precio_sucio']:.4f} | Intereses corridos {r['intereses_corridos']:,.2f}")
    print(f"Prima/Descuento {r['prima_descuento']:,.2f} | Duración {r['duracion']:.3f} | "
          f"Dur. modificada {r['dur_modificada']:.2f}")


# =============================================================================
# 6. EJECUCIÓN DEL PROGRAMA
# =============================================================================
# Nombres que se les da a las columnas A:J al leer el Excel
COLUMNAS = ["Fecha", "Nombre", "Tipo", "Tasa Cupon", "Vencimiento", "Dias",
            "Duracion", "TIR_Compra", "Nominal", "TIR mercado"]

# Esta parte solo se ejecuta cuando se corre el archivo directamente
# (no cuando otro programa usa sus funciones)
if __name__ == "__main__":
    # Si no se indicó la ruta del Excel, muestra cómo usar el programa
    if len(sys.argv) < 2:
        sys.exit("Uso: python cronogramas.py ruta/al/archivo.xlsx")

    # 1. Lee las columnas A:J de la hoja DataKondor y les pone nombres fijos
    df = pd.read_excel(sys.argv[1], sheet_name="DataKondor", usecols="A:J")
    df.columns = COLUMNAS

    # 2. Valoriza todos los instrumentos
    salida = procesar_datakondor(df)

    # 3. Guarda los resultados en un Excel nuevo
    salida.to_excel("resultado_valorizacion.xlsx", index=False)

    # 4. Muestra un resumen en pantalla
    print(salida[["Nombre", "Precio mercado", "dur_modificada", "Costo Amortizado",
                  "Valor Mercado", "Nueva_duracion"]].to_string(index=False))
    print("\nResultados guardados en resultado_valorizacion.xlsx")

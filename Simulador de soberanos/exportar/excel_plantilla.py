"""
excel_plantilla.py
==================
Genera el Excel de la simulación desde cero, siempre con la misma estructura:

    Hoja "Resumen"     Datos de entrada, convenciones e indicadores
    Hoja "Cronograma"  Tabla de flujos con totales
"""

from datetime import datetime
from pathlib import Path

import xlsxwriter

from config import BASES, CARPETA_SALIDAS
from motor.modelos import DatosSimulacion, ResultadoSimulacion

# Formatos numéricos de Excel
NUM = "#,##0.00"
PRECIO = "0.0000"
TASA = "0.000000"
FACTOR = "0.00000000"
FECHA = "dd/mm/yyyy"


def _nombre_archivo(datos: DatosSimulacion) -> str:
    nombre = "".join(c for c in datos.nombre if c.isalnum() or c in "-_")
    sello = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"Simulacion_{nombre}_{sello}.xlsx"


def exportar_simulacion(datos: DatosSimulacion, resultado: ResultadoSimulacion,
                        carpeta: Path = CARPETA_SALIDAS) -> Path:
    """Crea el Excel y devuelve su ruta."""
    carpeta.mkdir(parents=True, exist_ok=True)
    ruta = carpeta / _nombre_archivo(datos)

    with xlsxwriter.Workbook(ruta) as wb:
        f = _formatos(wb)
        _hoja_resumen(wb, f, datos, resultado)
        _hoja_cronograma(wb, f, resultado)
    return ruta


# -----------------------------------------------------------------------------
# Formatos (estilo mínimo)
# -----------------------------------------------------------------------------
def _formatos(wb):
    base = {"font_name": "Calibri", "font_size": 10}
    return {
        "titulo": wb.add_format({**base, "bold": True, "font_size": 14}),
        "sub": wb.add_format({**base, "italic": True, "font_color": "#666666"}),
        "seccion": wb.add_format({**base, "bold": True, "bottom": 1}),
        "etiqueta": wb.add_format(base),
        "texto": wb.add_format({**base, "align": "right"}),
        "encabezado": wb.add_format({**base, "bold": True, "bottom": 1, "align": "center",
                                     "text_wrap": True, "valign": "vcenter"}),
        "entero": wb.add_format({**base, "num_format": "0"}),
        "num": wb.add_format({**base, "num_format": NUM}),
        "precio": wb.add_format({**base, "num_format": PRECIO}),
        "tasa": wb.add_format({**base, "num_format": TASA}),
        "factor": wb.add_format({**base, "num_format": FACTOR}),
        "fecha": wb.add_format({**base, "num_format": FECHA, "align": "right"}),
        "total_txt": wb.add_format({**base, "bold": True, "top": 1}),
        "total_num": wb.add_format({**base, "bold": True, "top": 1, "num_format": NUM}),
        "total_precio": wb.add_format({**base, "bold": True, "top": 1, "num_format": PRECIO}),
        "total_vacio": wb.add_format({**base, "top": 1}),
    }


# -----------------------------------------------------------------------------
# Hoja Resumen
# -----------------------------------------------------------------------------
def _hoja_resumen(wb, f, d: DatosSimulacion, r: ResultadoSimulacion):
    ws = wb.add_worksheet("Resumen")
    ws.hide_gridlines(2)
    ws.set_column("A:A", 30)
    ws.set_column("B:B", 20)

    ws.write("A1", f"Simulación de compra — {d.nombre}", f["titulo"])
    ws.write("A2", f"Generado el {datetime.now():%d/%m/%Y %H:%M}", f["sub"])

    b = BASES[d.tipo]
    secciones = [
        ("DATOS DE ENTRADA", [
            ("Instrumento", d.nombre, "texto"),
            ("Tipo", b["descripcion"], "texto"),
            ("Fecha de liquidación", d.fecha_liquidacion, "fecha"),
            ("Fecha de vencimiento", d.fecha_vencimiento, "fecha"),
            ("Tasa cupón (%)", d.tasa_cupon, "tasa"),
            ("Nominal", d.nominal, "num"),
            ("TIR compra (%)", d.tir_compra, "tasa"),
        ]),
        ("CONVENCIONES", [
            ("Frecuencia de cupón", f"{b['frecuencia']} veces al año", "texto"),
            ("Intereses corridos", b["base_int"], "texto"),
            ("Descuento de flujos", b["base_vp"], "texto"),
            ("Cotización de la TIR", b["cotizacion"], "texto"),
        ]),
        ("INDICADORES", [
            ("Último cupón pagado", r.ultimo_cupon or "—", "fecha" if r.ultimo_cupon else "texto"),
            ("Próximo cupón", r.proximo_cupon, "fecha"),
            ("Intereses corridos", r.intereses_corridos, "num"),
            ("Precio limpio (%)", r.precio_limpio, "precio"),
            ("Precio sucio (%)", r.precio_sucio, "precio"),
            ("Monto a pagar (valor presente)", r.monto_a_pagar, "num"),
            ("Prima / descuento", r.prima_descuento, "num"),
            ("Duración (años)", r.duracion, "precio"),
            ("Duración modificada", r.duracion_modificada, "precio"),
            ("DV01 (por 1 pb)", r.dv01, "num"),
        ]),
    ]

    fila = 3
    for titulo, items in secciones:
        ws.write(fila, 0, titulo, f["seccion"])
        ws.write(fila, 1, "", f["seccion"])
        fila += 1
        for etiqueta, valor, fmt in items:
            ws.write(fila, 0, etiqueta, f["etiqueta"])
            if fmt == "fecha":
                ws.write_datetime(fila, 1, datetime.combine(valor, datetime.min.time()), f["fecha"])
            else:
                ws.write(fila, 1, valor, f[fmt])
            fila += 1
        fila += 1


# -----------------------------------------------------------------------------
# Hoja Cronograma
# -----------------------------------------------------------------------------
COLUMNAS = [
    # (encabezado, ancho, formato, atributo)
    ("N°", 5, "entero", "numero"),
    ("Fecha de pago", 12, "fecha", "fecha"),
    ("Días", 7, "entero", "dias"),
    ("Amortización", 16, "num", "amortizacion"),
    ("Intereses", 14, "num", "intereses"),
    ("Pago total", 16, "num", "pago_total"),
    ("Factor de descuento", 12, "factor", "factor_descuento"),
    ("Valor presente", 16, "num", "valor_presente"),
    ("Aporte a la duración", 11, "precio", "aporte_duracion"),
]
COLUMNAS_CON_TOTAL = {"amortizacion": "total_num", "intereses": "total_num",
                      "pago_total": "total_num", "valor_presente": "total_num",
                      "aporte_duracion": "total_precio"}


def _hoja_cronograma(wb, f, r: ResultadoSimulacion):
    ws = wb.add_worksheet("Cronograma")
    ws.hide_gridlines(2)
    ws.set_row(0, 30)

    for c, (encabezado, ancho, _, _) in enumerate(COLUMNAS):
        ws.set_column(c, c, ancho)
        ws.write(0, c, encabezado, f["encabezado"])

    for i, fila in enumerate(r.cronograma, start=1):
        for c, (_, _, fmt, attr) in enumerate(COLUMNAS):
            valor = getattr(fila, attr)
            if fmt == "fecha":
                ws.write_datetime(i, c, datetime.combine(valor, datetime.min.time()), f["fecha"])
            else:
                ws.write(i, c, valor, f[fmt])

    # Fila de totales (valores, para que coincidan con la pantalla)
    t = len(r.cronograma) + 1
    for c, (_, _, _, attr) in enumerate(COLUMNAS):
        if attr in COLUMNAS_CON_TOTAL:
            total = sum(getattr(fila, attr) for fila in r.cronograma)
            ws.write(t, c, total, f[COLUMNAS_CON_TOTAL[attr]])
        else:
            ws.write(t, c, "Total" if c == 0 else "", f["total_txt"] if c == 0 else f["total_vacio"])

    # El monto a pagar sale del precio limpio redondeado a 4 decimales;
    # la diferencia con la suma exacta de valores presentes es el ajuste (celda J4 del Excel).
    col_vp = next(c for c, col in enumerate(COLUMNAS) if col[3] == "valor_presente")
    ws.write(t + 1, col_vp - 1, "Ajuste redondeo precio", f["etiqueta"])
    ws.write(t + 1, col_vp, r.ajuste_redondeo, f["num"])
    ws.write(t + 2, col_vp - 1, "Monto a pagar", f["total_txt"])
    ws.write(t + 2, col_vp, r.monto_a_pagar, f["total_num"])

    ws.freeze_panes(1, 0)

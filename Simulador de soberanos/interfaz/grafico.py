"""
grafico.py
==========
Gráfico de flujos del cronograma (barras: cupón + amortización).
Usa Figure (no pyplot) para no acumular ventanas en memoria.
"""

from matplotlib.figure import Figure
from matplotlib.ticker import FuncFormatter

from motor.modelos import ResultadoSimulacion

MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
COLOR_CUPON = "#4C78A8"
COLOR_AMORT = "#B0B0B0"


def _miles(valor, _):
    if abs(valor) >= 1_000_000:
        return f"{valor / 1_000_000:,.1f} M"
    if abs(valor) >= 1_000:
        return f"{valor / 1_000:,.0f} k"
    return f"{valor:,.0f}"


def crear_figura(resultado: ResultadoSimulacion, nombre: str = "") -> Figure:
    filas = resultado.cronograma
    x = list(range(len(filas)))
    intereses = [f.intereses for f in filas]
    amortizacion = [f.amortizacion for f in filas]
    etiquetas = [f"{MESES[f.fecha.month - 1]}-{f.fecha:%y}" for f in filas]

    fig = Figure(figsize=(7, 3.4), dpi=100)
    ax = fig.add_subplot()
    ax.bar(x, intereses, color=COLOR_CUPON, label="Cupón")
    ax.bar(x, amortizacion, bottom=intereses, color=COLOR_AMORT, label="Amortización")

    # Con muchos cupones se muestra solo una de cada n etiquetas
    paso = max(1, len(x) // 12)
    ax.set_xticks(x[::paso], etiquetas[::paso], rotation=45, ha="right", fontsize=8)
    ax.yaxis.set_major_formatter(FuncFormatter(_miles))
    ax.tick_params(axis="y", labelsize=8)
    ax.set_title(f"Flujos por fecha {nombre}".strip(), fontsize=10)
    ax.legend(fontsize=8, frameon=False)
    for lado in ("top", "right"):
        ax.spines[lado].set_visible(False)
    fig.tight_layout()
    return fig

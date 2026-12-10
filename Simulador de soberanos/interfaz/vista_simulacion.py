"""
vista_simulacion.py
===================
Pantalla de la opción "Simulación / compra nueva de soberano".

    Izquierda: formulario de inputs + botones
    Derecha:   indicadores, y pestañas con el cronograma y el gráfico
"""

import os
from datetime import date
from tkinter import messagebox, ttk

import customtkinter as ctk
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

from config import FORMATO_FECHA
from exportar.excel_plantilla import exportar_simulacion
from interfaz.grafico import crear_figura
from motor import valorizar_soberano
from validaciones import validar_simulacion

# (clave, etiqueta, ejemplo)
CAMPOS = [
    ("nombre", "Nombre del instrumento", "SB12AGO32"),
    ("fecha_liquidacion", "Fecha de liquidación", "dd/mm/aaaa"),
    ("fecha_vencimiento", "Fecha de vencimiento", "dd/mm/aaaa"),
    ("tasa_cupon", "Tasa cupón (%)", "6.15"),
    ("nominal", "Nominal", "1,000,000"),
    ("tir_compra", "TIR compra (%)", "6.10"),
]

# (etiqueta, atributo del resultado, formato)
INDICADORES = [
    ("Precio limpio (%)", "precio_limpio", "{:.4f}"),
    ("Precio sucio (%)", "precio_sucio", "{:.4f}"),
    ("Intereses corridos", "intereses_corridos", "{:,.2f}"),
    ("Monto a pagar", "monto_a_pagar", "{:,.2f}"),
    ("Prima / descuento", "prima_descuento", "{:,.2f}"),
    ("Duración (años)", "duracion", "{:.4f}"),
    ("Duración modificada", "duracion_modificada", "{:.4f}"),
    ("DV01 (1 pb)", "dv01", "{:,.2f}"),
    ("Último cupón", "ultimo_cupon", "fecha"),
    ("Próximo cupón", "proximo_cupon", "fecha"),
]

# (encabezado, ancho, atributo, formato)
COLUMNAS_TABLA = [
    ("N°", 35, "numero", "{}"),
    ("Fecha", 82, "fecha", "fecha"),
    ("Días", 48, "dias", "{}"),
    ("Amortización", 105, "amortizacion", "{:,.2f}"),
    ("Intereses", 92, "intereses", "{:,.2f}"),
    ("Pago total", 105, "pago_total", "{:,.2f}"),
    ("Factor desc.", 100, "factor_descuento", "{:.8f}"),
    ("Valor presente", 105, "valor_presente", "{:,.2f}"),
    ("Aporte dur.", 75, "aporte_duracion", "{:.4f}"),
]


def _formatear(valor, formato):
    if valor is None:
        return "—"
    if formato == "fecha":
        return valor.strftime(FORMATO_FECHA)
    return formato.format(valor)


class VistaSimulacion(ctk.CTkFrame):

    def __init__(self, master):
        super().__init__(master, fg_color="transparent")
        self._datos = None          # Últimos datos calculados
        self._resultado = None      # Último resultado calculado
        self._grafico_canvas = None # Gráfico actual (no usar "_canvas": lo usa customtkinter)

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._crear_formulario()
        self._crear_panel_resultados()

    # -------------------------------------------------------------------------
    # Construcción de la pantalla
    # -------------------------------------------------------------------------
    def _crear_formulario(self):
        panel = ctk.CTkFrame(self, width=270)
        panel.grid(row=0, column=0, sticky="ns", padx=(0, 10))
        panel.grid_propagate(False)

        ctk.CTkLabel(panel, text="Datos del soberano",
                     font=ctk.CTkFont(size=15, weight="bold")).pack(anchor="w", padx=16, pady=(16, 8))

        self._entradas = {}
        for clave, etiqueta, ejemplo in CAMPOS:
            ctk.CTkLabel(panel, text=etiqueta).pack(anchor="w", padx=16, pady=(6, 0))
            entrada = ctk.CTkEntry(panel, placeholder_text=ejemplo, width=238)
            entrada.pack(padx=16)
            entrada.bind("<KeyRelease>", self._al_editar)
            entrada.bind("<Return>", lambda _e: self.calcular())
            self._entradas[clave] = entrada
        self._entradas["fecha_liquidacion"].insert(0, date.today().strftime(FORMATO_FECHA))

        self._btn_calcular = ctk.CTkButton(panel, text="Calcular", command=self.calcular, width=238)
        self._btn_calcular.pack(padx=16, pady=(18, 6))
        self._btn_exportar = ctk.CTkButton(panel, text="Exportar a Excel", command=self.exportar,
                                           width=238, state="disabled")
        self._btn_exportar.pack(padx=16, pady=6)
        ctk.CTkButton(panel, text="Limpiar", command=self.limpiar, width=238,
                      fg_color="transparent", border_width=1,
                      text_color=("gray20", "gray80")).pack(padx=16, pady=6)

        self._lbl_avisos = ctk.CTkLabel(panel, text="", wraplength=238, justify="left",
                                        text_color="#B26B00")
        self._lbl_avisos.pack(anchor="w", padx=16, pady=(10, 0))

    def _crear_panel_resultados(self):
        panel = ctk.CTkFrame(self, fg_color="transparent")
        panel.grid(row=0, column=1, sticky="nsew")
        panel.grid_columnconfigure(0, weight=1)
        panel.grid_rowconfigure(1, weight=1)

        # Indicadores: 2 filas × 5 columnas
        tarjetas = ctk.CTkFrame(panel)
        tarjetas.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        self._valores = {}
        for i, (etiqueta, attr, _) in enumerate(INDICADORES):
            fila, col = divmod(i, 5)
            tarjetas.grid_columnconfigure(col, weight=1)
            celda = ctk.CTkFrame(tarjetas, fg_color="transparent")
            celda.grid(row=fila, column=col, sticky="w", padx=12, pady=8)
            ctk.CTkLabel(celda, text=etiqueta, font=ctk.CTkFont(size=11),
                         text_color=("gray40", "gray60")).pack(anchor="w")
            valor = ctk.CTkLabel(celda, text="—", font=ctk.CTkFont(size=15, weight="bold"))
            valor.pack(anchor="w")
            self._valores[attr] = valor

        # Pestañas: Cronograma / Gráfico
        self._pestanas = pestanas = ctk.CTkTabview(panel)
        pestanas.grid(row=1, column=0, sticky="nsew")
        self._tab_tabla = pestanas.add("Cronograma")
        self._tab_grafico = pestanas.add("Gráfico")
        self._crear_tabla(self._tab_tabla)
        self._lbl_sin_grafico = ctk.CTkLabel(self._tab_grafico, text="Calcula una simulación para ver el gráfico.")
        self._lbl_sin_grafico.pack(expand=True)

    def _crear_tabla(self, contenedor):
        estilo = ttk.Style()
        estilo.configure("Cronograma.Treeview", rowheight=24, font=("Segoe UI", 9))
        estilo.configure("Cronograma.Treeview.Heading", font=("Segoe UI", 9, "bold"))

        columnas = [c[0] for c in COLUMNAS_TABLA]
        self._tabla = ttk.Treeview(contenedor, columns=columnas, show="headings",
                                   style="Cronograma.Treeview")
        for encabezado, ancho, _, _ in COLUMNAS_TABLA:
            self._tabla.heading(encabezado, text=encabezado)
            self._tabla.column(encabezado, width=ancho, anchor="e", stretch=True)
        self._tabla.tag_configure("total", font=("Segoe UI", 9, "bold"))

        barra = ttk.Scrollbar(contenedor, orient="vertical", command=self._tabla.yview)
        self._tabla.configure(yscrollcommand=barra.set)
        self._tabla.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")

    # -------------------------------------------------------------------------
    # Acciones
    # -------------------------------------------------------------------------
    def calcular(self):
        textos = {clave: e.get() for clave, e in self._entradas.items()}
        validacion = validar_simulacion(textos)

        if not validacion.ok:
            messagebox.showerror("Revisa los datos", "\n".join(f"• {m}" for m in validacion.errores))
            return

        try:
            resultado = valorizar_soberano(validacion.datos)
        except Exception as error:  # Cualquier falla del cálculo se muestra, no cierra la app
            messagebox.showerror("Error en el cálculo", str(error))
            return

        self._datos, self._resultado = validacion.datos, resultado
        self._lbl_avisos.configure(text="\n".join(f"⚠ {m}" for m in validacion.advertencias))
        self._mostrar_indicadores()
        self._mostrar_tabla()
        self._mostrar_grafico()
        self._btn_exportar.configure(state="normal")

    def exportar(self):
        if self._resultado is None:
            return
        try:
            ruta = exportar_simulacion(self._datos, self._resultado)
        except PermissionError:
            messagebox.showerror("No se pudo guardar",
                                 "El archivo está abierto o la carpeta no permite escribir.")
            return
        if messagebox.askyesno("Exportado", f"Archivo guardado en:\n{ruta}\n\n¿Abrirlo ahora?"):
            os.startfile(ruta)  # Solo Windows

    def limpiar(self):
        for e in self._entradas.values():
            e.delete(0, "end")
        self._entradas["fecha_liquidacion"].insert(0, date.today().strftime(FORMATO_FECHA))
        self._datos = self._resultado = None
        for lbl in self._valores.values():
            lbl.configure(text="—")
        self._tabla.delete(*self._tabla.get_children())
        self._quitar_grafico()
        self._lbl_sin_grafico.pack(expand=True)
        self._lbl_avisos.configure(text="")
        self._btn_exportar.configure(state="disabled")

    def _al_editar(self, evento):
        # Si cambian los datos, el resultado en pantalla ya no corresponde:
        # se bloquea exportar hasta volver a calcular.
        if evento.keysym not in ("Return", "Tab") and self._resultado is not None:
            self._btn_exportar.configure(state="disabled")

    # -------------------------------------------------------------------------
    # Mostrar resultados
    # -------------------------------------------------------------------------
    def _mostrar_indicadores(self):
        for _, attr, formato in INDICADORES:
            self._valores[attr].configure(text=_formatear(getattr(self._resultado, attr), formato))

    def _mostrar_tabla(self):
        self._tabla.delete(*self._tabla.get_children())
        filas = self._resultado.cronograma
        for fila in filas:
            self._tabla.insert("", "end", values=[
                _formatear(getattr(fila, attr), fmt) for _, _, attr, fmt in COLUMNAS_TABLA])

        def total(attr):
            return sum(getattr(f, attr) for f in filas)
        self._tabla.insert("", "end", tags=("total",), values=[
            "Total", "", "",
            f"{total('amortizacion'):,.2f}", f"{total('intereses'):,.2f}",
            f"{total('pago_total'):,.2f}", "",
            f"{total('valor_presente'):,.2f}", f"{total('aporte_duracion'):.4f}",
        ])
        # El monto a pagar sale del precio limpio redondeado: se muestra el ajuste
        self._tabla.insert("", "end", values=[
            "", "", "", "", "", "", "Ajuste precio", f"{self._resultado.ajuste_redondeo:,.2f}", ""])
        self._tabla.insert("", "end", tags=("total",), values=[
            "", "", "", "", "", "", "Monto a pagar", f"{self._resultado.monto_a_pagar:,.2f}", ""])

    def _quitar_grafico(self):
        if self._grafico_canvas is not None:
            self._grafico_canvas.get_tk_widget().destroy()
            self._grafico_canvas = None

    def _mostrar_grafico(self):
        self._quitar_grafico()
        self._lbl_sin_grafico.pack_forget()
        figura = crear_figura(self._resultado, self._datos.nombre)
        self._grafico_canvas = FigureCanvasTkAgg(figura, master=self._tab_grafico)
        self._grafico_canvas.draw()
        self._grafico_canvas.get_tk_widget().pack(fill="both", expand=True)

"""
app.py
======
Ventana principal: menú de opciones a la izquierda y la pantalla elegida a la derecha.
Para agregar una opción nueva: crear su vista y añadirla en OPCIONES.
"""

import customtkinter as ctk

from interfaz.vista_simulacion import VistaSimulacion

# (texto del botón, clase de la vista o None si aún no existe)
OPCIONES = [
    ("Simulación / compra nueva", VistaSimulacion),
    ("Valorización de cartera\n(próximamente)", None),
]


class App(ctk.CTk):

    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.title("Simulador de soberanos")
        self.geometry("1320x780")
        self.minsize(1100, 680)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._vista_actual = None
        self._crear_menu()
        self.mostrar(OPCIONES[0][1])

    def _crear_menu(self):
        menu = ctk.CTkFrame(self, width=210, corner_radius=0)
        menu.grid(row=0, column=0, sticky="ns")
        menu.grid_propagate(False)

        ctk.CTkLabel(menu, text="Simulador\nde soberanos", justify="left",
                     font=ctk.CTkFont(size=18, weight="bold")).pack(anchor="w", padx=18, pady=(20, 24))

        for texto, vista in OPCIONES:
            ctk.CTkButton(
                menu, text=texto, anchor="w", width=180,
                state="normal" if vista else "disabled",
                command=(lambda v=vista: self.mostrar(v)),
            ).pack(padx=15, pady=5)

    def mostrar(self, clase_vista):
        if clase_vista is None:
            return
        if self._vista_actual is not None:
            self._vista_actual.destroy()
        self._vista_actual = clase_vista(self)
        self._vista_actual.grid(row=0, column=1, sticky="nsew", padx=12, pady=12)

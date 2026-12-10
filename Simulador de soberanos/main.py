"""
main.py — Orquestador del Simulador de soberanos
================================================
Ejecutar desde la carpeta del proyecto:

    python main.py

Pasos:
    1. Revisa que estén instaladas las librerías.
    2. Prepara la carpeta de salidas.
    3. Abre la interfaz.
"""

import importlib
import sys

# (nombre para pip, nombre para importar)
DEPENDENCIAS = [
    ("customtkinter", "customtkinter"),
    ("matplotlib", "matplotlib"),
    ("XlsxWriter", "xlsxwriter"),
    ("holidays", "holidays"),
    ("python-dateutil", "dateutil"),
]


def verificar_dependencias() -> None:
    faltantes = []
    for pip_name, import_name in DEPENDENCIAS:
        try:
            importlib.import_module(import_name)
        except ImportError:
            faltantes.append(pip_name)
    if faltantes:
        sys.exit("Faltan librerías: " + ", ".join(faltantes)
                 + "\nInstálalas con tu script de instalación y vuelve a ejecutar.")


def main() -> None:
    verificar_dependencias()

    from config import CARPETA_SALIDAS
    CARPETA_SALIDAS.mkdir(parents=True, exist_ok=True)

    from interfaz.app import App
    App().mainloop()


if __name__ == "__main__":
    main()

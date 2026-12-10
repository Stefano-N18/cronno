"""
config.py
=========
Parámetros generales del simulador. Si cambia una regla, se cambia solo aquí.
"""

from pathlib import Path

# -----------------------------------------------------------------------------
# Rutas
# -----------------------------------------------------------------------------
CARPETA_PROYECTO = Path(__file__).resolve().parent
CARPETA_SALIDAS = CARPETA_PROYECTO / "salidas"      # Aquí se guardan los Excel exportados

# -----------------------------------------------------------------------------
# Reglas de cálculo por tipo de instrumento (mismas del Excel de cronogramas)
# -----------------------------------------------------------------------------
#   frecuencia  Pagos de cupón al año (2 = semestral)
#   base_int    Conteo de días para intereses corridos
#   base_vp     Conteo de días para traer los flujos a valor presente
#   cotizacion  "YTM" = TIR anual
BASES = {
    "B_SOBERANO": {
        "descripcion": "Bono soberano (PEN)",
        "frecuencia": 2,
        "base_int": "ACT/ACT",
        "base_vp": "ACT/360",
        "cotizacion": "YTM",
    },
}
TIPO_POR_DEFECTO = "B_SOBERANO"

# -----------------------------------------------------------------------------
# Parámetros de cálculo
# -----------------------------------------------------------------------------
DECIMALES_PRECIO = 4        # El precio limpio se redondea a 4 decimales (como cotiza el mercado)
PUNTO_BASICO = 0.01         # 1 punto básico expresado en % de TIR (6.00% → 6.01%)

# -----------------------------------------------------------------------------
# Límites para las validaciones
# -----------------------------------------------------------------------------
TIR_MIN, TIR_MAX = 0.0, 20.0        # % anual
CUPON_MIN, CUPON_MAX = 0.0, 20.0    # % anual
PLAZO_MAX_ANIOS = 50
UMBRAL_DECIMAL = 0.5                # Una tasa menor a 0.5% probablemente se escribió en decimal (0.065)

# -----------------------------------------------------------------------------
# Formatos y calendario
# -----------------------------------------------------------------------------
FORMATO_FECHA = "%d/%m/%Y"          # Cómo se escriben las fechas en la interfaz
PAIS_FERIADOS = "PE"                # Feriados de Perú para revisar días hábiles

# Simulador de soberanos

Simula la compra de un bono soberano nuevo (que todavía no está en cartera). A partir de la **TIR compra**, calcula el cronograma, los indicadores y un gráfico, y exporta todo a un Excel con estructura fija.

## Cómo ejecutarlo

```
cd "C:\Simulador de soberanos"
python main.py
```

Librerías necesarias (en `requirements.txt`): customtkinter, matplotlib, XlsxWriter, holidays, python-dateutil.
Prueba rápida del motor, sin abrir la interfaz: `python pruebas.py`.

## Estructura

```
main.py                     Orquestador: revisa librerías, crea /salidas y abre la app
config.py                   Reglas por tipo (bases), límites de validación, rutas
validaciones.py             Convierte el texto de la pantalla en datos y los revisa
motor/
    modelos.py              Fichas de datos (inputs, fila del cronograma, resultado)
    fechas.py               Fechas de cupón, DIAS360, días hábiles (feriados Perú)
    cronograma.py           Flujos pendientes del bono
    valorizacion.py         Precio, monto a pagar, duración, DV01
exportar/
    excel_plantilla.py      Excel con hojas "Resumen" y "Cronograma"
interfaz/
    app.py                  Ventana principal y menú de opciones
    vista_simulacion.py     Pantalla de simulación / compra nueva
    grafico.py              Gráfico de flujos
salidas/                    Aquí caen los Excel exportados
pruebas.py                  Pruebas del motor y validaciones
```

Regla: `motor/` no depende de la interfaz ni de Excel. Así se puede reutilizar en otras opciones (por ejemplo, la valorización de cartera).

## Convenciones (bono soberano)

| Concepto | Regla |
|---|---|
| Cupón | Semestral; nominal × tasa ÷ 2 |
| Intereses corridos | ACT/ACT: días transcurridos ÷ días del periodo |
| Descuento | ACT/360 con TIR anual: 1 ÷ (1 + TIR)^(días/360) |
| Precio limpio | Redondeado a 4 decimales |
| Monto a pagar | Nominal × precio limpio + intereses corridos |
| Duración | Σ (peso del flujo × días/360) |
| Duración modificada | Duración ÷ (1 + TIR) |
| DV01 | Valor con TIR − valor con TIR + 0.01% (revalorización exacta) |

El motor da los mismos resultados que `cronogramas.py`.

## Validaciones

- **Errores** (no deja calcular): campos vacíos, fechas inválidas, vencimiento anterior a la liquidación, nominal ≤ 0, tasas fuera de rango.
- **Advertencias** (calcula igual): liquidación o vencimiento en día no hábil, tasas que parecen escritas en decimal (0.061 en vez de 6.10).

## Agregar una opción nueva al menú

1. Crear su pantalla en `interfaz/` (una clase que herede de `ctk.CTkFrame`).
2. Añadirla en la lista `OPCIONES` de `interfaz/app.py`.

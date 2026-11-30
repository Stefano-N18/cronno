# Cronogramas

Valorización diaria de instrumentos de renta fija peruanos en Python: bonos soberanos en soles, bonos globales en dólares, CDV y CD BCRP.

El script replica un Excel de cronogramas que tiene una hoja de inputs (`DataKondor`) y una calculadora por instrumento. Con la TIR de mercado del día y la TIR de compra calcula el valor de mercado (MTM), el costo amortizado, el precio y la duración de cada posición.

---

## Uso

```bash
pip install -r requirements.txt
python cronogramas.py ruta/al/archivo.xlsx
```

El script lee la hoja `DataKondor` y genera `resultado_valorizacion.xlsx`.

### Inputs (hoja `DataKondor`, columnas A:J, encabezados en la fila 1)

| Col. | Campo | Descripción |
|---|---|---|
| A | Fecha | Fecha de valorización (= liquidación, T+0) |
| B | Nombre | Identificador del instrumento |
| C | Tipo | `B_SOBERANO`, `B_GLOBAL`, `CDV`, `CDBCRP` |
| D | Tasa Cupon | Tasa cupón anual en % (0 para CDV/CD) |
| E | Vencimiento | Fecha de vencimiento |
| F | Dias | No se usa (se recalcula) |
| G | Duracion | No se usa (se recalcula) |
| H | TIR_Compra | TIR de compra en % |
| I | Nominal | Valor nominal de la posición |
| J | TIR mercado | TIR de mercado del día en % |

### Outputs

| Campo | Descripción |
|---|---|
| Precio mercado | Precio limpio / 100, a TIR de mercado |
| dur_modificada | Duración modificada, a TIR de mercado |
| Costo Amortizado | Valor presente a TIR de compra |
| Valor Mercado | Valor presente a TIR de mercado (MTM) |
| Nueva_duracion | Duración de Macaulay, a TIR de mercado |

### Supuestos

- Bonos *bullet*: el capital se devuelve completo al vencimiento.
- Cupones semestrales y fijos.
- Liquidación T+0: la fecha de liquidación es la fecha de valorización.
- Las fechas deben estar en formato de fecha de Excel, no como texto.

---

## Metodología

### 1. Flujo general

```
DataKondor (A:J)
   │
   ├─ Tipo = Soberano / Global ─► cronograma de pagos ─► descuento de cada flujo
   │
   └─ Tipo = CDV / CD BCRP ───► fórmula directa (un solo pago)
   │
   ├─ a TIR de mercado ─► Valor de mercado, precio, duraciones
   └─ a TIR de compra  ─► Costo amortizado
```

Cada instrumento se valoriza dos veces con los mismos flujos. Solo cambia la tasa de descuento.

### 2. Convenciones por tipo

| Tipo | Cupón | Intereses corridos | Descuento | Cotización |
|---|---|---|---|---|
| Soberano (soles) | Semestral | ACT/ACT | ACT/360 | YTM (anual) |
| Global (dólares) | Semestral | 30/360 | 30/360 | BEY (semestral) |
| CDV / CD BCRP | Sin cupón | — | ACT/360 | YTM (anual) |

- **ACT/ACT:** días reales transcurridos / días reales del periodo de cupón.
- **ACT/360:** días reales, en años de 360 días.
- **30/360:** meses de 30 días (equivale a `DIAS360` de Excel).
- **YTM:** la TIR es anual y se descuenta con `(1 + TIR)^(días/360)`.
- **BEY:** la TIR es semestral y se descuenta con `(1 + TIR/2)^(días/180)`.

Las reglas están en el diccionario `BASES`. Para agregar un tipo nuevo hay que incluirlo ahí y en `tipo_base()`.

### 3. Cronograma de pagos (bonos con cupón)

Las fechas de cupón se generan **hacia atrás desde el vencimiento**, restando 6 meses por paso, hasta pasar la fecha de liquidación. Así el cronograma siempre termina en el vencimiento correcto y no hace falta ingresar la fecha de emisión ni la del primer cupón.

Para cada fecha:

```
Cupón         = Nominal × Tasa cupón / 2
Amortización  = Nominal   (solo en la fecha de vencimiento)
Pago total    = Cupón + Amortización
```

Solo se consideran los pagos **posteriores** a la fecha de liquidación, porque los anteriores ya se cobraron.

### 4. Valor presente de cada flujo

```
VP_i = Pago total_i / (1 + TIR)^(días_i / 360)        (YTM)
VP_i = Pago total_i / (1 + TIR/2)^(días_i / 180)      (BEY)
```

`días_i` son los días entre la liquidación y el pago, contados según la base de descuento.

### 5. Intereses corridos

Es la parte del próximo cupón acumulada desde el último pago. La paga el comprador al vendedor al liquidar la operación.

```
Intereses corridos = Cupón × (días desde el último cupón / días del periodo)
```

### 6. Precio limpio, precio sucio y valor presente

```
Precio limpio = (Σ VP_i − Intereses corridos) / Nominal × 100   → redondeado a 4 decimales
Valor presente = Nominal × Precio limpio / 100 + Intereses corridos
Precio sucio  = Valor presente / Nominal × 100
Prima/Descuento = Nominal × (Precio limpio / 100 − 1)
```

El precio limpio se redondea a 4 decimales, como se cotiza en el mercado, y el valor presente final se recalcula desde ese precio. Por eso puede diferir en unas pocas unidades de la suma exacta de los flujos.

- **Precio limpio:** precio sin intereses corridos. Es el que se cotiza.
- **Precio sucio:** precio con intereses corridos. Es lo que realmente se paga.
- Si la TIR es menor que la tasa cupón, el bono cotiza sobre la par (prima). Si es mayor, bajo la par (descuento).

### 7. Duración

**Duración de Macaulay:** plazo promedio en años de los flujos, ponderado por el valor presente de cada uno.

```
Duración = Σ [ (VP_i / Valor presente) × (días_i / 360) ]
```

Para el plazo se usan siempre días reales / 360, en todos los tipos.

**Duración modificada:** cambio porcentual aproximado del valor ante un cambio de 1 punto en la TIR.

```
Duración modificada = Duración / (1 + TIR)
```

Por ejemplo, una duración modificada de 2.0 indica que si la TIR sube 1 punto, el valor cae aproximadamente 2%.

### 8. Instrumentos sin cupón (CDV, CD BCRP)

No tienen cronograma: hay un solo pago, el nominal, al vencimiento.

```
Precio   = 100 / (1 + TIR)^(días / 360)    → redondeado a 4 decimales
Valor    = Nominal × Precio / 100
Duración = días / 360
Duración modificada = Duración / (1 + TIR)
```

### 9. Costo amortizado vs. valor de mercado

- **Costo amortizado:** valor presente descontado a la **TIR de compra**, fija desde la adquisición. Es el valor contable.
- **Valor de mercado (MTM):** valor presente descontado a la **TIR de mercado** del día. Es lo que se obtendría si se vendiera hoy.
- La diferencia entre ambos es la ganancia o pérdida no realizada.

Cuando las tasas de mercado bajan, el valor de mercado sube, y al revés.

---

## Ejemplo (bono ficticio)

Bono soberano, nominal 1,000,000, cupón 6%, vencimiento 12-feb-2029, TIR 5%, liquidación 27-nov-2026.

```python
from datetime import date
from cronogramas import imprimir_cronograma

imprimir_cronograma("BONO EJEMPLO", 1_000_000, 6.0, date(2029, 2, 12),
                    date(2026, 11, 27), 5.0, "B_SOBERANO")
```

```
Fecha cupón       Amortización       Intereses        Pago total    Valor presente   Dur.
2027-02-12                0.00       30,000.00         30,000.00         29,688.56   0.01
2027-08-12                0.00       30,000.00         30,000.00         28,969.14   0.02
2028-02-12                0.00       30,000.00         30,000.00         28,255.66   0.03
2028-08-12                0.00       30,000.00         30,000.00         27,567.23   0.05
2029-02-12        1,000,000.00       30,000.00      1,030,000.00        923,164.34   2.00
Valor presente 1,037,644.65 | Precio limpio 102.0199 | Precio sucio 103.7645 | Intereses corridos 17,445.65
Prima/Descuento 20,199.00 | Duración 2.102 | Dur. modificada 2.00
```

- Cupón semestral: 1,000,000 × 6% / 2 = 30,000.
- Intereses corridos: 107 de 184 días del periodo → 30,000 × 107/184 = 17,445.65.
- La TIR (5%) es menor que el cupón (6%), así que el bono cotiza sobre la par: 102.02.

---

## Validación

Se comparó contra el Excel original en 14 instrumentos (soberanos, globales, CDV y CD BCRP). Los resultados coinciden al sol en valor de mercado, costo amortizado, precio y duraciones. La única diferencia encontrada se debió a un error en el Excel: un cronograma de compra con una fila de menos.

---

## Estructura

```
cronogramas.py     Script principal
requirements.txt   Dependencias
README.md          Esta documentación
```

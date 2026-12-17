# Riesgo y rentabilidad de Bancolombia (CIB)

Análisis de los últimos 3 años de la acción de Bancolombia que cotiza en la Bolsa de Nueva York (ADR, ticker **CIB**, precio en dólares). Desde 2025 el ADR corresponde a Grupo Cibest, la nueva matriz de Bancolombia.

La pregunta es sencilla: **¿cuánto ganó un inversionista y cuánto riesgo tuvo que aguantar para lograrlo?**

## Qué hace el proyecto

Un solo script en Python, organizado en cuatro pasos:

| Paso | Qué hace |
|---|---|
| 1. Cargar | Descarga los precios diarios con `yfinance` y guarda una copia cruda en `datos/` |
| 2. Limpiar | Quita la zona horaria, los vacíos y los duplicados, y ordena por fecha |
| 3. Analizar | Calcula la rentabilidad diaria, la volatilidad anual y el drawdown máximo |
| 4. Exportar | Genera dos gráficos y un Excel listo para Power BI en `resultados/` |

## Indicadores y cómo se calculan

| Indicador | Fórmula | Qué mide |
|---|---|---|
| Rentabilidad diaria | $r_t = P_t / P_{t-1} - 1$ | Cuánto subió o bajó la acción en un día |
| Volatilidad anual | $\sigma_{anual} = \sigma_{diaria} \times \sqrt{252}$ | Qué tanto se mueve el precio en un año típico. Es la medida estándar de riesgo |
| Drawdown | $DD_t = P_t / \max(P_0, \dots, P_t) - 1$ | Cuánto ha caído el precio desde su máximo anterior |
| Drawdown máximo | $\min_t DD_t$ | La peor caída que habría sufrido alguien que compró en el pico |
| Rentabilidad anual compuesta | $(P_{final}/P_{inicial})^{1/años} - 1$ | El crecimiento promedio por año, con interés compuesto |

## Resultados (18-dic-2023 a 16-dic-2026)

| Indicador | Valor |
|---|---|
| Precio inicial → final (USD, ajustado) | 18,89 → 77,72 |
| Rentabilidad total | **311,4 %** |
| Rentabilidad anual compuesta | **60,4 %** |
| Volatilidad anual | **30,9 %** |
| Drawdown máximo | **−23,9 %** (pico 29-ene-2026 → fondo 15-may-2026) |
| Drawdown actual | −23,5 % |
| Peor día / mejor día | −7,1 % / +10,8 % |

![Precio de CIB](resultados/grafico_precio_CIB.png)

![Drawdown de CIB](resultados/grafico_drawdown_CIB.png)

## Interpretación

- **La rentabilidad fue excepcional.** Quien compró a finales de 2023 multiplicó su inversión por cerca de 4,1 veces en dólares, contando los dividendos. Eso equivale a ganar un 60 % al año, muy por encima de lo que suele rendir un índice amplio como el S&P 500.
- **El riesgo también fue alto.** Una volatilidad del 31 % es más o menos el doble de la de un índice diversificado. Es típico de una acción individual de un mercado emergente: al precio lo mueven la tasa de cambio peso-dólar, las tasas de interés del Banco de la República y el riesgo político de Colombia.
- **Las caídas fueron fuertes pero se recuperaron.** La peor caída fue de 24 % y duró unos tres meses y medio, del pico de enero al fondo de mayo de 2026. Después el precio volvió a máximos y llegó a cerca de USD 100 en septiembre.
- **Hoy la acción está en una caída casi igual de profunda.** Al cierre del análisis el precio está 23,5 % por debajo de su máximo de septiembre. Si sigue bajando, esta caída pasaría a ser el nuevo drawdown máximo. En otras palabras, lo que ganó en el pasado no protege a quien compre hoy.

**Para un inversionista:** la relación rentabilidad/riesgo de estos 3 años fue muy buena, de unos 2 puntos de rentabilidad anual por cada punto de volatilidad. Pero un período tan bueno no se repite solo. El drawdown muestra el lado que la volatilidad esconde: hay que estar dispuesto a ver la inversión caer un 20–25 % sin vender.

## Supuestos y limitaciones

- **Precios ajustados** por dividendos y splits (`auto_adjust=True`). Por eso el precio inicial (18,89) es menor al que se veía en pantalla en 2023: Yahoo resta hacia atrás los dividendos pagados. Así la rentabilidad incluye los dividendos.
- **Rentabilidad en dólares.** Para un inversionista en pesos el resultado cambia según cómo se movió la tasa de cambio.
- **Volatilidad con $\sqrt{252}$:** supone que la rentabilidad de cada día es independiente de la del día anterior. Es la convención estándar, pero es una aproximación.
- Son datos históricos. No predicen la rentabilidad futura.

## Estructura

```
analisisbancolombia/
├── README.md
├── requirements.txt
├── datos/          # descargas crudas con fecha (no se suben a GitHub)
├── scripts/
│   ├── analisis_riesgo_cib.py
│   └── crear_tablero_pbip.py
├── powerbi/        # tablero de Power BI (.pbip)
└── resultados/
    ├── grafico_precio_CIB.png
    ├── grafico_drawdown_CIB.png
    └── riesgo_CIB.xlsx   # no se sube a GitHub (.gitignore)
```

## Cómo correrlo

```powershell
# 1. Crear el entorno virtual e instalar las librerías (solo la primera vez)
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt

# 2. Correr el análisis (descarga datos nuevos cada vez)
.\.venv\Scripts\python.exe scripts\analisis_riesgo_cib.py
```

## Tablero de Power BI

La carpeta `powerbi/` tiene el tablero como **proyecto de Power BI (.pbip)**. Un .pbip guarda el modelo y el reporte como archivos de texto (JSON), así que se puede versionar en Git. Lo genera `scripts/crear_tablero_pbip.py`.

- **Modelo estrella:** `Precios` (tabla de hechos, una fila por día) → `Calendario` (dimensión de fechas).
- **Una página:** un filtro de fechas, 5 tarjetas (precio último, rentabilidad del período, volatilidad anual, drawdown máximo, drawdown al final del período) y dos gráficos (precio y drawdown).

Para abrirlo:
1. Corre `scripts/analisis_riesgo_cib.py` para crear el Excel.
2. Corre `scripts/crear_tablero_pbip.py`. Así la ruta del Excel queda apuntando a tu computador.
3. Abre `powerbi/Tablero_CIB.pbip` con Power BI Desktop y pulsa **Aplicar cambios** o **Actualizar**.

## Usarlo en Power BI desde cero

El archivo `resultados/riesgo_CIB.xlsx` tiene dos hojas:

- **Precios**: una fila por día (Ticker, Fecha, Precio_Cierre, Volumen, Rentabilidad_Diaria, Maximo_Acumulado, Drawdown). Es la **tabla de hechos**.
- **Indicadores**: el resumen. La columna C repite los cálculos con fórmulas de Excel para poder comprobarlos.

En Power BI: *Obtener datos → Excel → hoja Precios*. Crea una tabla de calendario y relaciónala por `Fecha`. Algunas medidas DAX:

```dax
Volatilidad Anual = STDEV.S ( Precios[Rentabilidad_Diaria] ) * SQRT ( 252 )

Drawdown Maximo = MIN ( Precios[Drawdown] )

Precio Ultimo =
VAR UltimaFecha = MAX ( Precios[Fecha] )
RETURN CALCULATE ( MAX ( Precios[Precio_Cierre] ), Precios[Fecha] = UltimaFecha )
```

Como son medidas, responden a los filtros. Si filtras el año 2025, te dan la volatilidad de ese año.

> **Ojo con Drawdown Maximo:** la columna `Drawdown` se calculó con el máximo de los 3 años completos. Si filtras un solo año, la medida te muestra la peor caída frente a ese máximo de 3 años, no frente al máximo de ese año.

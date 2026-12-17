"""
Análisis de riesgo de Bancolombia (CIB) con datos de Yahoo Finance.

Flujo del script:
    1) CARGAR    -> descarga 3 años de precios diarios y guarda una copia cruda en datos/
    2) LIMPIAR   -> deja una tabla ordenada: una fila por día, sin vacíos ni duplicados
    3) ANALIZAR  -> rentabilidad diaria, volatilidad anual y drawdown máximo
    4) EXPORTAR  -> dos gráficos (PNG) y un Excel en resultados/ listo para Power BI

Cómo correrlo (desde la carpeta del proyecto):
    .venv\\Scripts\\python.exe scripts\\analisis_riesgo_cib.py
"""

from datetime import date
from pathlib import Path

import matplotlib

matplotlib.use("Agg")  # Dibuja los gráficos directo a archivo, sin abrir ventanas
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd
import yfinance as yf
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# 0) CONFIGURACIÓN: todo lo que podrías querer cambiar está aquí arriba
# ---------------------------------------------------------------------------
TICKER = "CIB"           # ADR de Bancolombia en la Bolsa de Nueva York (precio en USD)
PERIODO = "3y"           # Últimos 3 años
DIAS_HABILES_ANIO = 252  # Días de negociación en un año (convención estándar)

# Rutas relativas a la carpeta del proyecto, sin importar desde dónde se corra
CARPETA_PROYECTO = Path(__file__).resolve().parent.parent
CARPETA_DATOS = CARPETA_PROYECTO / "datos"
CARPETA_RESULTADOS = CARPETA_PROYECTO / "resultados"

# Colores de los gráficos: un solo color por gráfico (cada gráfico tiene una sola serie)
COLOR_SERIE = "#257de0"   # azul
COLOR_TEXTO = "#191919"
COLOR_TEXTO_2 = "#666666"
COLOR_GRILLA = "#e5e5e5"


# ---------------------------------------------------------------------------
# 1) CARGAR
# ---------------------------------------------------------------------------
def cargar_precios(ticker: str, periodo: str) -> pd.DataFrame:
    """Descarga los precios diarios y guarda una copia cruda con la fecha de hoy."""
    # auto_adjust=True ajusta los precios por dividendos y splits.
    # Así la rentabilidad incluye los dividendos, que es lo correcto para medir
    # lo que realmente ganó un inversionista.
    crudo = yf.Ticker(ticker).history(period=periodo, auto_adjust=True)

    if crudo.empty:
        raise RuntimeError(f"Yahoo Finance no devolvió datos para {ticker}. Revisa tu internet.")

    # Copia cruda: nunca se modifica. El nombre lleva la fecha para no sobrescribir
    # descargas anteriores.
    CARPETA_DATOS.mkdir(exist_ok=True)
    ruta_crudo = CARPETA_DATOS / f"precios_{ticker}_crudo_{date.today():%Y-%m-%d}.csv"
    crudo.to_csv(ruta_crudo)
    print(f"[1] Descargados {len(crudo)} días. Copia cruda en: {ruta_crudo.name}")
    return crudo


# ---------------------------------------------------------------------------
# 2) LIMPIAR
# ---------------------------------------------------------------------------
def limpiar_precios(crudo: pd.DataFrame) -> pd.DataFrame:
    """Deja una tabla simple: Fecha, Precio_Cierre, Volumen."""
    df = crudo.copy()

    # Yahoo devuelve la fecha con zona horaria; Excel y Power BI la quieren sin ella
    df.index = df.index.tz_localize(None).normalize()

    df = (
        df[["Close", "Volume"]]
        .rename(columns={"Close": "Precio_Cierre", "Volume": "Volumen"})
        .rename_axis("Fecha")
        .reset_index()
    )

    # Quitar filas sin precio, fechas repetidas y ordenar de la más antigua a la más reciente
    filas_antes = len(df)
    df = (
        df.dropna(subset=["Precio_Cierre"])
        .drop_duplicates(subset="Fecha", keep="last")
        .sort_values("Fecha")
        .reset_index(drop=True)
    )
    print(f"[2] Limpieza: {filas_antes - len(df)} filas eliminadas, quedan {len(df)}")
    return df


# ---------------------------------------------------------------------------
# 3) ANALIZAR
# ---------------------------------------------------------------------------
def analizar(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Agrega rentabilidad y drawdown a cada día, y arma la tabla de indicadores."""
    df = df.copy()

    # Rentabilidad diaria simple: cuánto cambió el precio frente al día anterior.
    #   r_t = P_t / P_(t-1) - 1
    df["Rentabilidad_Diaria"] = df["Precio_Cierre"].pct_change()

    # Drawdown: cuánto está el precio por debajo del máximo alcanzado hasta ese día.
    #   DD_t = P_t / max(P_0 ... P_t) - 1   (siempre <= 0)
    df["Maximo_Acumulado"] = df["Precio_Cierre"].cummax()
    df["Drawdown"] = df["Precio_Cierre"] / df["Maximo_Acumulado"] - 1

    # --- Indicadores resumen ---
    r = df["Rentabilidad_Diaria"].dropna()
    anios = (df["Fecha"].iloc[-1] - df["Fecha"].iloc[0]).days / 365.25

    rent_total = df["Precio_Cierre"].iloc[-1] / df["Precio_Cierre"].iloc[0] - 1
    rent_anual = (1 + rent_total) ** (1 / anios) - 1            # Tasa compuesta anual (CAGR)
    vol_diaria = r.std()                                         # Desviación estándar muestral
    vol_anual = vol_diaria * np.sqrt(DIAS_HABILES_ANIO)          # Supone días independientes

    # Fecha del peor momento y del máximo previo a esa caída
    i_fondo = df["Drawdown"].idxmin()
    dd_max = df.loc[i_fondo, "Drawdown"]
    fecha_fondo = df.loc[i_fondo, "Fecha"]
    precio_pico = df.loc[i_fondo, "Maximo_Acumulado"]
    fecha_pico = df.loc[:i_fondo].loc[df["Precio_Cierre"] == precio_pico, "Fecha"].iloc[-1]

    indicadores = pd.DataFrame(
        [
            ("Ticker", TICKER, "Texto"),
            ("Fecha inicial", df["Fecha"].iloc[0].date(), "Fecha"),
            ("Fecha final", df["Fecha"].iloc[-1].date(), "Fecha"),
            ("Días con precio", len(df), "Número"),
            ("Precio inicial (USD)", df["Precio_Cierre"].iloc[0], "USD"),
            ("Precio final (USD)", df["Precio_Cierre"].iloc[-1], "USD"),
            ("Rentabilidad total", rent_total, "Porcentaje"),
            ("Rentabilidad anual compuesta", rent_anual, "Porcentaje"),
            ("Rentabilidad diaria promedio", r.mean(), "Porcentaje"),
            ("Volatilidad diaria", vol_diaria, "Porcentaje"),
            ("Volatilidad anual", vol_anual, "Porcentaje"),
            ("Drawdown máximo", dd_max, "Porcentaje"),
            ("Fecha del pico antes de la caída", fecha_pico.date(), "Fecha"),
            ("Fecha del fondo de la caída", fecha_fondo.date(), "Fecha"),
            ("Drawdown actual (último día)", df["Drawdown"].iloc[-1], "Porcentaje"),
            ("Peor día", r.min(), "Porcentaje"),
            ("Mejor día", r.max(), "Porcentaje"),
        ],
        columns=["Indicador", "Valor", "Formato"],
    )

    print(f"[3] Volatilidad anual: {vol_anual:.1%} | Drawdown máximo: {dd_max:.1%}")
    return df, indicadores


# ---------------------------------------------------------------------------
# 4) EXPORTAR: gráficos
# ---------------------------------------------------------------------------
def estilo_eje(ax, titulo: str, subtitulo: str):
    """Aplica un estilo limpio: grilla suave, sin bordes de sobra, títulos claros."""
    ax.set_title(titulo, loc="left", fontsize=13, fontweight="bold", color=COLOR_TEXTO, pad=22)
    ax.text(0, 1.02, subtitulo, transform=ax.transAxes, fontsize=9.5, color=COLOR_TEXTO_2)
    ax.grid(axis="y", color=COLOR_GRILLA, linewidth=1)
    ax.set_axisbelow(True)
    for lado in ("top", "right", "left"):
        ax.spines[lado].set_visible(False)
    ax.spines["bottom"].set_color(COLOR_GRILLA)
    ax.tick_params(colors=COLOR_TEXTO_2, length=0, labelsize=9)


def grafico_precio(df: pd.DataFrame, ruta: Path):
    fig, ax = plt.subplots(figsize=(10, 4.8), dpi=150)
    ax.plot(df["Fecha"], df["Precio_Cierre"], color=COLOR_SERIE, linewidth=2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    # Etiqueta solo el último precio (no se rotula cada punto)
    ultimo = df.iloc[-1]
    ax.scatter(ultimo["Fecha"], ultimo["Precio_Cierre"], color=COLOR_SERIE, s=36, zorder=3,
               edgecolor="white", linewidth=2)
    ax.annotate(f"${ultimo['Precio_Cierre']:,.2f}", (ultimo["Fecha"], ultimo["Precio_Cierre"]),
                xytext=(8, 0), textcoords="offset points", ha="left", va="center",
                fontsize=9, color=COLOR_TEXTO)
    # Espacio a la derecha para que la etiqueta quepa
    ax.set_xlim(df["Fecha"].iloc[0], df["Fecha"].iloc[-1] + pd.Timedelta(days=70))

    estilo_eje(ax, f"Precio de Bancolombia ({TICKER})",
               "Precio de cierre ajustado por dividendos, USD, últimos 3 años")
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_drawdown(df: pd.DataFrame, indicadores: pd.DataFrame, ruta: Path):
    fig, ax = plt.subplots(figsize=(10, 4.8), dpi=150)
    ax.fill_between(df["Fecha"], df["Drawdown"], 0, color=COLOR_SERIE, alpha=0.12, linewidth=0)
    ax.plot(df["Fecha"], df["Drawdown"], color=COLOR_SERIE, linewidth=2)
    ax.axhline(0, color=COLOR_TEXTO_2, linewidth=1)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(1.0, decimals=0))

    # Marca solo el peor punto (el drawdown máximo)
    fondo = df.loc[df["Drawdown"].idxmin()]
    ax.scatter(fondo["Fecha"], fondo["Drawdown"], color=COLOR_SERIE, s=36, zorder=3,
               edgecolor="white", linewidth=2)
    ax.annotate(f"Máximo: {fondo['Drawdown']:.1%}\n{fondo['Fecha']:%d-%b-%Y}",
                (fondo["Fecha"], fondo["Drawdown"]), xytext=(10, -4),
                textcoords="offset points", fontsize=9, color=COLOR_TEXTO, va="top")
    ax.set_ylim(fondo["Drawdown"] * 1.2, 0.02)

    estilo_eje(ax, f"Drawdown de Bancolombia ({TICKER})",
               "Caída del precio frente a su máximo anterior; 0% = el precio está en su máximo")
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


# ---------------------------------------------------------------------------
# 4) EXPORTAR: Excel
# ---------------------------------------------------------------------------
def exportar_excel(df: pd.DataFrame, indicadores: pd.DataFrame, ruta: Path):
    """
    Hoja 'Precios'     -> tabla de hechos diaria (lo que se carga en Power BI).
    Hoja 'Indicadores' -> resumen calculado en Python + la misma cifra con fórmula de Excel,
                          para que puedas comprobar el cálculo.
    """
    tabla = df[["Fecha", "Precio_Cierre", "Volumen", "Rentabilidad_Diaria",
                "Maximo_Acumulado", "Drawdown"]].copy()
    tabla.insert(0, "Ticker", TICKER)

    with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
        tabla.to_excel(writer, sheet_name="Precios", index=False)
        indicadores[["Indicador", "Valor"]].to_excel(writer, sheet_name="Indicadores", index=False)

        wb = writer.book
        hp, hi = wb["Precios"], wb["Indicadores"]
        n = len(tabla) + 1  # última fila con datos (la fila 1 es el encabezado)

        # --- Formato de la hoja Precios ---
        formatos = {"B": "yyyy-mm-dd", "C": "#,##0.00", "D": "#,##0",
                    "E": "0.00%", "F": "#,##0.00", "G": "0.00%"}
        for col, fmt in formatos.items():
            for celda in hp[col][1:]:
                celda.number_format = fmt
        hp.freeze_panes = "A2"
        hp.auto_filter.ref = f"A1:G{n}"

        # --- Columna de verificación con fórmulas reales de Excel ---
        # openpyxl escribe la fórmula en inglés; tu Excel en español la muestra
        # traducida automáticamente (STDEV.S -> DESVEST.M, SQRT -> RAIZ, MIN -> MIN).
        # STDEV.S lleva el prefijo _xlfn. porque es una función 'nueva' (Excel 2010+);
        # sin él, Excel mostraría #¿NOMBRE?.
        formulas = {
            "Rentabilidad total": f"=Precios!C{n}/Precios!C2-1",
            "Rentabilidad diaria promedio": f"=AVERAGE(Precios!E3:E{n})",
            "Volatilidad diaria": f"=_xlfn.STDEV.S(Precios!E3:E{n})",
            "Volatilidad anual": f"=_xlfn.STDEV.S(Precios!E3:E{n})*SQRT({DIAS_HABILES_ANIO})",
            "Drawdown máximo": f"=MIN(Precios!G2:G{n})",
            "Drawdown actual (último día)": f"=Precios!G{n}",
            "Peor día": f"=MIN(Precios!E3:E{n})",
            "Mejor día": f"=MAX(Precios!E3:E{n})",
        }
        hi["C1"] = "Verificación (fórmula Excel)"
        for fila, (nombre, formato) in enumerate(
            zip(indicadores["Indicador"], indicadores["Formato"]), start=2
        ):
            fmt = {"Porcentaje": "0.00%", "USD": "#,##0.00", "Fecha": "yyyy-mm-dd",
                   "Número": "#,##0"}.get(formato, "General")
            hi[f"B{fila}"].number_format = fmt
            if nombre in formulas:
                hi[f"C{fila}"] = formulas[nombre]
                hi[f"C{fila}"].number_format = fmt

        # --- Encabezados en negrita y anchos de columna ---
        for hoja in (hp, hi):
            for celda in hoja[1]:
                celda.font = Font(bold=True)
                celda.fill = PatternFill("solid", fgColor="E8EEF7")
            for i, col in enumerate(hoja.columns, start=1):
                ancho = max(len(str(c.value)) if c.value is not None else 0 for c in col[:50])
                hoja.column_dimensions[get_column_letter(i)].width = min(max(ancho + 2, 12), 40)


# ---------------------------------------------------------------------------
# PROGRAMA PRINCIPAL
# ---------------------------------------------------------------------------
def main():
    CARPETA_RESULTADOS.mkdir(exist_ok=True)

    crudo = cargar_precios(TICKER, PERIODO)                 # 1) Cargar
    precios = limpiar_precios(crudo)                       # 2) Limpiar
    precios, indicadores = analizar(precios)               # 3) Analizar

    # 4) Exportar
    grafico_precio(precios, CARPETA_RESULTADOS / "grafico_precio_CIB.png")
    grafico_drawdown(precios, indicadores, CARPETA_RESULTADOS / "grafico_drawdown_CIB.png")
    exportar_excel(precios, indicadores, CARPETA_RESULTADOS / "riesgo_CIB.xlsx")
    print(f"[4] Resultados guardados en: {CARPETA_RESULTADOS}")

    print("\nResumen:")
    print(indicadores[["Indicador", "Valor"]].to_string(index=False))


if __name__ == "__main__":
    main()

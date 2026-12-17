"""
Genera el tablero de Power BI como proyecto .pbip (archivos de texto).

Un .pbip es la versión "en texto" de un .pbix: el modelo de datos (tablas,
relaciones, medidas DAX) y el reporte (páginas y gráficos) quedan en archivos
JSON. Ventaja: se puede guardar en GitHub y ver qué cambió entre versiones.

Requisito: haber corrido antes scripts/analisis_riesgo_cib.py (crea el Excel).

Cómo correrlo (desde la carpeta del proyecto):
    .venv\\Scripts\\python.exe scripts\\crear_tablero_pbip.py
Luego abre powerbi\\Tablero_CIB.pbip con Power BI Desktop y pulsa "Actualizar".
"""

import json
import shutil
import subprocess
import uuid
from pathlib import Path

CARPETA_PROYECTO = Path(__file__).resolve().parent.parent
RUTA_EXCEL = CARPETA_PROYECTO / "resultados" / "riesgo_CIB.xlsx"
CARPETA_PBI = CARPETA_PROYECTO / "powerbi"
NOMBRE = "Tablero_CIB"

AZUL = "#257de0"  # mismo color de los gráficos de Python


def escribir_json(ruta: Path, contenido: dict):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(json.dumps(contenido, ensure_ascii=False, indent=2), encoding="utf-8")


# ---------------------------------------------------------------------------
# 1) MODELO DE DATOS (model.bim)
#    Modelo estrella mínimo: Precios (hechos) -> Calendario (dimensión de fechas)
# ---------------------------------------------------------------------------
# Power Query (M): lee la hoja "Precios" del Excel y fija el tipo de cada columna
M_PRECIOS = """let
    Origen = Excel.Workbook(File.Contents(RutaExcel), null, true),
    Hoja = Origen{[Item="Precios", Kind="Sheet"]}[Data],
    Encabezados = Table.PromoteHeaders(Hoja, [PromoteAllScalars=true]),
    Tipos = Table.TransformColumnTypes(Encabezados, {
        {"Ticker", type text}, {"Fecha", type date}, {"Precio_Cierre", type number},
        {"Volumen", Int64.Type}, {"Rentabilidad_Diaria", type number},
        {"Maximo_Acumulado", type number}, {"Drawdown", type number}})
in
    Tipos"""

# Power Query (M): calendario con todos los días entre la primera y la última fecha
M_CALENDARIO = """let
    Inicio = List.Min(Precios[Fecha]),
    Fin = List.Max(Precios[Fecha]),
    Dias = List.Dates(Inicio, Duration.Days(Fin - Inicio) + 1, #duration(1, 0, 0, 0)),
    Tabla = Table.FromList(Dias, Splitter.SplitByNothing(), {"Fecha"}),
    Tipo = Table.TransformColumnTypes(Tabla, {{"Fecha", type date}}),
    ConAnio = Table.AddColumn(Tipo, "Año", each Date.Year([Fecha]), Int64.Type),
    ConMesNum = Table.AddColumn(ConAnio, "MesNum", each Date.Month([Fecha]), Int64.Type),
    ConMes = Table.AddColumn(ConMesNum, "Mes", each Date.ToText([Fecha], [Format="MMM", Culture="es-CO"]), type text)
in
    ConMes"""


def columna(nombre, tipo, formato=None, resumen="none", **extra):
    c = {"name": nombre, "dataType": tipo, "sourceColumn": nombre, "summarizeBy": resumen}
    if formato:
        c["formatString"] = formato
    c.update(extra)
    return c


PCT = "0.0%;-0.0%;0.0%"
USD = "\\$#,0.00;-\\$#,0.00;\\$#,0.00"

# Medidas DAX: cada una responde al filtro de fechas del tablero
MEDIDAS = [
    # Precio del día (en el gráfico, cada punto es un día)
    ("Precio", "AVERAGE ( Precios[Precio_Cierre] )", USD),
    # Precio del último día dentro del filtro
    ("Precio Ultimo",
     "VAR UltimaFecha = MAX ( Precios[Fecha] )\n"
     "RETURN CALCULATE ( MAX ( Precios[Precio_Cierre] ), Precios[Fecha] = UltimaFecha )", USD),
    # Rentabilidad entre el primer y el último día del filtro
    ("Rentabilidad Periodo",
     "VAR FechaIni = MIN ( Precios[Fecha] )\n"
     "VAR FechaFin = MAX ( Precios[Fecha] )\n"
     "VAR PrecioIni = CALCULATE ( MAX ( Precios[Precio_Cierre] ), Precios[Fecha] = FechaIni )\n"
     "VAR PrecioFin = CALCULATE ( MAX ( Precios[Precio_Cierre] ), Precios[Fecha] = FechaFin )\n"
     "RETURN DIVIDE ( PrecioFin, PrecioIni ) - 1", PCT),
    # Volatilidad anualizada: desviación estándar diaria x raíz de 252
    ("Volatilidad Anual", "STDEV.S ( Precios[Rentabilidad_Diaria] ) * SQRT ( 252 )", PCT),
    # Drawdown del día (para el gráfico) y el peor del período (para la tarjeta)
    ("Drawdown Diario", "MIN ( Precios[Drawdown] )", PCT),
    ("Drawdown Maximo", "MIN ( Precios[Drawdown] )", PCT),
    ("Drawdown Actual",
     "VAR UltimaFecha = MAX ( Precios[Fecha] )\n"
     "RETURN CALCULATE ( MIN ( Precios[Drawdown] ), Precios[Fecha] = UltimaFecha )", PCT),
]

modelo = {
    "name": "SemanticModel",
    "compatibilityLevel": 1567,
    "model": {
        "culture": "es-CO",
        "sourceQueryCulture": "es-CO",
        "defaultPowerBIDataSourceVersion": "powerBI_V3",
        "dataAccessOptions": {"legacyRedirects": True, "returnErrorValuesAsNull": True},
        "tables": [
            {
                "name": "Precios",
                "columns": [
                    columna("Ticker", "string"),
                    columna("Fecha", "dateTime", "yyyy-mm-dd"),
                    columna("Precio_Cierre", "double", USD),
                    columna("Volumen", "int64", "#,0", "sum"),
                    columna("Rentabilidad_Diaria", "double", PCT),
                    columna("Maximo_Acumulado", "double", USD),
                    columna("Drawdown", "double", PCT),
                ],
                "partitions": [{"name": "Precios", "mode": "import",
                                "source": {"type": "m", "expression": M_PRECIOS}}],
                "measures": [{"name": n, "expression": e, "formatString": f} for n, e, f in MEDIDAS],
            },
            {
                "name": "Calendario",
                "dataCategory": "Time",
                "columns": [
                    columna("Fecha", "dateTime", "yyyy-mm-dd", isKey=True),
                    columna("Año", "int64"),
                    columna("MesNum", "int64"),
                    columna("Mes", "string", sortByColumn="MesNum"),
                ],
                "partitions": [{"name": "Calendario", "mode": "import",
                                "source": {"type": "m", "expression": M_CALENDARIO}}],
            },
        ],
        # Relación: muchos días en Precios -> un día en Calendario
        "relationships": [{
            "name": "Precios_Calendario",
            "fromTable": "Precios", "fromColumn": "Fecha",
            "toTable": "Calendario", "toColumn": "Fecha",
        }],
        # Parámetro con la ruta del Excel (cámbialo en Power Query si mueves la carpeta)
        "expressions": [{
            "name": "RutaExcel",
            "kind": "m",
            "expression": f'"{RUTA_EXCEL}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]',
        }],
        "annotations": [{"name": "__PBI_TimeIntelligenceEnabled", "value": "0"}],
    },
}

# ---------------------------------------------------------------------------
# 2) REPORTE en formato PBIR: una carpeta por página y un archivo por gráfico
#    (formato que usa Power BI Desktop desde 2025)
# ---------------------------------------------------------------------------
ESQUEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition"
TEMA_BASE = "Fluent2-CY26SU12"  # tema que trae Power BI Desktop instalado


def literal(valor):
    return {"expr": {"Literal": {"Value": valor}}}


def campo(tabla, nombre, es_medida):
    """Referencia a una columna o medida del modelo, como la usa un gráfico."""
    clave = "Measure" if es_medida else "Column"
    return {"field": {clave: {"Expression": {"SourceRef": {"Entity": tabla}}, "Property": nombre}},
            "queryRef": f"{tabla}.{nombre}", "nativeQueryRef": nombre}


def titulo(texto):
    return {"title": [{"properties": {"show": literal("true"), "text": literal(f"'{texto}'")}}]}


def visual(nombre, x, y, w, h, config):
    return {"$schema": f"{ESQUEMA}/visualContainer/1.8.0/schema.json",
            "name": nombre,
            "position": {"x": x, "y": y, "z": 0, "width": w, "height": h},
            "visual": config}


def tarjeta(nombre, x, medida, texto):
    return visual(nombre, x, 90, 240, 110, {
        "visualType": "card",
        "query": {"queryState": {"Values": {"projections": [campo("Precios", medida, True)]}}},
        "objects": {"categoryLabels": [{"properties": {"show": literal("false")}}]},
        "visualContainerObjects": titulo(texto)})


def grafico(nombre, tipo, y, medida, texto):
    fecha = campo("Calendario", "Fecha", False)
    fecha["active"] = True
    return visual(nombre, 20, y, 1240, 240, {
        "visualType": tipo,
        "query": {"queryState": {
            "Category": {"projections": [fecha]},
            "Y": {"projections": [campo("Precios", medida, True)]}}},
        "objects": {"dataPoint": [{"properties": {"fill": {"solid": {"color": literal(f"'{AZUL}'")}}}}],
                    "legend": [{"properties": {"show": literal("false")}}]},
        "visualContainerObjects": titulo(texto)})


titulo_pagina = visual("titulo", 20, 10, 860, 60, {
    "visualType": "textbox",
    "objects": {"general": [{"properties": {"paragraphs": [
        {"textRuns": [{"value": "Riesgo y rentabilidad de Bancolombia (CIB)",
                       "textStyle": {"fontWeight": "bold", "fontSize": "20pt"}}]},
        {"textRuns": [{"value": "ADR en NYSE, USD, precios ajustados por dividendos",
                       "textStyle": {"fontSize": "10pt", "color": "#666666"}}]},
    ]}}]}})

filtro_fechas = visual("filtroFechas", 900, 10, 360, 70, {
    "visualType": "slicer",
    "query": {"queryState": {"Values": {"projections": [campo("Calendario", "Fecha", False)]}}},
    "objects": {"data": [{"properties": {"mode": literal("'Between'")}}]},
    "visualContainerObjects": titulo("Período")})

VISUALES = [
    titulo_pagina,
    filtro_fechas,
    tarjeta("kpiPrecio", 20, "Precio Ultimo", "Precio último (USD)"),
    tarjeta("kpiRent", 270, "Rentabilidad Periodo", "Rentabilidad del período"),
    tarjeta("kpiVol", 520, "Volatilidad Anual", "Volatilidad anual"),
    tarjeta("kpiDDMax", 770, "Drawdown Maximo", "Drawdown máximo"),
    tarjeta("kpiDDAct", 1020, "Drawdown Actual", "Drawdown al final del período"),
    grafico("graficoPrecio", "lineChart", 215, "Precio", "Precio de cierre (USD)"),
    grafico("graficoDrawdown", "areaChart", 465, "Drawdown Diario",
            "Drawdown: caída frente al máximo anterior"),
]
for orden, v in enumerate(VISUALES):  # orden de capas y de navegación con teclado
    v["position"]["z"] = orden
    v["position"]["tabOrder"] = orden

REPORTE = {
    "$schema": f"{ESQUEMA}/report/1.3.0/schema.json",
    "themeCollection": {"baseTheme": {"name": TEMA_BASE, "reportVersionAtImport": "5.80",
                                      "type": "SharedResources"}},
    "layoutOptimization": "None",
    "resourcePackages": [{"name": "SharedResources", "type": "SharedResources", "items": [
        {"name": TEMA_BASE, "path": f"BaseThemes/{TEMA_BASE}.json", "type": "BaseTheme"}]}],
}
PAGINA = {"$schema": f"{ESQUEMA}/page/1.5.0/schema.json", "name": "resumen",
          "displayName": "Resumen", "displayOption": "FitToPage", "width": 1280, "height": 720}


# ---------------------------------------------------------------------------
# 3) ESCRIBIR LOS ARCHIVOS DEL PROYECTO
# ---------------------------------------------------------------------------
def plataforma(tipo):
    return {"$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
            "metadata": {"type": tipo, "displayName": NOMBRE},
            "config": {"version": "2.0", "logicalId": str(uuid.uuid5(uuid.NAMESPACE_URL, NOMBRE + tipo))}}


def buscar_tema_base() -> Path:
    """Copia el tema desde la instalación de Power BI Desktop (versión Microsoft Store)."""
    # La carpeta WindowsApps no se puede listar, así que se le pide la ruta a Windows
    salida = subprocess.run(
        ["powershell", "-NoProfile", "-Command",
         "(Get-AppxPackage -Name Microsoft.MicrosoftPowerBIDesktop).InstallLocation"],
        capture_output=True, text=True).stdout.strip()
    tema = Path(salida) / "bin/WebView2Resources/minerva/sharedresources/BaseThemes" / f"{TEMA_BASE}.json"
    if not salida or not tema.exists():
        raise FileNotFoundError(f"No encontré el tema {TEMA_BASE} en la instalación de Power BI.")
    return tema


def main():
    if not RUTA_EXCEL.exists():
        raise FileNotFoundError("Primero corre scripts/analisis_riesgo_cib.py para crear el Excel.")

    rep = CARPETA_PBI / f"{NOMBRE}.Report"
    sm = CARPETA_PBI / f"{NOMBRE}.SemanticModel"

    # El reporte se regenera completo: se borran solo las carpetas que crea este script
    for generado in (rep / "definition", rep / "StaticResources"):
        shutil.rmtree(generado, ignore_errors=True)
    (rep / "report.json").unlink(missing_ok=True)  # formato antiguo

    escribir_json(CARPETA_PBI / f"{NOMBRE}.pbip", {
        "version": "1.0", "artifacts": [{"report": {"path": f"{NOMBRE}.Report"}}],
        "settings": {"enableAutoRecovery": True}})

    # --- Reporte ---
    escribir_json(rep / "definition.pbir", {
        "version": "4.0", "datasetReference": {"byPath": {"path": f"../{NOMBRE}.SemanticModel"}}})
    d = rep / "definition"
    escribir_json(d / "version.json", {"$schema": f"{ESQUEMA}/versionMetadata/1.0.0/schema.json",
                                       "version": "2.0.0"})
    escribir_json(d / "report.json", REPORTE)
    escribir_json(d / "pages" / "pages.json", {"$schema": f"{ESQUEMA}/pagesMetadata/1.1.0/schema.json",
                                               "pageOrder": ["resumen"], "activePageName": "resumen"})
    escribir_json(d / "pages" / "resumen" / "page.json", PAGINA)
    for v in VISUALES:
        escribir_json(d / "pages" / "resumen" / "visuals" / v["name"] / "visual.json", v)
    destino_tema = rep / "StaticResources" / "SharedResources" / "BaseThemes" / f"{TEMA_BASE}.json"
    destino_tema.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(buscar_tema_base(), destino_tema)
    escribir_json(rep / ".platform", plataforma("Report"))

    # --- Modelo semántico ---
    escribir_json(sm / "definition.pbism", {"version": "1.0", "settings": {}})
    escribir_json(sm / "model.bim", modelo)
    escribir_json(sm / ".platform", plataforma("SemanticModel"))
    print(f"Proyecto creado: {CARPETA_PBI / (NOMBRE + '.pbip')}")


if __name__ == "__main__":
    main()

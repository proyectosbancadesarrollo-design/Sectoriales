"""
Ficha sectorial por código SCIAN: se elige primero la actividad (sector → subsector → rama →
subrama → clase) y después se muestra toda la información disponible para ese código.

Ejecutar:
    pip install streamlit pandas plotly openpyxl
    streamlit run v_prueba.py      (o pon VERSION_ACTUAL = "v_prueba.py" en app.py)

Archivos (en `data/intermediate/`) y en qué sección se usan:
    scian.xlsx            Catálogo SCIAN: selector en cascada y árbol de cada fuente
    pib.xlsx              1 · PIB trimestral (todas las actividades, hasta rama)
    puestos.csv           2 · Puestos de trabajo ocupados remunerados (SCNM, anual, hasta rama)
                          (lo genera `python scripts/puestos.py` desde raw/CBS_10.csv)
    emim_po_indice.csv    Manufactura · EMIM · Índice de personal ocupado total publicado por el INEGI (hasta clase)
                          (lo genera `python scripts/emim_po_indice.py` desde raw/emim_po_indice)
    emim_po.xlsx          Manufactura · EMIM · Personal ocupado, número de personas (hasta clase)
    emim_vppe.xlsx        Manufactura · EMIM · Valor de producción (hasta clase)
    emim_ivfp.csv         Manufactura · EMIM · Índice de volumen físico (hasta clase)
    emec_po.xlsx          Comercio · EMEC · Personal ocupado (índice, hasta rama)
    emec_ipsbs.xlsx       Comercio · EMEC · Ingresos (índice, hasta rama)
    emec_remuneraciones.xlsx  Comercio · EMEC · Remuneraciones totales (índice, hasta rama)
                          (lo genera `python scripts/emec_remuneraciones.py` desde emec_ingresos.csv)
    emec_gastos.xlsx      Comercio · EMEC · Gastos por consumo de bienes y servicios (índice, hasta rama)
                          (lo genera `python scripts/emec_gastos.py` desde emec_ingresos.csv)
    ems_po.xlsx           Servicios · EMS · Personal ocupado (índice, hasta rama)
    ems_ipsbs.xlsx        Servicios · EMS · Ingresos (índice, hasta rama)
    ems_gastos.xlsx       Servicios · EMS · Gastos por consumo de bienes y servicios (índice, hasta rama)
    ems_remuneraciones.xlsx  Servicios · EMS · Remuneraciones totales (índice, hasta rama)
                          (los genera `python scripts/ems_gastos_remuneraciones.py` desde la API del INEGI)
    enec_vac.xlsx         Construcción · ENEC · Valor de la producción por tipo de obra
    dic_construccion.xlsx Diccionario SCIAN (sector 23) → tipo(s) de obra de la ENEC
    denue.csv             Establecimientos (DENUE) por clase, entidad y tamaño
    denue_razones.csv     DENUE · establecimientos de 101 y más personas por razón social
                          (lo genera `python scripts/denue_razones.py` desde raw/denue)
    censos_ue_po.csv      Censos Económicos 2024 · Unidades económicas y personal ocupado por entidad
                          (lo genera `python scripts/censos_ue.py` desde raw/censos/CensosEconomicos.xlsx)
    ied.csv               Inversión Extranjera Directa por sector, subsector y rama (SE · RNIE, trimestral)
                          (lo genera `python scripts/ied.py` desde raw/2026_3T_Flujos_EF_OR_11A.xlsx)
    comercio_exterior.csv Exportaciones e importaciones anuales por producto TIGIE con su clase SCIAN (Banxico)
                          (lo genera `python scripts/comercio_exterior.py` desde raw/banxico_comercio)
    trademap.csv          Exportaciones e importaciones anuales por rama (pestaña «Comercio internacional»)
                          (lo genera `python scripts/trademap.py` desde raw/trademap)
    censos_ingresos.csv   Censos Económicos 2024 · Ingresos nacionales por código (pestaña «Presentación»)
                          (lo genera `python scripts/censos_ingresos.py` desde raw/censos/tr_ce_*_2024.csv)
    emec_ingresos.csv     EMEC · todos los índices por rama; de aquí salen los gastos (pestaña «Presentación»)

Clasificador (misma lógica que dash.py):
    * La jerarquía sale del propio pcódigo SCIAN: el padre de 311110 es 31111, luego 3111, 311
      y 31-33 (los sectores 31/32/33 y 48/49 se agrupan en sus rangos).
    * Cada fuente solo aparece si cubre el sector del código elegido.
    * Un código con dato en la fuente se muestra tal cual ("exacto").
    * Si no tiene dato pero la fuente es aditiva y sus componentes sí, se calcula como la
      suma de sus componentes ("suma de componentes").
    * ENEC: cada código SCIAN es la suma de los tipos de obra que le asigna el diccionario.
    * Si no hay manera de obtener el dato, se muestra el ancestro más cercano que lo tenga
      ("aproximado").
"""

from __future__ import annotations

import difflib
import html
import unicodedata
from functools import partial
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from scripts.calendario_fuentes import CALENDARIO, fechas_de
from scripts.censos_ue import cargar_base as cargar_base_censos
from scripts.censos_ue import por_entidad as por_entidad_censos
from scripts.comercio_exterior import CAMBIOS_TARIFA, PARCIAL
from scripts.ied import TOTAL as TOTAL_IED
from scripts.ied import acumulados as acumulados_ied
from scripts.ied import monto_periodo as monto_periodo_ied
from scripts.ied import periodo_valido as periodo_valido_ied
from scripts.lamina import CSS as CSS_LAMINA
from scripts.lamina import html_lamina, proyectar_estados, svg_mapa

try:  # solo para descargar la presentación: si faltan python-pptx o reportlab, el tablero funciona sin esos botones
    from scripts.graficas_lamina import cupo, html_graficas, leer_figura, presentacion_pdf, presentacion_pptx
except ImportError:
    cupo = html_graficas = leer_figura = presentacion_pdf = presentacion_pptx = None

st.set_page_config(page_title="Ficha sectorial SCIAN", page_icon="📊", layout="wide",
                   initial_sidebar_state="expanded")

# --------------------------------------------------------------------------------------
# Paleta categórica (orden fijo; el color sigue a la entidad, no a su rango)
# --------------------------------------------------------------------------------------
# Paleta institucional: vino, dorado, verde y rosa, más variantes para llegar a 8 series
PALETA = ["#761B37", "#977547", "#375B4E", "#B82A56",
          "#C9A77C", "#6E9A88", "#E07A98", "#3E0E1D"]
GRIS_RESTO = "#9c9c9c"
COLOR_PADRE = "#191919"
MAX_SERIES = len(PALETA)

# Título general del tablero (vino = primaryColor del tema; dorado de la paleta institucional)
st.markdown(
    f"<div style='color:{PALETA[0]}; font-size:2.8rem; font-weight:800; letter-spacing:-0.5px; "
    f"line-height:1.1; padding-bottom:10px; margin-bottom:20px; border-bottom:3px solid {PALETA[1]};'>"
    "Ficha Sectoriales</div>",
    unsafe_allow_html=True,
)

CARPETA = Path("data/intermediate")
RUTA_SCIAN = CARPETA / "scian.xlsx"
RUTA_DIC_CONSTRUCCION = CARPETA / "dic_construccion.xlsx"
RUTA_DENUE = CARPETA / "denue.csv"
RUTA_DENUE_RAZONES = CARPETA / "denue_razones.csv"  # lo genera `python scripts/denue_razones.py`
RUTA_CENSOS_PO = CARPETA / "censos_ue_po.csv"
RUTA_IED = CARPETA / "ied.csv"  # lo genera `python scripts/ied.py`
RUTA_COMERCIO = CARPETA / "comercio_exterior.csv"  # lo genera `python scripts/comercio_exterior.py`
RUTA_TRADEMAP = CARPETA / "trademap.csv"  # lo genera `python scripts/trademap.py`
RUTA_EMEC_GASTOS = CARPETA / "emec_ingresos.csv"  # columna K000A = gastos por consumo de bienes y servicios
RUTA_CENSOS_INGRESOS = CARPETA / "censos_ingresos.csv"  # lo genera `python scripts/censos_ingresos.py`

# Cada fuente declara su frecuencia, si es aditiva (se puede sumar) y su nodo raíz.
#   restringir: el árbol se limita a los sectores SCIAN que aparecen en el archivo.
#   titulo_raiz: nombre del nodo raíz cuando el archivo no trae un renglón de total.
FUENTES = {
    "PIB trimestral (precios constantes)": dict(
        tipo="scian", archivo="pib.xlsx", freq="Q", aditivo=True, raiz="TOTAL",
        restringir=False, unidades="MDP (precios constantes)"),
    "Puestos de trabajo ocupados remunerados": dict(
        tipo="scian", archivo="puestos.csv", freq="A", aditivo=True, raiz="TOTAL",
        restringir=False, unidades="Puestos de trabajo",
        nota="INEGI · SCNM, Cuenta de Bienes y Servicios (base 2018). Puestos dependientes de la razón social; "
             "el último año es preliminar. En el sector 11 incluye el total de puestos (remunerados y no "
             "remunerados)."),
    "EMIM · Índice de personal ocupado": dict(
        tipo="scian", archivo="emim_po_indice.csv", freq="M", aditivo=False, raiz="31-33",
        restringir=True, unidades="Índice (2018 = 100)",
        nota="Índice de personal ocupado total que publica el INEGI (base 2018 = 100). Es la referencia para medir "
             "el crecimiento del empleo en la manufactura."),
    "EMIM · Personal ocupado": dict(
        tipo="scian", archivo="emim_po.xlsx", freq="M", aditivo=True, raiz="31-33",
        restringir=True, unidades="Personas",
        nota="Número de personas: sirve para ver tamaño, composición y participaciones. Sus variaciones pueden "
             "diferir de las del índice publicado por el INEGI; para medir crecimiento usa el índice."),
    "EMIM · Valor de producción": dict(
        tipo="scian", archivo="emim_vppe.xlsx", freq="M", aditivo=True, raiz="31-33",
        restringir=True, unidades="Miles de pesos corrientes"),
    "EMIM · Índice de volumen físico": dict(
        tipo="scian", archivo="emim_ivfp.csv", freq="M", aditivo=False, raiz="31-33",
        restringir=True, unidades="Índice"),
    "EMEC · Personal ocupado": dict(
        tipo="scian", archivo="emec_po.xlsx", freq="M", aditivo=False, raiz="COMERCIO",
        restringir=True, titulo_raiz="Comercio (43 y 46)", unidades="Índice"),
    "EMEC · Ingresos por suministro de bienes y servicios": dict(
        tipo="scian", archivo="emec_ipsbs.xlsx", freq="M", aditivo=False, raiz="COMERCIO",
        restringir=True, titulo_raiz="Comercio (43 y 46)", unidades="Índice"),
    "EMEC · Gastos por consumo de bienes y servicios": dict(
        tipo="scian", archivo="emec_gastos.xlsx", freq="M", aditivo=False, raiz="COMERCIO",
        restringir=True, titulo_raiz="Comercio (43 y 46)", unidades="Índice"),
    "EMEC · Remuneraciones totales": dict(
        tipo="scian", archivo="emec_remuneraciones.xlsx", freq="M", aditivo=False, raiz="COMERCIO",
        restringir=True, titulo_raiz="Comercio (43 y 46)", unidades="Índice"),
    "EMS · Personal ocupado": dict(
        tipo="scian", archivo="ems_po.xlsx", freq="M", aditivo=False, raiz="SERVICIOS",
        restringir=True, titulo_raiz="Servicios privados no financieros", unidades="Índice"),
    "EMS · Ingresos por suministro de bienes y servicios": dict(
        tipo="scian", archivo="ems_ipsbs.xlsx", freq="M", aditivo=False, raiz="SERVICIOS",
        restringir=True, titulo_raiz="Servicios privados no financieros", unidades="Índice"),
    "EMS · Gastos por consumo de bienes y servicios": dict(
        tipo="scian", archivo="ems_gastos.xlsx", freq="M", aditivo=False, raiz="SERVICIOS",
        restringir=True, titulo_raiz="Servicios privados no financieros", unidades="Índice"),
    "EMS · Remuneraciones totales": dict(
        tipo="scian", archivo="ems_remuneraciones.xlsx", freq="M", aditivo=False, raiz="SERVICIOS",
        restringir=True, titulo_raiz="Servicios privados no financieros", unidades="Índice"),
    "ENEC · Valor de la producción de obras": dict(
        tipo="enec", archivo="enec_vac.xlsx", freq="M", aditivo=True, raiz="23",
        restringir=True, unidades="Miles de pesos"),
}

# Secciones de la ficha, en orden. Cada una aparece solo si alguna de sus fuentes cubre el código.
SECCIONES = [
    ("Producto Interno Bruto", ["PIB trimestral (precios constantes)"]),
    ("Puestos de trabajo ocupados remunerados", ["Puestos de trabajo ocupados remunerados"]),
    ("Manufactura · Encuesta Mensual de la Industria Manufacturera (EMIM)",
     ["EMIM · Valor de producción", "EMIM · Índice de volumen físico", "EMIM · Índice de personal ocupado",
      "EMIM · Personal ocupado"]),
    ("Comercio · Encuesta Mensual sobre Empresas Comerciales (EMEC)",
     ["EMEC · Ingresos por suministro de bienes y servicios", "EMEC · Gastos por consumo de bienes y servicios",
      "EMEC · Personal ocupado",
      "EMEC · Remuneraciones totales"]),
    ("Servicios · Encuesta Mensual de Servicios (EMS)",
     ["EMS · Ingresos por suministro de bienes y servicios", "EMS · Gastos por consumo de bienes y servicios",
      "EMS · Personal ocupado", "EMS · Remuneraciones totales"]),
    ("Construcción · Encuesta Nacional de Empresas Constructoras (ENEC)",
     ["ENEC · Valor de la producción de obras"]),
]

MESES = {1: "Ene", 2: "Feb", 3: "Mar", 4: "Abr", 5: "May", 6: "Jun",
         7: "Jul", 8: "Ago", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dic"}
# Plotly escribe las fechas en inglés salvo que se le dé el idioma; así los meses salen en español en el eje
# y al pasar el cursor, también al hacer zoom. Los números conservan el formato 1,234.5
CONFIG_ES = {"locale": "es", "locales": {"es": {"dictionary": {}, "format": {
    "days": ["domingo", "lunes", "martes", "miércoles", "jueves", "viernes", "sábado"],
    "shortDays": ["dom", "lun", "mar", "mié", "jue", "vie", "sáb"],
    "months": ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre",
               "Octubre", "Noviembre", "Diciembre"],
    "shortMonths": list(MESES.values()),
    "date": "%d/%m/%Y", "decimal": ".", "thousands": ","}}}}
# Leyenda arriba de la gráfica: abajo se encimaba con las etiquetas de los meses
LEYENDA_ARRIBA = dict(orientation="h", yanchor="bottom", y=1.03, x=0, xanchor="left")

ENTIDADES = {
    "01": "Aguascalientes", "02": "Baja California", "03": "Baja California Sur", "04": "Campeche",
    "05": "Coahuila", "06": "Colima", "07": "Chiapas", "08": "Chihuahua", "09": "Ciudad de México",
    "10": "Durango", "11": "Guanajuato", "12": "Guerrero", "13": "Hidalgo", "14": "Jalisco",
    "15": "Estado de México", "16": "Michoacán", "17": "Morelos", "18": "Nayarit", "19": "Nuevo León",
    "20": "Oaxaca", "21": "Puebla", "22": "Querétaro", "23": "Quintana Roo", "24": "San Luis Potosí",
    "25": "Sinaloa", "26": "Sonora", "27": "Tabasco", "28": "Tamaulipas", "29": "Tlaxcala",
    "30": "Veracruz", "31": "Yucatán", "32": "Zacatecas",
}
TAMANOS = ["0 a 5 personas", "6 a 10 personas", "11 a 30 personas", "31 a 50 personas",
           "51 a 100 personas", "101 a 250 personas", "251 y más personas"]

# --------------------------------------------------------------------------------------
# Mapa de establecimientos por entidad (DENUE)
# --------------------------------------------------------------------------------------
RUTA_GEOJSON = Path("data/geo/mexico_estados.json")
URL_GEOJSON = "https://raw.githubusercontent.com/angelnmara/geojson/master/mexicoHigh.json"

# Clave INEGI de entidad → nombre tal como aparece en el GeoJSON (featureidkey="properties.name")
CVE_A_GEO = {
    "01": "Aguascalientes", "02": "Baja California", "03": "Baja California Sur", "04": "Campeche",
    "05": "Coahuila", "06": "Colima", "07": "Chiapas", "08": "Chihuahua", "09": "Ciudad de México",
    "10": "Durango", "11": "Guanajuato", "12": "Guerrero", "13": "Hidalgo", "14": "Jalisco",
    "15": "México", "16": "Michoacán", "17": "Morelos", "18": "Nayarit", "19": "Nuevo León",
    "20": "Oaxaca", "21": "Puebla", "22": "Querétaro", "23": "Quintana Roo", "24": "San Luis Potosí",
    "25": "Sinaloa", "26": "Sonora", "27": "Tabasco", "28": "Tamaulipas", "29": "Tlaxcala",
    "30": "Veracruz", "31": "Yucatán", "32": "Zacatecas",
}

# Nombre canónico en MAYÚSCULAS y sin acentos → nombre del GeoJSON (el de Luis). Sirve para cruzar
# fuentes que traen el nombre del estado en vez de la clave; el mapa del DENUE usa CVE_A_GEO.
NAME_NORMALIZER = {"AGUASCALIENTES": "Aguascalientes", "BAJA CALIFORNIA": "Baja California", "BAJA CALIFORNIA SUR": "Baja California Sur", "CAMPECHE": "Campeche", "CHIAPAS": "Chiapas", "CHIHUAHUA": "Chihuahua", "CIUDAD DE MEXICO": "Ciudad de México", "COAHUILA": "Coahuila", "COLIMA": "Colima", "DURANGO": "Durango", "ESTADO DE MEXICO": "México", "GUANAJUATO": "Guanajuato", "GUERRERO": "Guerrero", "HIDALGO": "Hidalgo", "JALISCO": "Jalisco", "MICHOACAN": "Michoacán", "MORELOS": "Morelos", "NAYARIT": "Nayarit", "NUEVO LEON": "Nuevo León", "OAXACA": "Oaxaca", "PUEBLA": "Puebla", "QUERETARO": "Querétaro", "QUINTANA ROO": "Quintana Roo", "SAN LUIS POTOSI": "San Luis Potosí", "SINALOA": "Sinaloa", "SONORA": "Sonora", "TABASCO": "Tabasco", "TAMAULIPAS": "Tamaulipas", "TLAXCALA": "Tlaxcala", "VERACRUZ": "Veracruz", "YUCATAN": "Yucatán", "ZACATECAS": "Zacatecas"}

MESES_ES = {1: "ene", 2: "feb", 3: "mar", 4: "abr", 5: "may", 6: "jun",
            7: "jul", 8: "ago", 9: "sep", 10: "oct", 11: "nov", 12: "dic"}

# Agrupación de los estratos de personal ocupado del DENUE en tamaños de empresa.
# Editable: cada tamaño lista los textos exactos de la columna `tamano` de denue.csv.
ORDEN_ESTRATO_PREFERIDO = ["MICRO", "PEQUENA", "MEDIANA", "GRANDE"]
ESTRATOS_TAMANO = {
    "MICRO":   ["0 a 5 personas", "6 a 10 personas"],       # 0 a 10 personas
    "PEQUENA": ["11 a 30 personas", "31 a 50 personas"],    # 11 a 50 personas
    "MEDIANA": ["51 a 100 personas", "101 a 250 personas"], # 51 a 250 personas
    "GRANDE":  ["251 y más personas"],                      # 251 y más personas
}
ETIQUETA_TAMANO = {"MICRO": "Micro", "PEQUENA": "Pequeña", "MEDIANA": "Mediana", "GRANDE": "Grande"}
RANGO_TAMANO = {"MICRO": "0 a 10", "PEQUENA": "11 a 50", "MEDIANA": "51 a 250", "GRANDE": "251 y más"}
ETIQUETA_RANGO = {k: f"{v} ({RANGO_TAMANO[k]})" for k, v in ETIQUETA_TAMANO.items()}  # p. ej. «Micro (0 a 10)»
TAMANO_DE_ESTRATO = {e: t for t, lista in ESTRATOS_TAMANO.items() for e in lista}
# Escala secuencial de la paleta: crema claro → rosa → vino → vino oscuro
ESCALA_MAPA = [[0.0, "#F8F1EC"], [0.3, "#E3B9C6"], [0.6, "#B82A56"], [0.85, "#761B37"], [1.0, "#3E0E1D"]]
# Color por tamaño de empresa (estratos DENUE agrupados)
COLOR_TAMANO = {"MICRO": "#977547", "PEQUENA": "#375B4E", "MEDIANA": "#B82A56", "GRANDE": "#761B37"}

# --------------------------------------------------------------------------------------
# Motor SCIAN (tomado de dash.py)
# --------------------------------------------------------------------------------------
NIVEL_POR_LONGITUD = {2: "Sector", 3: "Subsector", 4: "Rama", 5: "Subrama", 6: "Clase"}
RANGOS_SECTOR = {"31": "31-33", "32": "31-33", "33": "31-33", "48": "48-49", "49": "48-49"}


def normalizar_codigo(valor) -> str | None:
    if valor is None or pd.isna(valor):
        return None
    s = str(valor).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s or None


def es_codigo(clave: str) -> bool:
    return clave[:1].isdigit()


def nivel_de(codigo: str) -> str | None:
    if codigo in ("31-33", "48-49"):
        return "Sector"
    return NIVEL_POR_LONGITUD.get(len(codigo))


def get_ancestros(codigo: str) -> list[str]:
    """[código, padre, abuelo, …, sector]. Ej.: 311110 → 311110, 31111, 3111, 311, 31-33."""
    if codigo in ("31-33", "48-49"):
        return [codigo]
    cadena = [codigo[:l] for l in range(len(codigo), 2, -1)]
    cadena.append(RANGOS_SECTOR.get(codigo[:2], codigo[:2]))
    return cadena


def _sector_de(codigo: str) -> str:
    """Grupo de nivel 1 (PIB) al que pertenece un sector SCIAN."""
    c = int(codigo[:2])
    if c == 11:
        return "Actividades primarias"
    if 21 <= c <= 33:
        return "Actividades secundarias"
    return "Actividades terciarias"


def _norm_texto(t: str) -> str:
    t = unicodedata.normalize("NFKD", str(t)).encode("ascii", "ignore").decode()
    return " ".join(t.lower().split())


# --------------------------------------------------------------------------------------
# Carga
# --------------------------------------------------------------------------------------
def ubicar(ruta: Path) -> Path | None:
    for base in (Path.cwd(), Path(__file__).resolve().parent):
        if (base / ruta).exists():
            return base / ruta
    return None


def _fecha(periodo: pd.Series, freq: str) -> pd.Series:
    anio = periodo.str[:4].astype(int)
    if freq == "A":
        return pd.to_datetime(anio.astype(str) + "-01-01")
    sub = periodo.str[-2:].astype(int)
    if freq == "Q":
        return pd.PeriodIndex.from_fields(year=anio, quarter=sub, freq="Q").to_timestamp()
    return pd.PeriodIndex.from_fields(year=anio, month=sub, freq="M").to_timestamp()


def _quitar_relleno(df: pd.DataFrame) -> pd.DataFrame:
    """Quita periodos de relleno (todo en cero o vacío, p. ej. meses aún no publicados)."""
    relleno = df.groupby("Fecha")["Valor"].transform(lambda s: (s.fillna(0) == 0).all())
    return df[~relleno]


@st.cache_data(show_spinner="Leyendo catálogo SCIAN…")
def cargar_scian(ruta: str, mtime: float) -> dict[str, str]:  # noqa: ARG001
    df = pd.read_excel(ruta, dtype={"Codigo": str})
    df["Codigo"] = df["Codigo"].apply(normalizar_codigo)
    df = df.dropna(subset=["Codigo"]).drop_duplicates("Codigo")
    return dict(zip(df["Codigo"], df["Titulo"].astype(str).str.strip()))


@st.cache_data(show_spinner="Leyendo archivo…")
def cargar(ruta: str, mtime: float, freq: str, raiz: str, aditivo: bool) -> pd.DataFrame:  # noqa: ARG001
    """Devuelve un renglón por (Clave, Fecha). Clave = código SCIAN, la raíz o 'G:<grupo>'."""
    lector = pd.read_csv if ruta.endswith(".csv") else pd.read_excel
    df = lector(ruta, dtype={"Codigo": str, "Periodo": str})
    faltan = [c for c in ("Codigo", "Identacion", "Indicador", "Periodo", "Valor") if c not in df.columns]
    if faltan:
        raise ValueError(f"Faltan columnas en el archivo: {', '.join(faltan)}")

    df["Codigo"] = df["Codigo"].apply(normalizar_codigo)
    df["Indicador"] = df["Indicador"].astype(str).str.strip()
    df["Identacion"] = df["Identacion"].astype(int)
    df["Valor"] = pd.to_numeric(df["Valor"], errors="coerce")
    if not aditivo:  # en un índice, 0 significa "sin dato"
        df.loc[df["Valor"] == 0, "Valor"] = np.nan

    # Renglones sin código: el total (identación 0) y los grupos de actividades (identación 1)
    sin_cod = df["Codigo"].isna()
    df["Clave"] = df["Codigo"]
    df.loc[sin_cod & (df["Identacion"] == 0), "Clave"] = raiz
    df.loc[sin_cod & (df["Identacion"] != 0), "Clave"] = "G:" + df["Indicador"]

    df["Fecha"] = _fecha(df["Periodo"], freq)
    df = _quitar_relleno(df)
    return (df.drop_duplicates(["Clave", "Fecha"])
              [["Clave", "Indicador", "Fecha", "Valor"]]
              .sort_values(["Clave", "Fecha"]).reset_index(drop=True))


@st.cache_data(show_spinner="Leyendo ENEC…")
def cargar_enec(ruta: str, mtime: float, categoria: str, precios: str) -> tuple[pd.DataFrame, dict]:  # noqa: ARG001
    """Serie por tipo de obra (Clave 'E:<tipo>') y su jerarquía Total → grupo → tipo."""
    df = pd.read_excel(ruta, dtype={"Periodo": str})
    df["Indicador"] = df["Indicador"].astype(str).str.strip()

    # Jerarquía según el orden del archivo: cada tipo cuelga del último grupo que lo precede
    padres, pila = {}, {}
    for ident, ind in df.drop_duplicates(["Identacion", "Indicador"])[["Identacion", "Indicador"]].itertuples(index=False):
        pila[ident] = "E:" + ind
        padres["E:" + ind] = pila.get(ident - 1) if ident > 0 else None

    df = df[df["Categoria"] == categoria].copy()
    df["Clave"] = "E:" + df["Indicador"]
    df["Valor"] = pd.to_numeric(df[{"Constantes": "Valor_Constante", "Corrientes": "Valor_Corriente"}[precios]],
                                errors="coerce")
    df["Fecha"] = _fecha(df["Periodo"], "M")
    df = _quitar_relleno(df)
    largo = (df.drop_duplicates(["Clave", "Fecha"])[["Clave", "Indicador", "Identacion", "Fecha", "Valor"]]
               .sort_values(["Clave", "Fecha"]).reset_index(drop=True))
    return largo, padres


@st.cache_data(show_spinner="Leyendo diccionario de construcción…")
def cargar_dic_construccion(ruta: str, mtime: float, tipos_enec: tuple[str, ...]) -> tuple[dict, list]:  # noqa: ARG001
    """SCIAN → lista de claves 'E:<tipo>'. Empareja nombres con tolerancia a erratas."""
    dic = pd.read_excel(ruta, dtype={"SCIAN": str})
    por_norm = {_norm_texto(t): t for t in tipos_enec}
    asig, corregidos = {}, []
    for cod, texto in dic[["SCIAN", "Indicador Oficial Asignado"]].itertuples(index=False):
        cod = normalizar_codigo(cod)
        if cod is None or pd.isna(texto):
            continue
        claves = []
        for parte in (p.strip() for p in str(texto).split(". ")):
            n = _norm_texto(parte.rstrip("."))
            if n in por_norm:
                claves.append("E:" + por_norm[n])
                continue
            cerca = difflib.get_close_matches(n, list(por_norm), n=1, cutoff=0.85)
            if cerca:
                claves.append("E:" + por_norm[cerca[0]])
                corregidos.append((cod, parte, por_norm[cerca[0]]))
            else:
                corregidos.append((cod, parte, None))
        if claves:
            asig[cod] = list(dict.fromkeys(claves))
    return asig, corregidos


# --------------------------------------------------------------------------------------
# Construcción del árbol
# --------------------------------------------------------------------------------------
def _armar_arbol(nodos, padres, estado, titulos, nav, n_comp=None) -> pd.DataFrame:
    prof = {}
    for c in nodos:
        d, x = 0, c
        while padres.get(x) is not None:
            d, x = d + 1, padres[x]
        prof[c] = d

    def nivel_nom(c: str) -> str:
        if c.startswith("G:"):
            return "Grupo"
        if c.startswith("E:"):
            return "Tipo de obra"
        if not es_codigo(c):
            return "Total"
        return nivel_de(c) or "—"

    arbol = pd.DataFrame({
        "Clave": nodos,
        "Padre": [padres.get(c) for c in nodos],
        "Prof": [prof[c] for c in nodos],
        "Nivel": [nivel_nom(c) for c in nodos],
        "Indicador": [titulos[c] for c in nodos],
        "Estado": [estado[c] for c in nodos],
        "N_comp": [(n_comp or {}).get(c, 0) for c in nodos],
        "Nav": [nav[c] for c in nodos],
    })
    arbol["Etiqueta"] = np.where(arbol["Clave"].map(es_codigo),
                                 arbol["Clave"] + " · " + arbol["Indicador"], arbol["Indicador"])
    return arbol


def _recortar(wide: pd.DataFrame, raiz: str) -> pd.DataFrame:
    wide = wide.sort_index().dropna(how="all")
    if raiz in wide.columns and wide[raiz].notna().any():
        wide = wide.loc[:wide[raiz].last_valid_index()]
    return wide


@st.cache_data(show_spinner="Armando el árbol SCIAN…")
def construir_arbol(df: pd.DataFrame, titulos_scian: dict[str, str], raiz: str, aditivo: bool,
                    restringir: bool, titulo_raiz: str | None):
    """Árbol SCIAN completo + tabla ancha con una serie por nodo que tenga dato.

    Estado de cada nodo:
        reportado  la fuente trae su serie
        agregado   suma de sus componentes (solo fuentes aditivas)
        sin dato   ni reportado ni calculable: se mostrará su ancestro más cercano
    """
    rep = df.drop_duplicates("Clave").set_index("Clave")["Indicador"]
    wide_rep = df.pivot(index="Fecha", columns="Clave", values="Valor").sort_index()

    cod_fuente = {c for c in rep.index if es_codigo(c)}
    codigos = set(titulos_scian) | cod_fuente
    if restringir:  # solo los sectores que cubre la fuente
        sectores = {get_ancestros(c)[-1] for c in cod_fuente}
        codigos = {c for c in codigos if get_ancestros(c)[-1] in sectores}
    grupos = [c for c in rep.index if c.startswith("G:")]
    nodos = sorted(codigos | set(grupos) | {raiz}, key=lambda c: c.replace("-", ""))

    def padre(c: str) -> str | None:
        if c == raiz:
            return None
        if c.startswith("G:"):
            return raiz
        for a in get_ancestros(c)[1:]:
            if a in codigos:
                return a
        g = "G:" + _sector_de(c)
        return g if g in grupos else raiz

    padres = {c: padre(c) for c in nodos}
    hijos_map: dict[str, list[str]] = {c: [] for c in nodos}
    for c, p in padres.items():
        if p is not None:
            hijos_map[p].append(c)

    def profundidad(c):
        d = 0
        while padres[c] is not None:
            d, c = d + 1, padres[c]
        return d

    # Agregación de abajo hacia arriba
    series = {c: wide_rep[c] for c in nodos if c in wide_rep.columns}
    estado = {c: "reportado" for c in series}
    n_comp = {}
    for c in sorted(nodos, key=lambda x: -profundidad(x)):
        if c in series:
            continue
        comp = [h for h in hijos_map[c] if h in series]
        if aditivo and comp:
            series[c] = pd.concat([series[h] for h in comp], axis=1).sum(axis=1, min_count=1)
            estado[c] = "agregado"
            n_comp[c] = len(comp)
        else:
            estado[c] = "sin dato"

    def titulo(c: str) -> str:
        if c.startswith("G:"):
            return c[2:]
        if c in rep.index:
            return rep[c]
        if c == raiz and titulo_raiz:
            return titulo_raiz
        return titulos_scian.get(c, c)

    arbol = _armar_arbol(nodos, padres, estado, {c: titulo(c) for c in nodos},
                         {c: True for c in nodos}, n_comp)
    return arbol, _recortar(pd.DataFrame(series), raiz), {}, {}


@st.cache_data(show_spinner="Armando el árbol de construcción…")
def construir_arbol_enec(df: pd.DataFrame, padres_enec: dict, asig: dict, titulos_scian: dict[str, str]):
    """Árbol SCIAN del sector 23 (para navegar) + tipos de obra de la ENEC (componentes)."""
    wide_e = df.pivot(index="Fecha", columns="Clave", values="Valor").sort_index()
    tipos = [c for c in padres_enec if c in wide_e.columns]
    hijos_e = {c: [h for h in tipos if padres_enec[h] == c] for c in tipos}

    codigos = {c for c in set(titulos_scian) | set(asig) if get_ancestros(c)[-1] == "23"}
    padres = {}
    for c in codigos:
        padres[c] = next((a for a in get_ancestros(c)[1:] if a in codigos), None)
    padres.update({c: padres_enec[c] for c in tipos})

    series = {c: wide_e[c] for c in tipos}
    estado = {c: "reportado" for c in tipos}
    comp, asig_ok = {}, {}
    for c in codigos:
        claves = [k for k in asig.get(c, []) if k in series]
        # Si un grupo y uno de sus tipos están asignados a la vez, el tipo ya va incluido en el grupo
        claves = [k for k in claves if padres_enec.get(k) not in claves]
        if not claves:
            estado[c] = "sin dato"
            continue
        series[c] = pd.concat([series[k] for k in claves], axis=1).sum(axis=1, min_count=1)
        # Un código asignado al Total de la ENEC (el 23) es el dato publicado tal cual
        estado[c] = "reportado" if padres_enec.get(claves[0]) is None and len(claves) == 1 else "tipos de obra"
        asig_ok[c] = claves
        comp[c] = claves if len(claves) > 1 else hijos_e.get(claves[0], [])
    comp.update({c: hijos_e[c] for c in tipos})

    nodos = sorted(codigos) + tipos
    titulos = {c: titulos_scian.get(c, c) for c in codigos}
    titulos.update({c: c[2:] for c in tipos})
    nav = {c: c in codigos for c in nodos}
    arbol = _armar_arbol(nodos, padres, estado, titulos, nav)
    return arbol, _recortar(pd.DataFrame(series), "23"), comp, asig_ok


# --------------------------------------------------------------------------------------
# Vista de una fuente: árbol + series + resolución de códigos
# --------------------------------------------------------------------------------------
class Fuente:
    def __init__(self, nombre: str, arbol: pd.DataFrame, wide: pd.DataFrame,
                 comp: dict, asig: dict, corregidos: list | None = None):
        self.nombre, self.cfg = nombre, FUENTES[nombre]
        self.A = arbol.set_index("Clave")
        self.wide, self.comp, self.asig = wide, comp, asig
        self.corregidos = corregidos or []
        nav = arbol[arbol["Nav"] & arbol["Padre"].notna()]
        self.hijos_nav = nav.groupby("Padre")["Clave"].apply(list).to_dict()
        self.freq, self.aditivo, self.raiz = self.cfg["freq"], self.cfg["aditivo"], self.cfg["raiz"]
        self.rezago = {"A": 1, "Q": 4}.get(self.freq, 12)
        self.paso = pd.DateOffset(months={"A": 12, "Q": 3}.get(self.freq, 1))
        self.periodo = {"A": "año", "Q": "trimestre"}.get(self.freq, "mes")

    # Atributos de un nodo
    def estado(self, c): return self.A.at[c, "Estado"]
    def etq(self, c): return self.A.at[c, "Etiqueta"]
    def nombre_de(self, c): return self.A.at[c, "Indicador"]
    def nivel(self, c): return self.A.at[c, "Nivel"]
    def padre(self, c):
        p = self.A.at[c, "Padre"]
        return p if pd.notna(p) else None

    def etiqueta_periodo(self, ts: pd.Timestamp) -> str:
        if self.freq == "A":
            return str(ts.year)
        return f"{ts.year}/T{ts.quarter}" if self.freq == "Q" else f"{MESES[ts.month]} {ts.year}"

    def componentes(self, c: str) -> list[str]:
        """Siguiente nivel con dato (bajando a través de nodos sin dato).
        En la ENEC, los componentes son los tipos de obra asignados."""
        if c in self.comp:
            return self.comp[c]
        salida = []
        for h in self.hijos_nav.get(c, []):
            salida.extend([h] if self.estado(h) != "sin dato" else self.componentes(h))
        return salida

    def recorrer(self, c: str, prof: int = 1) -> list[tuple[str, int, str]]:
        """(nodo, profundidad relativa, padre en el recorrido) de todos los descendientes con dato."""
        salida = []
        for h in self.componentes(c):
            salida.append((h, prof, c))
            salida.extend(self.recorrer(h, prof + 1))
        return salida

    def ruta(self, c: str) -> list[str]:
        camino = [c]
        while self.padre(camino[-1]) is not None:
            camino.append(self.padre(camino[-1]))
        return camino[::-1]

    def resolver(self, codigo: str) -> str | None:
        """Clave a mostrar para `codigo` (él mismo o su ancestro más cercano con dato).
        None si la fuente no cubre el sector del código."""
        if codigo not in self.A.index:
            return None
        return next((c for c in reversed(self.ruta(codigo)) if self.estado(c) != "sin dato"), None)

    def tipo_resolucion(self, codigo: str, clave: str) -> str:
        if clave != codigo:
            return "Aproximado"
        return {"reportado": "Exacto", "agregado": "Suma de componentes",
                "tipos de obra": "Tipos de obra ENEC"}[self.estado(clave)]


@st.cache_resource(show_spinner="Preparando fuente…")
def _preparar(nombre: str, categoria: str, precios: str, rutas: tuple[str, ...],
              mtimes: tuple[float, ...]) -> Fuente:
    cfg = FUENTES[nombre]
    titulos_scian = cargar_scian(rutas[0], mtimes[0])
    if cfg["tipo"] == "enec":
        df, padres_enec = cargar_enec(rutas[1], mtimes[1], categoria, precios)
        asig, corregidos = cargar_dic_construccion(rutas[2], mtimes[2], tuple(c[2:] for c in padres_enec))
        return Fuente(nombre, *construir_arbol_enec(df, padres_enec, asig, titulos_scian), corregidos)
    df = cargar(rutas[1], mtimes[1], cfg["freq"], cfg["raiz"], cfg["aditivo"])
    return Fuente(nombre, *construir_arbol(df, titulos_scian, cfg["raiz"], cfg["aditivo"],
                                           cfg["restringir"], cfg.get("titulo_raiz")))


def obtener(nombre: str, categoria: str = "Total", precios: str = "Constantes") -> Fuente:
    cfg = FUENTES[nombre]
    rutas = [RUTA_SCIAN, CARPETA / cfg["archivo"]] + ([RUTA_DIC_CONSTRUCCION] if cfg["tipo"] == "enec" else [])
    ub = [ubicar(r) for r in rutas]
    faltan = [r.as_posix() for r, u in zip(rutas, ub) if u is None]
    if faltan:
        raise FileNotFoundError(f"No se encontró {', '.join(faltan)}")
    return _preparar(nombre, categoria, precios, tuple(str(u) for u in ub),
                     tuple(u.stat().st_mtime for u in ub))


# --------------------------------------------------------------------------------------
# Utilidades
# --------------------------------------------------------------------------------------
MODOS = ["Niveles", "Índice (base = 100 al inicio del rango)", "Variación % anual",
         "Variación % respecto al periodo previo"]


def transformar(wide: pd.DataFrame, modo: str, rezago: int) -> pd.DataFrame:
    if modo.startswith("Índice"):
        base = wide.apply(lambda s: s.dropna().iloc[0] if s.notna().any() else np.nan)
        out = wide.div(base) * 100
    elif modo == "Variación % anual":
        out = (wide / wide.shift(rezago) - 1) * 100
    elif modo.startswith("Variación % respecto"):
        out = (wide / wide.shift(1) - 1) * 100
    else:
        out = wide
    return out.replace([np.inf, -np.inf], np.nan)


def corto(texto: str, n: int = 60) -> str:
    texto = str(texto)
    return texto if len(texto) <= n else texto[: n - 1] + "…"


def fmt(x, dec: int = 1) -> str:
    return "—" if x is None or pd.isna(x) or np.isinf(x) else f"{x:,.{dec}f}"


def pct(x, dec: int = 1) -> str:
    return "—" if x is None or pd.isna(x) or np.isinf(x) else f"{x:,.{dec}f} %"


def cociente(a, b) -> float:
    """a / b sin advertencias: NaN si b es 0 o falta."""
    return a / b if b is not None and pd.notna(b) and b != 0 and pd.notna(a) else np.nan


def etq_participacion(nombre: str, inicio: str = "Participación") -> str:
    """Rótulo de la participación en el nivel superior, con el nombre de esa actividad."""
    return f"{inicio} en «{str(nombre).strip()}»"


def fila_tarjetas(n: int, key: str):
    """Fila de n tarjetas cuyo rótulo puede ocupar varios renglones (los nombres SCIAN son largos y
    st.metric los corta con «…»). Se alinean abajo para que las cifras queden a la misma altura."""
    clave_css = f"tarjetas_{key}"
    fila = st.container(key=clave_css)
    fila.html(f"<style>.st-key-{clave_css} label p, .st-key-{clave_css} label div "
              "{white-space: normal; overflow: visible;}</style>")
    return fila.columns(n, vertical_alignment="bottom")


def badge(texto: str, tipo: str) -> str:
    color = {"Exacto": "#375B4E", "Suma de componentes": "#977547", "Tipos de obra ENEC": "#761B37",
             "Aproximado": "#B82A56", "Sin dato": "#94A3B8"}.get(tipo, "#94A3B8")
    return (f"<span style='display:inline-block;padding:2px 10px;border-radius:10px;font-size:0.78rem;"
            f"font-weight:700;color:white;background:{color};'>{texto}</span>")


def titulo_pildora(texto: str, tamano: str = "1.4rem", padding: str = "6px 20px",
                   margen: str = "12px 0", contenedor=st) -> None:
    """Título sobre una píldora guinda (PALETA[0]) con texto blanco."""
    contenedor.markdown(
        f"<div style='display:inline-block;background:{PALETA[0]};color:white;"
        f"border-radius:999px;padding:{padding};font-size:{tamano};font-weight:700;"
        f"line-height:1.3;margin:{margen};'>{html.escape(str(texto))}</div>",
        unsafe_allow_html=True,
    )

def tmac(v_ini: float, v_fin: float, n: int) -> float:
    """Tasa media anual de crecimiento compuesta, en %: (V_f / V_i)^(1/n) − 1. NaN si falta un valor o no es positivo."""
    return ((v_fin / v_ini) ** (1 / n) - 1) * 100 if v_ini > 0 and v_fin > 0 else np.nan


def tarjeta_tmac(F: "Fuente", serie: pd.Series, fref: pd.Timestamp, ref_lbl: str, key: str) -> None:
    """TMAC compuesta entre el periodo de referencia y el mismo trimestre o mes (o año) de n años antes."""
    s = serie.dropna()
    anios_disp = max(1, (fref.year - s.index.min().year) - (fref.month < s.index.min().month))
    t_in, t_met, _ = st.columns([1, 1, 3])
    n = int(t_in.number_input("Años para la TMAC", min_value=1, max_value=anios_disp,
                              value=min(5, anios_disp), step=1, key=f"tmac_{key}"))
    fechas = [fref - pd.DateOffset(years=n), fref]
    valores = serie.reindex(fechas)
    etq = "TMAC (Tasa media anual de crecimiento)"
    faltan = [F.etiqueta_periodo(f) for f, v in zip(fechas, valores) if not v > 0]
    if not faltan:
        v_ini, v_fin = valores
        ini_lbl = F.etiqueta_periodo(fechas[0])
        t_met.metric(etq, pct(tmac(v_ini, v_fin, n), 2),
                     help=f"Tasa compuesta: (valor final / valor inicial)^(1/n) − 1, con n = {n}. "
                          f"Valor inicial ({ini_lbl}): {fmt(v_ini, 2)}; valor final ({ref_lbl}): {fmt(v_fin, 2)}.")
        t_met.caption(f"Tasa compuesta de {n} año{'s' * (n > 1)}, {ini_lbl} → {ref_lbl}")
    else:
        t_met.metric(etq, "N/D")
        t_met.caption(f"Sin dato válido (>0) en {', '.join(faltan)}.")


def estilo_ejes(fig: go.Figure) -> go.Figure:
    """Estilo común de ejes: negros, con marcas de graduación externas y sin parrilla."""
    ejes = dict(ticks="outside", ticklen=6, tickcolor="black", showline=True, linecolor="black",
                tickfont=dict(color="black"), title_font=dict(color="black"),
                showgrid=False, zeroline=False)
    fig.update_xaxes(**ejes)
    fig.update_yaxes(**ejes)
    return fig


def fig_barras_h(etiquetas, valores, colores, texto, hover, custom, titulo_x, rango, cero=False):
    fig = go.Figure(go.Bar(
        x=valores, y=etiquetas, orientation="h",
        marker=dict(color=colores, cornerradius=4), customdata=custom, hovertemplate=hover,
        text=texto, textposition="outside", cliponaxis=False,
    ))
    if cero:
        fig.add_vline(x=0, line_width=1, line_color="#bdbdbd")
    fig.update_layout(template="plotly_white", height=max(300, 30 * len(etiquetas) + 90),
                      margin=dict(l=10, r=40, t=10, b=10), bargap=0.25, showlegend=False,
                      xaxis=dict(title=titulo_x, gridcolor="#ececec", range=rango, zeroline=False),
                      yaxis=dict(automargin=True))
    return estilo_ejes(fig)


def pib_anual(codigo: str) -> tuple[pd.Series | None, str]:
    """PIB anual (suma de los 4 trimestres, solo años completos) del código o su ancestro más cercano."""
    try:
        P = obtener("PIB trimestral (precios constantes)")
    except Exception:  # noqa: BLE001
        return None, ""
    clave = P.resolver(codigo)
    if clave is None:
        return None, ""
    q = P.wide[clave].dropna()
    anual = q.groupby(q.index.year).agg(["sum", "count"])
    anual = anual.loc[anual["count"] == 4, "sum"]
    anual.index = pd.to_datetime(anual.index.astype(str) + "-01-01")
    return anual, P.etq(clave)


def grafica_indice_anual(F: "Fuente", clave: str, codigo: str, fref: pd.Timestamp, key: str) -> None:
    """Índice (año base = 100) de la actividad frente al total nacional y, opcionalmente, su PIB anual."""
    st.markdown("**Índice (año base = 100)**")
    anios = [f.year for f in F.wide[clave].dropna().index if f <= fref]
    if len(anios) < 2:
        return
    c_b, c_p, _ = st.columns([1, 2, 2])
    base = int(c_b.selectbox("Año base", anios[:-1][::-1],
                             index=anios[:-1][::-1].index(2018) if 2018 in anios[:-1] else 0,
                             key=f"base_idx_{key}"))
    ver_pib = c_p.checkbox("Incluir PIB anual de la actividad (suma de trimestres, precios constantes)",
                           value=False, key=f"pib_idx_{key}")
    f_base = pd.Timestamp(year=base, month=1, day=1)
    series = []
    if clave != F.raiz:
        series.append((F.wide[clave], f"{corto(F.etq(clave), 55)} · puestos", PALETA[0], "circle"))
    series.append((F.wide[F.raiz], "Total nacional · puestos", PALETA[1], "square"))
    if ver_pib:
        s_pib, etq_pib = pib_anual(codigo)
        if s_pib is not None:
            series.append((s_pib, f"{corto(etq_pib, 55)} · PIB", PALETA[2], "diamond"))
        else:
            st.caption("El PIB no tiene dato para esta actividad.")
    fig = go.Figure()
    for s_, nombre, col, simbolo in series:
        s_ = s_.loc[f_base:fref].dropna()
        if s_.empty or f_base not in s_.index or s_[f_base] == 0:
            continue
        idx = s_ / s_[f_base] * 100
        fig.add_trace(go.Scatter(
            x=[f.year for f in idx.index], y=idx.values, name=nombre, mode="lines+markers",
            line=dict(color=col, width=2.5), marker=dict(symbol=simbolo, size=8, color=col),
            hovertemplate="%{x}: %{y:.1f}<extra>" + html.escape(nombre) + "</extra>"))
        fig.add_annotation(x=idx.index[-1].year, y=idx.values[-1], text=f"<b>{idx.values[-1]:.0f}</b>",
                           showarrow=False, xanchor="left", xshift=8, font=dict(color=col, size=13))
    fig.add_hline(y=100, line_width=1, line_color="#bdbdbd")
    fig.update_layout(template="plotly_white", height=420, margin=dict(l=10, r=40, t=10, b=10),
                      hovermode="closest",
                      legend=dict(x=0.01, y=0.99, xanchor="left", yanchor="top", bgcolor="rgba(255,255,255,0.8)"),
                      xaxis=dict(dtick=1, title=None), yaxis=dict(title=f"Índice ({base} = 100)"))
    st.plotly_chart(estilo_ejes(fig), width="stretch", key=f"idx_{key}")
    if fig.data:
        corta, fuente = FUENTE_LAMINA[F.nombre]
        registrar(f"{corta} · Índice anual", f"{F.nombre}: índice, {base} = 100. {F.etq(clave)}",
                  fuente + (f" {FUENTE_LAMINA['PIB trimestral (precios constantes)'][1]}" if ver_pib else ""), fig)


# --------------------------------------------------------------------------------------
# Gráficas disponibles para la presentación: cada sección de la ficha registra las suyas al dibujarlas, así que en
# el diseñador solo se ofrecen las que existen para el código elegido, tal como se ven en ese momento
# --------------------------------------------------------------------------------------
CATALOGO: dict[str, dict] = {}  # {nombre en el diseñador: datos}; se vacía en cada recarga

# Fuente de la ficha → (nombre corto para el diseñador, fuente al pie de la lámina)
FUENTE_LAMINA = {
    "PIB trimestral (precios constantes)": ("PIB", "INEGI, Producto Interno Bruto trimestral, precios constantes."),
    "Puestos de trabajo ocupados remunerados": (
        "Puestos", "INEGI, Sistema de Cuentas Nacionales, puestos de trabajo; el último año es preliminar."),
    "EMIM · Valor de producción": ("EMIM valor", "INEGI, EMIM, valor de producción a precios corrientes."),
    "EMIM · Índice de volumen físico": ("EMIM volumen", "INEGI, EMIM, índice de volumen físico."),
    "EMIM · Índice de personal ocupado": (
        "EMIM índice de personal", "INEGI, EMIM, índice de personal ocupado total, 2018 = 100."),
    "EMIM · Personal ocupado": ("EMIM personal", "INEGI, EMIM, personal ocupado."),
    "EMEC · Ingresos por suministro de bienes y servicios": ("EMEC ingresos", "INEGI, EMEC, índice de ingresos."),
    "EMEC · Gastos por consumo de bienes y servicios": ("EMEC gastos", "INEGI, EMEC, índice de gastos por consumo de bienes y servicios."),
    "EMEC · Personal ocupado": ("EMEC personal", "INEGI, EMEC, índice de personal ocupado."),
    "EMEC · Remuneraciones totales": ("EMEC remuneraciones", "INEGI, EMEC, índice de remuneraciones totales."),
    "EMS · Ingresos por suministro de bienes y servicios": ("EMS ingresos", "INEGI, EMS, índice de ingresos."),
    "EMS · Gastos por consumo de bienes y servicios": ("EMS gastos", "INEGI, EMS, índice de gastos en términos reales."),
    "EMS · Personal ocupado": ("EMS personal", "INEGI, EMS, índice de personal ocupado."),
    "EMS · Remuneraciones totales": (
        "EMS remuneraciones", "INEGI, EMS, índice de remuneraciones totales en términos reales."),
    "ENEC · Valor de la producción de obras": (
        "ENEC", "INEGI, ENEC, valor de la producción según los tipos de obra asignados a la actividad."),
}


def registrar(nombre: str, titulo: str, fuente: str, fig=None, spec: dict | None = None, **lectura) -> None:
    """Ofrece una gráfica para la presentación. `lectura` son los argumentos de leer_figura."""
    CATALOGO[nombre] = {"titulo": titulo, "fuente": fuente, "fig": fig, "spec": spec, "lectura": lectura}


# --------------------------------------------------------------------------------------
# Sección de una fuente con series de tiempo
# --------------------------------------------------------------------------------------
def seccion_fuente(nombre: str, codigo: str, key: str) -> None:
    cfg = FUENTES[nombre]
    unidades = cfg["unidades"]
    categoria, precios = "Total", "Constantes"
    if cfg["tipo"] == "enec":
        o1, o2, _ = st.columns([1, 1, 2])
        categoria = o1.selectbox("Sector contratante", ["Total", "Privada", "Pública"], key=f"cat_{key}")
        precios = o2.selectbox("Precios", ["Constantes", "Corrientes"], key=f"prec_{key}")
        unidades = f"{unidades} {precios.lower()}"
    F = obtener(nombre, categoria, precios)
    clave = F.resolver(codigo)
    if clave is None:
        return
    tipo = F.tipo_resolucion(codigo, clave)
    wide = F.wide
    s = wide[clave].dropna()
    if s.empty:
        st.info(f"{nombre}: la serie de {F.etq(clave)} está vacía.")
        return

    # Encabezado de la fuente
    c_t, c_r = st.columns([3, 1])
    c_t.markdown(f"#### {nombre}")
    detalle = {"Exacto": f"Nivel {F.nivel(clave)} · dato exacto",
               "Suma de componentes": f"Suma de {int(F.A.at[clave, 'N_comp'])} componente(s) con dato",
               "Tipos de obra ENEC": "Suma de tipos de obra de la ENEC",
               "Aproximado": f"Mostrando a nivel {F.nivel(clave)}: {F.etq(clave)}"}[tipo]
    c_t.markdown(badge(detalle, tipo), unsafe_allow_html=True)
    if cfg.get("nota"):
        c_t.caption(cfg["nota"])
    if tipo == "Aproximado":
        c_t.caption(f"{nombre} no publica {codigo}; se usa el nivel más cercano disponible.")
    elif tipo == "Suma de componentes":
        c_t.caption("No se publica directamente; si algún componente no se publica, la suma puede subestimar.")
    elif tipo == "Tipos de obra ENEC":
        c_t.caption("La ENEC no se publica por SCIAN. Tipos de obra asignados por el diccionario: "
                    + ", ".join(F.nombre_de(k) for k in F.asig.get(clave, []))
                    + ". Un mismo tipo de obra puede estar asignado a varios códigos SCIAN.")
    if F.corregidos:
        with c_t.expander("Correcciones al diccionario de construcción"):
            for cod, orig, nuevo in F.corregidos:
                st.caption(f"`{cod}` «{orig}» → " + (f"«{nuevo}»" if nuevo else "**sin equivalente en la ENEC**"))
    fechas = list(s.index)
    etqs = [F.etiqueta_periodo(f) for f in fechas]
    ref_lbl = c_r.selectbox(f"{F.periodo.capitalize()} de referencia", etqs[::-1], key=f"ref_{key}_{clave}")
    fref = fechas[etqs.index(ref_lbl)]
    f0, f1 = fref - pd.DateOffset(years=ANIOS), fref
    f_anual, f_prev = fref - pd.DateOffset(years=1), fref - F.paso

    # Cifras clave
    v_ref = s.get(fref)
    v_yoy = (cociente(v_ref, wide[clave].get(f_anual, np.nan)) - 1) * 100
    v_per = (cociente(v_ref, wide[clave].get(f_prev, np.nan)) - 1) * 100
    padre = F.padre(clave)
    padre = padre if padre in wide.columns else None
    k = fila_tarjetas(5, key)
    k[0].metric(f"Valor en {ref_lbl}", fmt(v_ref, 0 if F.freq == "A" else (1 if F.aditivo else 2)), help=unidades)
    k[1].metric("Variación % anual", pct(v_yoy), help=f"vs. mismo {F.periodo} del año previo"
                if F.freq != "A" else "vs. año previo")
    if F.freq == "A":  # en una serie anual la variación anual ya es la del periodo previo
        v_dif = v_ref - wide[clave].get(f_prev, np.nan)
        k[2].metric("Cambio absoluto anual", "—" if pd.isna(v_dif) else f"{v_dif:+,.0f}", help=unidades)
    else:
        k[2].metric(f"Variación % {'trimestral' if F.freq == 'Q' else 'mensual'}", pct(v_per),
                    help=f"vs. {F.periodo} previo")
    if F.aditivo:  # en las fuentes que publican índices no se muestran participaciones
        nom_total = F.nombre_de(F.raiz)
        v_padre = wide[padre].get(fref, np.nan) if padre else np.nan
        k[3].metric(etq_participacion(F.nombre_de(padre)) if padre else "Participación en el nivel superior",
                    "—" if not padre else pct(cociente(v_ref, v_padre) * 100),
                    help=None if not padre else f"Nivel superior: {F.etq(padre)}")
        k[4].metric("Participación en el total", pct(cociente(v_ref, wide[F.raiz].get(fref, np.nan)) * 100),
                    help=f"Total: {nom_total}")

    tarjeta_tmac(F, wide[clave], fref, ref_lbl, f"{key}_{clave}")
    if F.freq == "A":
        grafica_indice_anual(F, clave, codigo, fref, f"{key}_{clave}")

    directos = F.componentes(clave)
    arbol_sel = F.recorrer(clave)
    todos = list(dict.fromkeys(c for c, _, _ in arbol_sel))
    prof_rel = {c: p for c, p, _ in arbol_sel}

    nombres_tabs = (["Composición y contribución", "Contribuciones en el tiempo"] if F.aditivo and directos else [])
    nombres_tabs += ["Series", "Tabla"] + (["Árbol"] if arbol_sel else [])
    tabs = dict(zip(nombres_tabs, st.tabs(nombres_tabs)))
    corta, fuente_lam = FUENTE_LAMINA[nombre]

    # Composición y contribución
    color = {}
    if "Composición y contribución" in tabs:
        part = wide.loc[fref, directos] / v_ref * 100
        part_prev = (wide.loc[f_anual, directos] / wide.at[f_anual, clave] * 100
                     if f_anual in wide.index else part * np.nan)
        contrib_all = (wide[directos].diff(F.rezago).div(wide[clave].shift(F.rezago), axis=0) * 100
                       ).replace([np.inf, -np.inf], np.nan)
        crec_all = (wide[clave].pct_change(F.rezago, fill_method=None) * 100).replace([np.inf, -np.inf], np.nan)
        contrib_ref = contrib_all.loc[fref]
        orden = part.sort_values(ascending=False).index.tolist()
        top = orden[: MAX_SERIES - 1] if len(orden) > MAX_SERIES else orden
        resto = [c for c in orden if c not in top]
        color = {c: PALETA[j] for j, c in enumerate(top)}

        with tabs["Composición y contribución"]:
            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown(f"**Composición en {ref_lbl}**")
                comp = pd.DataFrame({"part": part, "cambio": part - part_prev}).sort_values("part")
                fig = fig_barras_h(
                    [corto(F.etq(c), 45) for c in comp.index], comp["part"],
                    [color.get(c, GRIS_RESTO) for c in comp.index],
                    [f"{v:.1f} %" for v in comp["part"]],
                    "%{customdata[1]}<br>%{x:.2f} % del agregado<br>Cambio anual: %{customdata[0]:+.2f} pp<extra></extra>",
                    np.c_[comp["cambio"].values, [F.etq(c) for c in comp.index]],
                    "% del agregado", [0, np.nanmax([comp["part"].max(), 1]) * 1.18])
                st.plotly_chart(fig, width="stretch", key=f"comp_{key}")
                registrar(f"{corta} · Composición", f"{nombre}: composición en {ref_lbl}. {F.etq(clave)}", fuente_lam, fig)
                st.caption(f"Discrepancia (100 − suma de componentes): {100 - part.sum():+.2f} pp.")
            with col_b:
                st.markdown(f"**Contribución al crecimiento anual en {ref_lbl}**")
                cr = contrib_ref.sort_values()
                lim = np.nanmax(np.abs(cr.values)) * 1.3 if cr.notna().any() else 1
                fig = fig_barras_h(
                    [corto(F.etq(c), 45) for c in cr.index], cr.values,
                    [color.get(c, GRIS_RESTO) for c in cr.index], [f"{v:+.2f}" for v in cr.values],
                    "%{customdata}<br>%{x:+.2f} pp<extra></extra>", [F.etq(c) for c in cr.index],
                    "Puntos porcentuales", [-lim, lim], cero=True)
                st.plotly_chart(fig, width="stretch", key=f"contrib_{key}")
                if cr.notna().any():
                    registrar(f"{corta} · Contribución", f"{nombre}: contribución al crecimiento anual en {ref_lbl} "
                              f"({fmt(crec_all.get(fref), 2)}\u00a0%). {F.etq(clave)}", fuente_lam, fig)
                st.caption(f"Variación anual: **{fmt(crec_all.get(fref), 2)} %**; suma de contribuciones: "
                           f"{fmt(contrib_ref.sum(), 2)} pp. Contribución = (Xᵢ,t − Xᵢ,t−{F.rezago}) / "
                           f"Agregadoₜ₋{F.rezago} × 100.")

        with tabs["Contribuciones en el tiempo"]:
            contrib, crec = contrib_all.loc[f0:f1].dropna(how="all"), crec_all.loc[f0:f1]
            if contrib.empty:
                st.info("No hay suficientes periodos para calcular contribuciones.")
            else:
                n_max = len(contrib)
                n_per = st.slider(f"{ {'A': 'Años', 'Q': 'Trimestres'}.get(F.freq, 'Meses')} a mostrar",
                                  min(4, n_max), max(4, n_max),
                                  min({"A": 10, "Q": 12}.get(F.freq, 24), n_max), key=f"nper_{key}")
                contrib = contrib.iloc[-n_per:]
                crec = crec.loc[contrib.index]
                x = [F.etiqueta_periodo(f) for f in contrib.index]
                fig = go.Figure()
                for c in top:
                    fig.add_trace(go.Bar(x=x, y=contrib[c], name=corto(F.nombre_de(c), 50), marker_color=color[c],
                                         marker_line=dict(color="white", width=1), hovertemplate="%{y:+.2f} pp"))
                if resto:
                    fig.add_trace(go.Bar(x=x, y=contrib[resto].sum(axis=1), name=f"Resto ({len(resto)})",
                                         marker_color=GRIS_RESTO, marker_line=dict(color="white", width=1),
                                         hovertemplate="%{y:+.2f} pp"))
                fig.add_trace(go.Scatter(x=x, y=crec, name=f"{corto(F.nombre_de(clave), 50)} (var. % anual)",
                                         mode="lines+markers", line=dict(color=COLOR_PADRE, width=2),
                                         marker=dict(size=8, line=dict(color="white", width=2)),
                                         hovertemplate="%{y:+.2f} %"))
                fig.add_hline(y=0, line_width=1, line_color="#bdbdbd")
                fig.update_layout(template="plotly_white", hovermode="x unified", height=440,
                                  barmode="relative", bargap=0.3, margin=dict(l=10, r=45, t=10, b=10),
                                  legend=LEYENDA_ARRIBA, modebar=dict(orientation="v"),
                                  xaxis=dict(type="category", showgrid=False),
                                  yaxis=dict(title="Puntos porcentuales", gridcolor="#ececec", zeroline=False))
                st.plotly_chart(estilo_ejes(fig), width="stretch", key=f"contrib_t_{key}", config=CONFIG_ES)
                registrar(f"{corta} · Contribuciones en el tiempo",
                          f"{nombre}: contribuciones al crecimiento anual, {x[0]} – {x[-1]}. {F.etq(clave)}", fuente_lam, fig)

    # Series
    with tabs["Series"]:
        derivados = []
        if todos:
            c1, c2 = st.columns([1, 3])
            alcance = c1.radio("Alcance", ["Componentes directos", "Todos los descendientes"],
                               key=f"alc_{key}", help="Componentes directos = siguiente nivel con dato.")
            universo = directos if alcance == "Componentes directos" else todos
            tam = (wide.loc[fref, universo].sort_values(ascending=False) if F.aditivo
                   else wide.loc[fref, universo])
            derivados = c2.multiselect(
                f"Componentes a graficar (máx. {MAX_SERIES}; {len(universo)} disponibles)",
                options=list(tam.index), default=tam.index[:min(6, MAX_SERIES)].tolist(),
                format_func=lambda c: ("   " * (prof_rel.get(c, 1) - 1)) + F.etq(c),
                max_selections=MAX_SERIES, key=f"der_{key}_{clave}_{alcance}")
        es_pib = cfg["archivo"] == "pib.xlsx"
        mostrar_def = MODO != "Niveles" or not derivados or not F.aditivo
        # En el PIB no se ofrece la casilla «Incluir …»: se aplica siempre su valor por defecto
        mostrar = mostrar_def if es_pib else st.checkbox(f"Incluir {corto(F.nombre_de(clave), 60)}",
                                                         value=mostrar_def, key=f"inc_{key}")
        ver_mm = es_pib and st.checkbox("Mostrar media móvil (4 periodos)", value=False, key=f"mm4_{key}")
        cols = ([clave] if mostrar or not derivados else []) + derivados
        mapa = st.session_state.setdefault(f"colores_{key}", {})
        for c in list(mapa):
            if c not in derivados:
                del mapa[c]
        for c in derivados:
            if c not in mapa:
                libres = [p for p in PALETA if p not in mapa.values()]
                # Mismo color que en la composición si está libre; si no, el primero disponible
                propio = color.get(c)
                mapa[c] = propio if propio in libres else (libres[0] if libres else GRIS_RESTO)
        base = wide[cols].loc[f0:f1] if MODO.startswith("Índice") else wide[cols]
        datos_todo = transformar(base, MODO, F.rezago)
        datos = datos_todo.loc[f0:f1]
        # Media móvil de 4 periodos (solo PIB), calculada antes de recortar al rango mostrado
        mm4 = datos_todo.rolling(4).mean().loc[f0:f1] if ver_mm else None
        fig = go.Figure()
        for c in cols:
            es_sel = c == clave
            fig.add_trace(go.Scatter(
                x=datos.index, y=datos[c], name=corto(F.nombre_de(c), 50),
                mode="lines+markers" if F.freq == "A" else "lines",
                line=dict(width=2.5 if es_sel else 2, color=COLOR_PADRE if es_sel else mapa.get(c, GRIS_RESTO),
                          dash="dot" if es_sel and derivados else "solid"),
                hovertemplate="%{y:,.2f}", legendgroup=c))
            if mm4 is not None:
                col_mm = PALETA[1] if len(cols) == 1 else (COLOR_PADRE if es_sel else mapa.get(c, GRIS_RESTO))
                fig.add_trace(go.Scatter(
                    x=mm4.index, y=mm4[c], mode="lines", legendgroup=c,
                    name="Media móvil (4 periodos)" + ("" if len(cols) == 1 else f" · {corto(F.nombre_de(c), 30)}"),
                    line=dict(width=1.8, color=col_mm, dash="dash"), hovertemplate="%{y:,.2f}"))
        if MODO.startswith("Variación"):
            fig.add_hline(y=0, line_width=1, line_color="#bdbdbd")
        if MODO.startswith("Índice"):
            fig.add_hline(y=100, line_width=1, line_color="#bdbdbd")
        eje_y = unidades if MODO == "Niveles" else ("Índice" if MODO.startswith("Índice") else "%")
        fig.update_layout(template="plotly_white", hovermode="x unified", height=440,
                          margin=dict(l=10, r=45, t=10, b=10),
                          legend=LEYENDA_ARRIBA, modebar=dict(orientation="v"),
                          xaxis=dict(showgrid=False, hoverformat={"A": "%Y", "Q": "%Y/T%q"}.get(F.freq, "%b %Y")),
                          yaxis=dict(title=eje_y, gridcolor="#ececec", zeroline=False))
        st.plotly_chart(estilo_ejes(fig), width="stretch", key=f"series_{key}", config=CONFIG_ES)
        if datos.notna().any().any():
            modo_txt = "" if MODO == "Niveles" else f", {MODO[0].lower()}{MODO[1:]}"
            registrar(f"{corta} · Series", f"{nombre}{modo_txt}. {F.etq(clave)}", fuente_lam, fig, etq_x=F.etiqueta_periodo)

    # Tabla
    with tabs["Tabla"]:
        cols_t = [clave] + derivados
        t_modo = st.radio("Mostrar", ["Niveles", "Variación % anual", MODOS[3]], horizontal=True,
                          key=f"tmodo_{key}")
        tabla = transformar(wide[cols_t], t_modo, F.rezago).loc[f0:f1]
        tabla.index = [F.etiqueta_periodo(f) for f in tabla.index]
        tabla.columns = [F.etq(c) for c in cols_t]
        st.dataframe(tabla.style.format("{:,.2f}", na_rep="—"), width="stretch", height=420)
        archivo_sel = "".join(ch if ch.isalnum() else "_" for ch in clave)
        st.download_button("Descargar CSV", tabla.to_csv().encode("utf-8-sig"),
                           file_name=f"{cfg['archivo'].split('.')[0]}_{archivo_sel}.csv", mime="text/csv",
                           key=f"csv_{key}")

    # Árbol
    if "Árbol" in tabs:
        with tabs["Árbol"]:
            filas = [(clave, 0, None)] + arbol_sel
            v_f = wide.loc[fref]
            yoy = transformar(wide[list(dict.fromkeys(c for c, _, _ in filas))], "Variación % anual",
                              F.rezago).loc[fref]
            datos_arbol = {
                "Indicador": ["   " * p + F.etq(c) for c, p, _ in filas],
                "Nivel": [F.nivel(c) for c, _, _ in filas],
                "Origen": [F.estado(c) for c, _, _ in filas],
                "Var. % anual": [yoy[c] for c, _, _ in filas],
            }
            config = {"Var. % anual": st.column_config.NumberColumn(format="%.2f")}
            if F.aditivo:
                datos_arbol["Valor"] = [v_f[c] for c, _, _ in filas]
                datos_arbol["% del nivel superior"] = [v_f[c] / v_f[p] * 100 if p is not None else np.nan for c, _, p in filas]
                config["Valor"] = st.column_config.NumberColumn(format="%.0f")
                config["% del nivel superior"] = st.column_config.ProgressColumn(format="%.2f %%", min_value=0, max_value=100)
            else:
                datos_arbol["Índice"] = [v_f[c] for c, _, _ in filas]
                config["Índice"] = st.column_config.NumberColumn(format="%.2f")
            st.caption(f"Valores en {ref_lbl}.")
            st.dataframe(pd.DataFrame(datos_arbol), hide_index=True, width="stretch",
                         height=min(520, 38 + 35 * len(filas)), column_config=config)


# --------------------------------------------------------------------------------------
# Sección DENUE (establecimientos)
# --------------------------------------------------------------------------------------
@st.cache_data(show_spinner="Leyendo DENUE…")
def cargar_denue(ruta: str, mtime: float) -> pd.DataFrame:  # noqa: ARG001
    d = pd.read_csv(ruta, dtype=str)
    d["clase_scian"] = d["clase_scian"].apply(normalizar_codigo)
    d["total_establecimientos"] = pd.to_numeric(d["total_establecimientos"], errors="coerce").fillna(0)
    return d


@st.cache_data(show_spinner="Cargando mapa de estados…")
def cargar_geojson() -> dict | None:
    """GeoJSON de los 32 estados: usa la copia local y solo la descarga si no existe. None si falla."""
    import json
    import urllib.request
    r = ubicar(RUTA_GEOJSON)
    try:
        if r is not None:
            return json.loads(r.read_text(encoding="utf-8"))
        req = urllib.request.Request(URL_GEOJSON, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            crudo = resp.read()
        gj = json.loads(crudo.decode("utf-8"))
        try:  # se guarda para no volver a descargarlo
            destino = Path.cwd() / RUTA_GEOJSON
            destino.parent.mkdir(parents=True, exist_ok=True)
            destino.write_bytes(crudo)
        except OSError:
            pass
        return gj
    except Exception:  # noqa: BLE001
        return None


def tabla_por_entidad(sub: pd.DataFrame) -> pd.DataFrame:
    """Establecimientos por entidad y tamaño (Micro/Pequeña/Mediana/Grande) para las 32 entidades."""
    d = sub.assign(tam=sub["tamano"].map(TAMANO_DE_ESTRATO))
    t = (d.dropna(subset=["tam"]).groupby(["estado", "tam"])["total_establecimientos"].sum()
          .unstack("tam").reindex(index=list(ENTIDADES), columns=ORDEN_ESTRATO_PREFERIDO).fillna(0))
    t["TOTAL"] = t.sum(axis=1)
    t.insert(0, "Entidad", [ENTIDADES[c] for c in t.index])
    t.insert(1, "geo", [CVE_A_GEO[c] for c in t.index])
    return t


def mapa_entidades(sub: pd.DataFrame, codigo: str, key: str) -> None:
    """Mapa coroplético + tabla por entidad del código SCIAN (suma de sus clases)."""
    opciones = ["TODOS"] + ORDEN_ESTRATO_PREFERIDO
    tam = st.radio("Tamaño de las unidades económicas", opciones, horizontal=True, key=f"tam_mapa_{key}",
                   format_func=lambda t: "Todos" if t == "TODOS" else ETIQUETA_TAMANO[t],
                   help="Micro: 0-10 personas · Pequeña: 11-50 · Mediana: 51-250 · Grande: 251 y más.")
    t = tabla_por_entidad(sub)
    # Conteo nacional por estrato (visible sin pasar el cursor)
    nac_tot = t["TOTAL"].sum()
    k = st.columns(1 + len(ORDEN_ESTRATO_PREFERIDO))
    k[0].metric("Total · Nacional", fmt(nac_tot, 0), help="Establecimientos de todos los tamaños.")
    for j, e in enumerate(ORDEN_ESTRATO_PREFERIDO, start=1):
        v = t[e].sum()
        k[j].metric(f"{ETIQUETA_TAMANO[e]} · {RANGO_TAMANO[e]} personas", fmt(v, 0),
                    delta=f"{cociente(v, nac_tot) * 100:.1f} % del total" if nac_tot else None,
                    delta_color="off", delta_arrow="off")
    col = "TOTAL" if tam == "TODOS" else tam
    etq_tam = "todos los tamaños" if tam == "TODOS" else ETIQUETA_TAMANO[tam].lower()
    if t[col].sum() == 0:
        st.info(f"No hay establecimientos de tamaño {etq_tam} registrados para {codigo} en ninguna entidad.")
    else:
        gj = cargar_geojson()
        if gj is None:
            st.warning("No se pudo cargar el mapa de estados (sin copia local en "
                       f"`{RUTA_GEOJSON.as_posix()}` ni conexión). Se muestra solo la tabla.")
        else:
            nombres_geo = {f["properties"].get("name") for f in gj.get("features", [])}
            sin_geo = sorted(t.loc[~t["geo"].isin(nombres_geo), "Entidad"])
            if sin_geo:
                st.warning("Estas entidades no se encontraron en el mapa: " + ", ".join(sin_geo))
            # Textos ya formateados: total y, por estrato, conteo y % del total de la entidad
            def _linea(e: str, i: int) -> str:
                v, tot = t[e].iloc[i], t["TOTAL"].iloc[i]
                txt = f"{ETIQUETA_RANGO[e]}: <b>{v:,.0f}</b>" + (f" ({v / tot * 100:.1f} %)" if tot else "")
                return f"▸ {txt}" if e == tam else txt
            custom = np.array([[t["Entidad"].iloc[i], f"{t['TOTAL'].iloc[i]:,.0f}"]
                               + [_linea(e, i) for e in ORDEN_ESTRATO_PREFERIDO] for i in range(len(t))],
                              dtype=object)
            hover = ("<b>%{customdata[0]}</b><br>Unidades económicas: <b>%{customdata[1]}</b><br>"
                     "<span style='font-size:11px'>Por personal ocupado:</span><br>"
                     + "<br>".join(f"%{{customdata[{i + 2}]}}" for i in range(len(ORDEN_ESTRATO_PREFERIDO)))
                     + "<extra></extra>")
            fig = go.Figure(go.Choropleth(
                geojson=gj, locations=t["geo"], featureidkey="properties.name", z=t[col],
                colorscale=ESCALA_MAPA, zmin=0, marker_line_color="white", marker_line_width=0.8,
                customdata=custom, hovertemplate=hover,
                colorbar=dict(title=dict(text="Establecimientos", side="right"), tickformat=",.0f",
                              thickness=14, len=0.8, outlinewidth=0)))
            fig.update_geos(fitbounds="locations", visible=False)
            fig.update_layout(height=550, margin=dict(l=0, r=0, t=0, b=0), dragmode=False)
            st.plotly_chart(fig, width="stretch", key=f"den_mapa_{key}", config={"displayModeBar": False})
            registrar("DENUE · Mapa por entidad", f"Establecimientos de {etq_tam} por entidad federativa. "
                      f"{codigo} {TITULOS.get(codigo, codigo)}", "INEGI, DENUE.", fig, nombres=dict(zip(t["geo"], t["Entidad"])))
            st.caption(f"Establecimientos de {etq_tam} en {codigo} · {TITULOS.get(codigo, codigo)} "
                       "(suma de todas sus clases SCIAN). Fuente: DENUE, INEGI.")

    nac = t["TOTAL"].sum()
    tabla = (t.drop(columns="geo").rename(columns={**ETIQUETA_RANGO, "TOTAL": "Total"})
              .assign(**{"% del nacional": t["TOTAL"] / nac * 100 if nac else np.nan})
              .sort_values("Total", ascending=False))
    st.dataframe(tabla.style.format({**{c: "{:,.0f}" for c in [*ETIQUETA_RANGO.values(), "Total"]},
                                     "% del nacional": "{:.2f} %"}, na_rep="—"),
                 hide_index=True, width="stretch", height=min(1200, 38 + 35 * len(tabla)))
    st.download_button("Descargar CSV", tabla.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"denue_entidades_{codigo}.csv", mime="text/csv", key=f"csv_ent_{key}")


def prefijos(codigo: str) -> tuple[str, ...]:
    return {"31-33": ("31", "32", "33"), "48-49": ("48", "49")}.get(codigo, (codigo,))


def filtrar_denue(d: pd.DataFrame, codigo: str | list[str]) -> pd.DataFrame:
    codigos = [codigo] if isinstance(codigo, str) else codigo
    return d[d["clase_scian"].str.startswith(sum(map(prefijos, codigos), ()))]


def resolver_denue(codigo: str) -> tuple[str | None, pd.DataFrame]:
    """Como agregar_denue() de dash.py: suma las clases del código; si no hay, sube de nivel."""
    r = ubicar(RUTA_DENUE)
    if r is None:
        return None, pd.DataFrame()
    d = cargar_denue(str(r), r.stat().st_mtime)
    for anc in get_ancestros(codigo):
        sub = filtrar_denue(d, anc)
        if sub["total_establecimientos"].sum() > 0:
            return anc, sub
    return None, d.iloc[0:0]


@st.cache_data(show_spinner="Leyendo razones sociales del DENUE…")
def cargar_denue_razones(ruta: str, mtime: float) -> pd.DataFrame:  # noqa: ARG001
    d = pd.read_csv(ruta, dtype=str)
    d["establecimientos"] = pd.to_numeric(d["establecimientos"], errors="coerce").fillna(0)
    d["sector_publico"] = d["sector_publico"].str.lower().eq("true")
    return d


def top_razones(d: pd.DataFrame, codigo: str | None, cve: str | None, corte: str,
                excluir_publico: bool, n: int) -> pd.DataFrame:
    """Top n de razones sociales por establecimientos grandes. codigo=None → toda la economía."""
    if codigo is not None:
        d = d[d["clase_scian"].str.startswith(prefijos(codigo))]
    if cve is not None:
        d = d[d["cve_ent"] == cve]
    if corte.startswith("251"):
        d = d[d["estrato"].str.startswith("251")]
    if excluir_publico:
        d = d[~d["sector_publico"]]
    d = d[d["raz_social"] != "SIN RAZÓN SOCIAL"]
    t = (d.groupby("raz_social").agg(establecimientos=("establecimientos", "sum"),
                                      estados=("cve_ent", "nunique"))
          .sort_values(["establecimientos", "estados"], ascending=False).head(n).reset_index())
    return t


def razones_sociales(anc: str, cve: str | None, entidad: str, key: str) -> None:
    r = ubicar(RUTA_DENUE_RAZONES)
    if r is None:
        st.info(f"Falta `{RUTA_DENUE_RAZONES.as_posix()}`. Genéralo con `python scripts/denue_razones.py`.")
        return
    d = cargar_denue_razones(str(r), r.stat().st_mtime)
    titulo_pildora("Razones sociales con establecimientos más grandes", tamano="1.05rem",
                   padding="4px 16px", margen="4px 0 8px 0")
    c1, c2, c3, c4 = st.columns([2, 2, 1.4, 1], vertical_alignment="bottom")
    corte = c1.segmented_control("Personal ocupado", ["251 y más personas", "101 y más personas"],
                                 default="251 y más personas", key=f"rs_corte_{key}") or "251 y más personas"
    ambito = c2.segmented_control("Actividad", [anc, "Toda la economía"], default=anc, key=f"rs_amb_{key}",
                                  format_func=lambda a: a if a == "Toda la economía" else f"{a} · {corto(TITULOS.get(a, a), 30)}"
                                  ) or anc
    excluir = c3.checkbox("Excluir sector público", value=True, key=f"rs_pub_{key}",
                          help="Quita las clases SCIAN 93 y las actividades «del sector público».")
    n = int(c4.number_input("Top", min_value=5, max_value=50, value=15, step=5, key=f"rs_n_{key}"))
    codigo = None if ambito == "Toda la economía" else anc
    t = top_razones(d, codigo, cve, corte, excluir, n)
    if t.empty:
        st.info(f"No hay establecimientos de {corte} con razón social para esta selección en {entidad}.")
        return
    tb = t.iloc[::-1]  # el más grande arriba
    fig = go.Figure(go.Bar(
        x=tb["establecimientos"], y=[corto(x, 45) for x in tb["raz_social"]], orientation="h",
        marker=dict(color=PALETA[0], cornerradius=4), text=[f"{v:,.0f}" for v in tb["establecimientos"]],
        textposition="outside", cliponaxis=False, customdata=np.c_[tb["raz_social"], tb["estados"]],
        hovertemplate="<b>%{customdata[0]}</b><br>%{x:,.0f} establecimientos · %{customdata[1]} estado(s)"
                      "<extra></extra>"))
    fig.update_layout(template="plotly_white", height=max(300, 28 * len(tb) + 90),
                      margin=dict(l=10, r=40, t=10, b=10), bargap=0.25, showlegend=False,
                      xaxis=dict(title=f"Establecimientos de {corte}", range=[0, tb["establecimientos"].max() * 1.15]),
                      yaxis=dict(automargin=True))
    st.plotly_chart(estilo_ejes(fig), width="stretch", key=f"den_rs_{key}")
    registrar("DENUE · Razones sociales", f"Razones sociales con más establecimientos de {corte}, {entidad}. "
              + ("Toda la economía" if codigo is None else f"{anc} {TITULOS.get(anc, anc)}"), "INEGI, DENUE.", fig)
    tabla = t.rename(columns={"raz_social": "Razón social", "establecimientos": "Establecimientos",
                              "estados": "Número de estados"})
    st.dataframe(tabla, hide_index=True, width="stretch", height=min(560, 38 + 35 * len(tabla)),
                 column_config={"Establecimientos": st.column_config.NumberColumn(format="localized")})
    st.caption(f"Establecimientos de {corte} en {entidad}"
               + ("" if codigo is None else f", actividad {anc} · {TITULOS.get(anc, anc)}")
               + ". El DENUE reporta el personal ocupado por rangos, así que esto cuenta establecimientos "
                 "grandes, no empleo total. Las razones sociales se comparan tal como están escritas "
                 "(sin espacios sobrantes y en mayúsculas): una misma empresa escrita de dos formas cuenta "
                 "dos veces. Se omiten los establecimientos sin razón social. Fuente: DENUE, INEGI.")
    st.download_button("Descargar CSV", tabla.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"denue_razones_{codigo or 'total'}_{entidad.replace(' ', '_')}.csv",
                       mime="text/csv", key=f"csv_rs_{key}")


def seccion_denue(codigo: str, key: str) -> None:
    anc, sub_nac = resolver_denue(codigo)
    if anc is None:
        return
    tipo = "Exacto" if anc == codigo else "Aproximado"
    c_t, c_r = st.columns([3, 1])
    c_t.markdown(badge(f"Nivel {nivel_de(anc)} · suma de sus clases" if tipo == "Exacto"
                       else f"Mostrando a nivel {nivel_de(anc)}: {anc} · {TITULOS.get(anc, anc)}", tipo),
                 unsafe_allow_html=True)
    if tipo == "Aproximado":
        c_t.caption(f"No hay establecimientos registrados para {codigo}; se usa el nivel más cercano con registros.")
    entidad = c_r.selectbox("Entidad", ["Nacional"] + list(ENTIDADES.values()), key=f"ent_{key}")
    cve = next((k for k, v in ENTIDADES.items() if v == entidad), None)
    sub = sub_nac if cve is None else sub_nac[sub_nac["estado"] == cve]
    total = sub["total_establecimientos"].sum()

    r = ubicar(RUTA_DENUE)
    d_all = cargar_denue(str(r), r.stat().st_mtime)
    if cve is not None:
        d_all = d_all[d_all["estado"] == cve]
    sector = get_ancestros(anc)[-1]
    tot_sector = filtrar_denue(d_all, sector)["total_establecimientos"].sum()
    tot_todo = d_all["total_establecimientos"].sum()
    padre_d = get_ancestros(anc)[1] if len(get_ancestros(anc)) > 1 else None
    tot_padre = filtrar_denue(d_all, padre_d)["total_establecimientos"].sum() if padre_d else tot_todo
    micro = sub.loc[sub["tamano"].isin(TAMANOS[:2]), "total_establecimientos"].sum()

    k = fila_tarjetas(6, key)
    k[0].metric(f"Establecimientos · {entidad}", fmt(total, 0))
    k[1].metric(etq_participacion(TITULOS.get(padre_d, padre_d) if padre_d else "Total de establecimientos"),
                pct(cociente(total, tot_padre) * 100),
                help=(f"Nivel superior: {padre_d} · {TITULOS.get(padre_d, padre_d)}" if padre_d
                      else f"Es un sector: su nivel superior es el total de establecimientos ({entidad})."))
    k[2].metric(f"Participación en el sector {sector}", pct(cociente(total, tot_sector) * 100))
    k[3].metric("Participación en el total", pct(cociente(total, tot_todo) * 100),
                help=f"Total de establecimientos de todas las actividades ({entidad}).")
    k[4].metric("Micro (0 a 10 personas)", pct(cociente(micro, total) * 100))
    k[5].metric("Clases con establecimientos", fmt(sub.loc[sub['total_establecimientos'] > 0, 'clase_scian'].nunique(), 0))
    st.caption("La TMAC no aplica al DENUE: es un corte en un solo momento, sin serie de tiempo.")
    if total == 0:
        st.info(f"No hay establecimientos de esta actividad en {entidad}.")
        return

    hijos_codigo = HIJOS_NAV.get(anc, [])
    nombres_tabs = ["Por tamaño"] + (["Por componente"] if hijos_codigo else []) + ["Por entidad", "Razones sociales", "Tabla"]
    tabs = dict(zip(nombres_tabs, st.tabs(nombres_tabs)))

    with tabs["Por tamaño"]:
        por_t = sub.groupby("tamano")["total_establecimientos"].sum()
        orden = [t for t in TAMANOS if t in por_t.index] + [t for t in por_t.index if t not in TAMANOS]
        por_t = por_t.reindex(orden)
        fig = go.Figure(go.Bar(x=por_t.index, y=por_t.values, marker=dict(color=[COLOR_TAMANO.get(TAMANO_DE_ESTRATO.get(t), GRIS_RESTO) for t in por_t.index],
                                           cornerradius=4),
                               text=[f"{v / total * 100:.1f} %" for v in por_t.values], textposition="outside",
                               cliponaxis=False, hovertemplate="%{x}<br><b>%{y:,.0f}</b> establecimientos<extra></extra>"))
        fig.update_layout(template="plotly_white", height=360, margin=dict(l=10, r=10, t=20, b=10),
                          xaxis=dict(title="Personal ocupado", type="category"),
                          yaxis=dict(title="Establecimientos", gridcolor="#ececec"))
        st.plotly_chart(estilo_ejes(fig), width="stretch", key=f"den_tam_{key}")
        registrar("DENUE · Por tamaño", f"Establecimientos por personal ocupado, {entidad}. {anc} {TITULOS.get(anc, anc)}",
                  "INEGI, DENUE.", fig)
        faltan = [t for t in TAMANOS if t not in set(d_all["tamano"])]
        if faltan:
            st.caption("El archivo no incluye los estratos: " + ", ".join(faltan) + ".")

    if "Por componente" in tabs:
        with tabs["Por componente"]:
            por_h = pd.Series({h: filtrar_denue(sub, h)["total_establecimientos"].sum() for h in hijos_codigo})
            por_h = por_h[por_h > 0].sort_values()
            part = por_h / total * 100
            orden_c = part.sort_values(ascending=False).index.tolist()
            col_h = {c: PALETA[j] if j < MAX_SERIES - 1 else GRIS_RESTO for j, c in enumerate(orden_c)}
            fig = fig_barras_h(
                [corto(f"{h} · {TITULOS.get(h, h)}", 45) for h in part.index], part.values,
                [col_h[h] for h in part.index], [f"{v:.1f} %" for v in part.values],
                "%{customdata[1]}<br>%{x:.2f} % · %{customdata[0]:,.0f} establecimientos<extra></extra>",
                np.c_[por_h.values, [f"{h} · {TITULOS.get(h, h)}" for h in part.index]],
                "% de los establecimientos", [0, max(part.max(), 1) * 1.18])
            st.plotly_chart(fig, width="stretch", key=f"den_comp_{key}")
            registrar("DENUE · Por componente", f"Establecimientos por componente, {entidad}. {anc} {TITULOS.get(anc, anc)}",
                      "INEGI, DENUE.", fig)

    with tabs["Por entidad"]:
        # Siempre a nivel nacional (las 32 entidades), aunque arriba se haya elegido una entidad
        if cve is not None:
            st.caption(f"El mapa muestra las 32 entidades; {entidad} es una de ellas.")
        mapa_entidades(sub_nac, anc, key)

    with tabs["Razones sociales"]:
        razones_sociales(anc, cve, entidad, key)

    with tabs["Tabla"]:
        tabla = (sub.groupby(["clase_scian", "tamano"])["total_establecimientos"].sum()
                    .unstack("tamano", fill_value=0))
        tabla = tabla[[t for t in TAMANOS if t in tabla.columns]]
        tabla["Total"] = tabla.sum(axis=1)
        tabla.insert(0, "Clase", [TITULOS.get(c, c) for c in tabla.index])
        tabla = tabla.sort_values("Total", ascending=False)
        st.dataframe(tabla, width="stretch", height=min(460, 38 + 35 * len(tabla)))
        st.download_button("Descargar CSV", tabla.to_csv().encode("utf-8-sig"),
                           file_name=f"denue_{anc}_{entidad.replace(' ', '_')}.csv", mime="text/csv",
                           key=f"csv_{key}")


# --------------------------------------------------------------------------------------
# Sección Censos Económicos 2024 · Unidades económicas y personal ocupado por entidad
#   La base la genera `python scripts/censos_ue.py` (PO faltante estimado con el PO medio del nivel superior
#   y ajustado para que las entidades sumen el PO nacional publicado).
# --------------------------------------------------------------------------------------
@st.cache_data(show_spinner="Leyendo Censos Económicos 2024…")
def cargar_censos_po(ruta: str, mtime: float) -> pd.DataFrame:  # noqa: ARG001
    return cargar_base_censos(Path(ruta))


def resolver_censos(codigo: str) -> tuple[str | None, pd.DataFrame | None]:
    """Código a mostrar (el propio o el ancestro más cercano que esté en los Censos) y la base."""
    r = ubicar(RUTA_CENSOS_PO)
    if r is None:
        return None, None
    po = cargar_censos_po(str(r), r.stat().st_mtime)
    codigos = set(po["CODIGO"].dropna())
    return next((a for a in get_ancestros(codigo) if a in codigos), None), po


def cadena_ue_censos(ue_nac: pd.Series, codigo: str) -> list[tuple[str, float]]:
    """[(código, UE nacional publicada)] del código hasta su sector, solo niveles con dato (fila «00 EUM»)."""
    return [(a, float(ue_nac[a])) for a in get_ancestros(codigo) if a in ue_nac.index and pd.notna(ue_nac[a])]


def vinetas_participacion_ue(ue_nac: pd.Series, codigo: str) -> list[str]:
    """Frases «El subsector 431 concentra el 16.2% de las UE del sector 43.» desde el subsector hasta el código.
    Cada frase compara un nivel con su padre inmediato; si falta alguno de los dos, se omite."""
    def _v(c):
        v = ue_nac.get(c, np.nan)
        return float(v) if pd.notna(v) else np.nan

    if nivel_de(codigo) == "Sector":
        p = cociente(_v(codigo), _v("TOTAL")) * 100
        return [] if pd.isna(p) else [f"El sector {codigo} concentra el {p:.1f}% de las UE del total nacional."]
    articulo = {"Subsector": ("El", "concentra"), "Rama": ("La", "concentra"),
                "Subrama": ("La", "representa"), "Clase": ("La", "representa")}
    anc = get_ancestros(codigo)
    frases = []
    for hijo, padre in reversed(list(zip(anc[:-1], anc[1:]))):
        p = cociente(_v(hijo), _v(padre)) * 100
        if pd.isna(p):
            continue
        art, verbo = articulo[nivel_de(hijo)]
        de = "de la" if nivel_de(padre) in ("Rama", "Subrama") else "del"
        frases.append(f"{art} {nivel_de(hijo).lower()} {hijo} {verbo} el {p:.1f}% de las UE {de} "
                      f"{nivel_de(padre).lower()} {padre}.")
    return frases


def fig_dona_ue_censos(ue_nac: pd.Series, codigo: str) -> go.Figure:
    """Dona: la actividad (guinda) y «Resto de <padre>», «Resto de <abuelo>»… hasta el sector.
    Si la actividad es un sector, sector frente al resto del total nacional de UE."""
    cadena = cadena_ue_censos(ue_nac, codigo)
    if nivel_de(codigo) == "Sector" and pd.notna(ue_nac.get("TOTAL", np.nan)):
        cadena = cadena + [("TOTAL", float(ue_nac["TOTAL"]))]
    etiquetas, valores, nombres = [codigo], [cadena[0][1]], [TITULOS.get(codigo, codigo)]
    for (_, v_hijo), (padre, v_padre) in zip(cadena[:-1], cadena[1:]):
        if v_padre - v_hijo <= 0:  # el hijo es todo el padre (p. ej. clase única): no hay «resto»
            continue
        etiquetas.append("Resto del total" if padre == "TOTAL" else f"Resto de {padre}")
        nombres.append("Total nacional, todas las actividades" if padre == "TOTAL" else TITULOS.get(padre, padre))
        valores.append(max(v_padre - v_hijo, 0))
    colores = [PALETA[0], PALETA[1], PALETA[4], "#E4D3BC", "#F3EADF"][:len(valores)]
    fig = go.Figure(go.Pie(
        labels=etiquetas, values=valores, hole=0.6, sort=False, direction="clockwise",
        marker=dict(colors=colores, line=dict(color="white", width=2)),
        customdata=nombres, textinfo="percent", textposition="inside", insidetextorientation="horizontal",
        hovertemplate="<b>%{label}</b><br>%{customdata}<br>UE: %{value:,.0f}<br>%{percent}<extra></extra>"))
    fig.add_annotation(text=f"<b>{cadena[0][1]:,.0f}</b><br>UE", x=0.5, y=0.5, showarrow=False,
                       font=dict(size=20, color="black"))
    fig.update_layout(height=320, margin=dict(l=10, r=10, t=10, b=10), showlegend=True,
                      legend=dict(orientation="h", y=-0.05, x=0.5, xanchor="center"),
                      paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)")
    fig.update_traces(textfont_color=["white"] * min(2, len(valores)) + ["black"] * max(0, len(valores) - 2))
    return fig


def seccion_censos(codigo: str, key: str) -> None:
    anc, po = resolver_censos(codigo)
    if anc is None:
        return
    tipo = "Exacto" if anc == codigo else "Aproximado"
    st.markdown(badge(f"Nivel {nivel_de(anc)}" if tipo == "Exacto"
                      else f"Mostrando a nivel {nivel_de(anc)}: {anc} · {TITULOS.get(anc, anc)}", tipo),
                unsafe_allow_html=True)
    if tipo == "Aproximado":
        st.caption(f"Los Censos Económicos no publican {codigo}; se usa el nivel más cercano con dato.")

    t = por_entidad_censos(po, anc)
    t["Entidad"] = t["E03"].map(ENTIDADES)
    t["geo"] = t["E03"].map(CVE_A_GEO)
    nombre_nivel = {"SECTOR": "sector", "SUBSECTOR": "subsector", "RAMA": "rama", "SUBRAMA": "subrama",
                    "CLASE": "clase", "TOTAL": "total de la entidad"}
    origen = t["NIVEL_PO_MEDIO"].map(nombre_nivel).fillna("") + " " + t["CODIGO_PO_MEDIO"].fillna("")
    origen = origen.str.replace(" TOTAL", "", regex=False).str.strip()
    t["Dato"] = np.select(
        [t["SIN_REGISTRO"], t["CUADRADO"], t["IMPUTADO"]],
        ["Sin unidades económicas",
         "PO estimado con el PO medio de " + origen + ", ajustado al total nacional publicado",
         "PO estimado con el PO medio de " + origen],
        "Publicado por INEGI")

    # Totales nacionales: los publica INEGI en la fila «00 EUM»; si el PO es confidencial, se suman las entidades.
    fila_nac = po[(po["E03"] == "00") & (po["CODIGO"] == anc)]
    ue_nac = fila_nac["UE"].iloc[0] if not fila_nac.empty else t["UE"].sum()
    po_nac_pub = fila_nac["PO_INEGI"].iloc[0] if not fila_nac.empty else np.nan
    po_nac = po_nac_pub if pd.notna(po_nac_pub) else t["PO"].sum()
    n_est = int(t["IMPUTADO"].sum())

    k = st.columns(4)
    k[0].metric("Unidades económicas · Nacional", fmt(ue_nac, 0))
    k[1].metric("Personal ocupado · Nacional", fmt(po_nac, 0),
                help="Publicado por INEGI." if pd.notna(po_nac_pub)
                else "INEGI no lo publica a nivel nacional: suma de las 32 entidades (incluye estimaciones).")
    k[2].metric("Personal ocupado medio · Nacional", fmt(po_nac / ue_nac if ue_nac else np.nan, 1),
                help="Personas ocupadas por unidad económica (PO / UE).")
    k[3].metric("Entidades con PO estimado", f"{n_est} de {(~t['SIN_REGISTRO']).sum()}",
                help="Entidades donde INEGI no publica el personal ocupado (confidencialidad). Primero se "
                     "estima UE × personal ocupado medio (PO/UE) del nivel superior más cercano con dato en la "
                     "misma entidad. Si INEGI publica el PO nacional, lo que falta (nacional − entidades "
                     "publicadas) se reparte entre las entidades ocultas en proporción a esa estimación, "
                     "de modo que la suma de entidades da el nacional publicado.")

    # Participaciones nacionales (UE y PO): en el padre SCIAN más cercano con dato y en el total nacional.
    # Se usa el valor publicado del padre (fila «00 EUM»), no la suma de sus hijos.
    nac_cod = po[po["E03"] == "00"].set_index("CODIGO")

    def _ue_po_nac(c: str) -> tuple[float, float]:
        f = nac_cod.loc[c]
        po_c = f["PO_INEGI"] if pd.notna(f["PO_INEGI"]) else po.loc[(po["E03"] != "00") & (po["CODIGO"] == c), "PO"].sum()
        return f["UE"], po_c

    padre_c = next((a for a in get_ancestros(anc)[1:] if a in nac_cod.index), "TOTAL")
    ue_p, po_p = _ue_po_nac(padre_c)
    ue_t, po_t = _ue_po_nac("TOTAL")
    nom_p = TITULOS.get(padre_c, padre_c) if padre_c != "TOTAL" else "Total nacional"
    ayuda_p = (f"Nivel superior: {padre_c} · {nom_p}" if padre_c != "TOTAL"
               else "Es un sector: su nivel superior es el total nacional.")
    p = fila_tarjetas(4, key)
    p[0].metric(etq_participacion(nom_p, "UE · participación"), pct(cociente(ue_nac, ue_p) * 100), help=ayuda_p)
    p[1].metric("UE · participación en el total", pct(cociente(ue_nac, ue_t) * 100), help="Total nacional, todas las actividades.")
    p[2].metric(etq_participacion(nom_p, "PO · participación"), pct(cociente(po_nac, po_p) * 100), help=ayuda_p)
    p[3].metric("PO · participación en el total", pct(cociente(po_nac, po_t) * 100), help="Total nacional, todas las actividades.")
    st.caption("La TMAC no aplica a los Censos Económicos: solo se tiene un levantamiento (2024).")
    if ue_nac == 0:
        st.info(f"No hay unidades económicas registradas para {anc} en ninguna entidad.")
        return

    st.markdown("#### Total de unidades económicas y participación")
    c_dona, c_txt = st.columns([2, 3], vertical_alignment="center")
    ue_nac_cod = nac_cod["UE"]
    with c_dona:
        fig = fig_dona_ue_censos(ue_nac_cod, anc)
        st.plotly_chart(fig, width="stretch", key=f"censos_dona_{key}", config={"displayModeBar": False})
        registrar("Censos · Unidades económicas", f"Unidades económicas y participación. {anc} {TITULOS.get(anc, anc)}",
                  "INEGI, Censos Económicos 2024.", fig)
    with c_txt:
        vinetas = vinetas_participacion_ue(ue_nac_cod, anc)
        if vinetas:
            st.markdown("\n".join(f"- {v}" for v in vinetas))
    st.caption("Unidades económicas nacionales publicadas por INEGI (Censos Económicos 2024) para cada nivel SCIAN.")

    indicadores = {"UE": ("Unidades económicas", "Unidades", ",.0f"),
                   "PO": ("Personal ocupado", "Personas", ",.0f"),
                   "PO_MEDIO": ("Personal ocupado medio", "Personas por UE", ",.1f")}
    ind = st.segmented_control("Indicador del mapa", list(indicadores), default="PO", required=True,
                               format_func=lambda c: indicadores[c][0], key=f"ind_censos_{key}")
    etq_ind, unidades, formato = indicadores[ind]
    z = t[ind].where(~t["SIN_REGISTRO"], 0 if ind != "PO_MEDIO" else np.nan)

    gj = cargar_geojson()
    if gj is None:
        st.warning("No se pudo cargar el mapa de estados (sin copia local en "
                   f"`{RUTA_GEOJSON.as_posix()}` ni conexión). Se muestra solo la tabla.")
    else:
        po_txt = np.where(t["IMPUTADO"], t["PO"].map(lambda v: f"{v:,.0f} (estimado)"),
                          t["PO"].map(lambda v: f"{v:,.0f}"))
        medio_txt = t["PO_MEDIO"].map(lambda v: "—" if pd.isna(v) else f"{v:,.1f}")
        # Estratos por personal ocupado: los Censos no los publican por entidad, se toman del DENUE
        r_den = ubicar(RUTA_DENUE)
        estratos_txt = [""] * len(t)
        if r_den is not None:
            den = tabla_por_entidad(filtrar_denue(cargar_denue(str(r_den), r_den.stat().st_mtime), anc))
            if den["TOTAL"].sum() > 0:
                den = den.reindex(t["E03"].values).fillna(0)
                estratos_txt = [
                    "<br><span style='font-size:11px'>Establecimientos por tamaño (DENUE):</span><br>"
                    + "<br>".join(f"{ETIQUETA_RANGO[e]}: {den[e].iloc[i]:,.0f}"
                                  + (f" ({den[e].iloc[i] / den['TOTAL'].iloc[i] * 100:.1f} %)"
                                     if den["TOTAL"].iloc[i] else "")
                                  for e in ORDEN_ESTRATO_PREFERIDO)
                    for i in range(len(t))]
        custom = np.array([[t["Entidad"].iloc[i], f"{t['UE'].iloc[i]:,.0f}", po_txt[i], medio_txt.iloc[i],
                            t["Dato"].iloc[i], estratos_txt[i]] for i in range(len(t))], dtype=object)
        fig = go.Figure(go.Choropleth(
            geojson=gj, locations=t["geo"], featureidkey="properties.name", z=z,
            colorscale=ESCALA_MAPA, zmin=0, marker_line_color="white", marker_line_width=0.8,
            customdata=custom,
            hovertemplate=("<b>%{customdata[0]}</b><br>Unidades económicas: <b>%{customdata[1]}</b><br>"
                           "Personal ocupado: <b>%{customdata[2]}</b><br>"
                           "Personal ocupado medio: <b>%{customdata[3]}</b><br>"
                           "<i>%{customdata[4]}</i>%{customdata[5]}<extra></extra>"),
            colorbar=dict(title=dict(text=unidades, side="right"), tickformat=formato,
                          thickness=14, len=0.8, outlinewidth=0)))
        fig.update_geos(fitbounds="locations", visible=False)
        fig.update_layout(height=550, margin=dict(l=0, r=0, t=0, b=0), dragmode=False)
        st.plotly_chart(fig, width="stretch", key=f"censos_mapa_{key}", config={"displayModeBar": False})
        registrar("Censos · Mapa por entidad", f"{etq_ind} por entidad federativa. {anc} {TITULOS.get(anc, anc)}",
                  "INEGI, Censos Económicos 2024." + ("" if ind == "UE" or not n_est else
                                                      f" Personal ocupado estimado en {n_est} entidades donde INEGI no lo publica."),
                  fig, nombres=dict(zip(t["geo"], t["Entidad"])))
    st.caption(f"{etq_ind} en {anc} · {TITULOS.get(anc, anc)} por entidad federativa. Fuente: Censos "
               "Económicos 2024, INEGI. Donde INEGI no publica el personal ocupado se estima UE × personal "
               "ocupado medio (PO/UE) del nivel superior más cercano con dato en la misma entidad y, si hay "
               "PO nacional publicado, se ajusta para que las entidades sumen ese nacional (estimación no "
               "oficial). En entidades estimadas, el personal ocupado medio es PO estimado / UE. El desglose por "
               "tamaño que aparece al pasar el cursor viene del DENUE (establecimientos), porque los Censos no lo "
               "publican por entidad; por eso su total puede no coincidir con las unidades económicas.")

    tabla = (t.assign(pct=t["PO"] / t["PO"].sum() * 100 if t["PO"].sum() else np.nan)
              [["Entidad", "UE", "PO", "PO_MEDIO", "pct", "Dato"]]
             .rename(columns={"UE": "Unidades económicas", "PO": "Personal ocupado",
                              "PO_MEDIO": "Personal ocupado medio", "pct": "% del PO nacional"})
             .sort_values(etq_ind, ascending=False))
    tabla.loc[tabla["Dato"] == "Sin unidades económicas", "Personal ocupado medio"] = np.nan
    st.dataframe(tabla.style.format({"Unidades económicas": "{:,.0f}", "Personal ocupado": "{:,.0f}",
                                     "Personal ocupado medio": "{:,.1f}", "% del PO nacional": "{:.2f} %"},
                                    na_rep="—"),
                 hide_index=True, width="stretch", height=min(1200, 38 + 35 * len(tabla)))
    st.download_button("Descargar CSV", tabla.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"censos_ue_po_entidades_{anc}.csv", mime="text/csv", key=f"csv_censos_{key}")


# --------------------------------------------------------------------------------------
# Sección Inversión Extranjera Directa (Secretaría de Economía, RNIE)
#   La base la genera `python scripts/ied.py` desde raw/2026_3T_Flujos_EF_OR_11A.xlsx: acumulados
#   anuales por trimestre, nacional = suma de entidades (las cifras confidenciales «C» cuentan como 0).
# --------------------------------------------------------------------------------------
@st.cache_data(show_spinner="Leyendo IED…")
def cargar_ied(ruta: str, mtime: float) -> tuple[pd.DataFrame, dict]:  # noqa: ARG001
    d = pd.read_csv(ruta, dtype={"codigo": str})
    d["codigo"] = d["codigo"].apply(normalizar_codigo)
    return d, acumulados_ied(d)


def datos_ied() -> tuple[pd.DataFrame, dict] | tuple[None, None]:
    r = ubicar(RUTA_IED)
    return cargar_ied(str(r), r.stat().st_mtime) if r is not None else (None, None)


def niveles_ied(codigo: str, codigos_ied: set[str]) -> list[tuple[str, str]]:
    """[(código, código del padre para la participación)] de sector, subsector y rama de la actividad,
    solo los que publica la IED. El padre del sector es el total nacional."""
    anc = get_ancestros(codigo)
    sector = anc[-1]
    cadena = [(sector, TOTAL_IED)]
    for lon, padre in ((3, sector), (4, codigo[:3])):
        if "-" not in codigo and len(codigo) >= lon:
            cadena.append((codigo[:lon], padre))
    return [(c, p) for c, p in cadena if c in codigos_ied]


def etiqueta_trim(anio: int, trim: int, es_inicio: bool) -> str:
    """Periodo completo del año (1T al inicio, 4T al final) se muestra solo como año."""
    return str(anio) if trim == (1 if es_inicio else 4) else f"{trim}T{anio}"


def _arco(t0: float, t1: float, r_in: float = 0.62, r_out: float = 1.0, n: int = 80):
    """Polígono de un sector de anillo entre los ángulos t0 y t1 (grados; 180 = izquierda, 0 = derecha)."""
    t = np.radians(np.linspace(t0, t1, n))
    x = np.concatenate([r_out * np.cos(t), r_in * np.cos(t[::-1])])
    y = np.concatenate([r_out * np.sin(t), r_in * np.sin(t[::-1])])
    return np.append(x, x[0]), np.append(y, y[0])


def fig_media_dona(monto: float, part: float, texto_pct: str, hover_act: str, hover_resto: str) -> go.Figure:
    """Media dona superior: la actividad en guinda desde la izquierda, el resto en dorado claro."""
    fig = go.Figure()
    corte = 180 - 180 * part
    for (t0, t1), color, hov in (((180, corte), PALETA[0], hover_act), ((corte, 0), "#E4D3BC", hover_resto)):
        if abs(t1 - t0) < 1e-9:
            continue
        x, y = _arco(t0, t1)
        fig.add_trace(go.Scatter(x=x, y=y, fill="toself", fillcolor=color, mode="lines",
                                 line=dict(color="white", width=1.5), hoveron="fills",
                                 hoverinfo="text", text=hov, showlegend=False))
    fig.add_annotation(x=0, y=0.36, text=f"<b>{part * 100:.1f}%</b>", showarrow=False,
                       font=dict(size=26, color=PALETA[0]))
    fig.add_annotation(x=0, y=0.13, text=texto_pct, showarrow=False, font=dict(size=13, color="#4b4b4b"))
    fig.add_annotation(x=0, y=-0.17, text=f"<b>{monto:,.0f} mdd</b>", showarrow=False,
                       font=dict(size=22, color="black"))
    fig.update_xaxes(visible=False, range=[-1.08, 1.08])
    fig.update_yaxes(visible=False, range=[-0.32, 1.05], scaleanchor="x", scaleratio=1)
    fig.update_layout(height=210, margin=dict(l=0, r=0, t=5, b=5), paper_bgcolor="rgba(0,0,0,0)",
                      plot_bgcolor="rgba(0,0,0,0)", hoverlabel=dict(bgcolor="white"))
    return fig


def selector_periodo_ied(df: pd.DataFrame, acum: dict, key: str):
    """Año y trimestre inicial / final. Devuelve ((a0, t0), (a1, t1)) o None si el periodo no es válido."""
    disp = sorted(set(zip(df["anio"], df["trimestre"])))
    anios = sorted({a for a, _ in disp})
    a_max, t_max = disp[-1]
    a_def = max(anios[0], a_max - 3)
    c1, c2, c3, c4 = st.columns(4)
    a0 = c1.selectbox("Año inicial", anios, index=anios.index(a_def), key=f"{key}_a0")
    t0 = c2.selectbox("Trimestre inicial", [1, 2, 3, 4], index=0, key=f"{key}_t0", format_func=lambda t: f"{t}T")
    a1 = c3.selectbox("Año final", anios, index=len(anios) - 1, key=f"{key}_a1")
    t1 = c4.selectbox("Trimestre final", [1, 2, 3, 4], index=t_max - 1, key=f"{key}_t1",
                      format_func=lambda t: f"{t}T")
    if (a0, t0) > (a1, t1):
        st.error("El periodo inicial debe ser anterior o igual al final.")
        return None
    if (a1, t1) > (a_max, t_max):
        st.error(f"El último trimestre publicado es {t_max}T{a_max}.")
        return None
    if not periodo_valido_ied(acum, (a0, t0), (a1, t1)):
        a_min, t_min = disp[0]
        st.error(f"El archivo publica acumulados anuales desde {t_min}T{a_min}: en {a_min} el periodo solo puede "
                 f"iniciar en 1T o {t_min + 1}T y terminar en {t_min}T o 4T.")
        return None
    return (a0, t0), (a1, t1)


def nivel_ied_lamina(c: str, monto: float, monto_p: float, de: str) -> dict:
    """Un nivel de la IED para las láminas; part = None si no se puede dibujar la media dona."""
    part = cociente(monto, monto_p)
    ok = pd.notna(part) and monto >= 0 and monto_p > 0 and part <= 1
    return {"codigo": c, "nombre": TITULOS.get(c, c), "monto": f"{fmt(monto, 0)} mdd", "de": de,
            "part": float(part) if ok else None,
            "aviso": "Desinversión neta en el periodo." if pd.notna(monto) and monto < 0
            else f"Sin participación {de}: el nivel superior tiene desinversión neta o un monto menor."}


def seccion_ied(codigo: str, key: str) -> None:
    df, acum = datos_ied()
    codigos = set(df["codigo"])
    niveles = niveles_ied(codigo, codigos)
    per = selector_periodo_ied(df, acum, key)
    if per is None:
        return
    ini, fin = per
    lbl_ini, lbl_fin = etiqueta_trim(*ini, True), etiqueta_trim(*fin, False)
    rotulo = lbl_ini if lbl_ini == lbl_fin else f"{lbl_ini} – {lbl_fin}"
    st.markdown(f"<div style='font-size:1.25rem;font-weight:600;margin:6px 0 2px 0;"
                f"border-bottom:3px solid {PALETA[0]};padding-bottom:4px;'>IED, {html.escape(rotulo)}</div>",
                unsafe_allow_html=True)
    if len(codigo) > 4 and "-" not in codigo:
        st.caption(f"La IED se publica hasta rama (4 dígitos); se muestran los niveles superiores de {codigo}.")

    def frase(c: str, p: str) -> str:
        if p == TOTAL_IED:
            return "de la IED total"
        return f"del {nivel_de(p).lower()} {p}"

    # Dos filas de 3 columnas: títulos (alineados abajo) y donas, para que las donas queden a la misma altura
    titulos = st.columns(3, vertical_alignment="bottom")
    cols = st.columns(3)
    niveles_lam = []
    for col_t, col, (c, p) in zip(titulos, cols, niveles):
        nombre = TITULOS.get(c, df.loc[df["codigo"] == c, "nombre"].iloc[0])
        monto = monto_periodo_ied(acum, c, ini, fin)
        monto_p = monto_periodo_ied(acum, p, ini, fin)
        part = cociente(monto, monto_p)
        niveles_lam.append(nivel_ied_lamina(c, monto, monto_p, frase(c, p)))
        col_t.markdown(f"<div style='text-align:center;font-weight:600;'>"
                       f"{html.escape(c)} {html.escape(nombre)}</div>", unsafe_allow_html=True)
        with col:
            if pd.isna(part) or monto < 0 or monto_p <= 0 or not 0 <= part <= 1:
                st.metric("IED acumulada", f"{monto:,.0f} mdd" if pd.notna(monto) else "—",
                          help=f"Referencia ({'total' if p == TOTAL_IED else p}): {fmt(monto_p, 0)} mdd")
                st.warning(f"Participación: {pct(part * 100) if pd.notna(part) else '—'} {frase(c, p)}. Hay "
                           "desinversión neta en el periodo (aquí o en el nivel superior), por eso no se dibuja "
                           "la dona.")
                continue
            ref = "IED total" if p == TOTAL_IED else f"{nivel_de(p)} {p}"
            fig = fig_media_dona(
                monto, part, frase(c, p),
                f"{c}: {monto:,.1f} mdd ({part * 100:.1f}%)",
                f"Resto de {ref}: {monto_p - monto:,.1f} mdd ({(1 - part) * 100:.1f}%)")
            st.plotly_chart(fig, key=f"{key}_dona_{c}", config={"displayModeBar": False})
    registrar("IED · Participación", f"IED, {rotulo}", "Secretaría de Economía, RNIE. Millones de dólares; cifras "
              "originalmente publicadas. Las confidenciales cuentan como 0.",
              spec={"tipo": "ied", "rotulo": rotulo, "niveles": niveles_lam})
    st.caption("Fuente: Secretaría de Economía, Registro Nacional de Inversiones Extranjeras (RNIE), flujos de IED "
               "por actividad económica (SCIAN 2023), millones de dólares corrientes; cifras originalmente "
               "publicadas al cierre de cada trimestre. Montos nacionales por actividad = suma de las entidades "
               "federativas; las cifras confidenciales («C») se cuentan como 0, por lo que pueden quedar por "
               "debajo de lo efectivamente invertido.")


# --------------------------------------------------------------------------------------
# Comercio exterior: exportaciones e importaciones de los bienes (TIGIE) que la correlación asigna a la actividad
# --------------------------------------------------------------------------------------
FLUJOS_COMERCIO = {"exportaciones": ("Exportaciones", PALETA[2]), "importaciones": ("Importaciones", "#A9D9C8")}
MAX_INCIERTO = 0.10     # con más de 10 % del monto reservado o sin asignar no se calculan variaciones ni TMAC
MAX_RECLASIFICADO = 0.10  # ni tasas que crucen un cambio de tarifa que movió más de 10 % del comercio de la actividad
MIN_VISIBLE = 0.05      # con menos de 5 % visible, el año se rotula «Reservado» en vez de dibujar una barra casi en cero
COLOR_PARCIAL = {"exportaciones": "#94AAA0", "importaciones": "#DCEFE8"}
MAX_SIN_REFERENCIA = 0.5  # ni cuando más de la mitad de los productos tiene montos reservados imposibles de estimar
FUENTE_COMERCIO = ("Banco de México, Cubo de Comercio Exterior (cifras anuales en dólares); INEGI, correlación "
                   "TIGIE–SCIAN 2018–2026. No incluye los montos reservados.")


@st.cache_data(show_spinner="Leyendo comercio exterior…")
def cargar_comercio(ruta: str, mtime: float) -> tuple[pd.DataFrame, pd.DataFrame]:  # noqa: ARG001
    """(productos, montos): montos tiene un renglón por producto y año con comercio; valor NaN = reservado."""
    d = pd.read_csv(ruta, dtype=str, encoding="utf-8-sig", keep_default_na=False)
    anios = [c for c in d.columns if c.isdigit()]
    m = d.reset_index(names="id").melt(["id", "flujo"], anios, var_name="anio", value_name="valor")
    m = m[m["valor"] != ""].copy()
    m["anio"] = m["anio"].astype(int)
    m["valor"] = pd.to_numeric(m["valor"], errors="coerce")
    # Tamaño probable de un monto reservado: promedio de los años completos en que ese producto sí es visible
    # Fuera de la vigencia de su código solo hay residuos de unos días: ni sirven de referencia ni cuentan como ocultos
    vigente = m["anio"].between(m["id"].map(d["desde"].astype(int)), m["id"].map(d["hasta"].astype(int)))
    m, vigente = m[vigente | m["valor"].notna()].copy(), vigente[vigente | m["valor"].notna()]
    completos = m[vigente & ~m["anio"].isin(PARCIAL)]
    ref = completos.groupby("id")["valor"].mean()
    m["estimado"] = np.where(m["valor"].isna(), m["id"].map(ref) * m["anio"].map(PARCIAL).map(
        lambda p: p[1] if isinstance(p, tuple) else 1.0), 0.0)
    return d.drop(columns=anios), m


def datos_comercio() -> tuple[pd.DataFrame, pd.DataFrame] | tuple[None, None]:
    r = ubicar(RUTA_COMERCIO)
    return cargar_comercio(str(r), r.stat().st_mtime) if r is not None else (None, None)


@st.cache_data(show_spinner=False)
def comercio_de(ruta: str, mtime: float, codigo: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """(resumen por flujo y año, montos por producto) de los bienes cuya clase SCIAN está en `codigo`."""
    prod, m = cargar_comercio(ruta, mtime)
    pre = prefijos(codigo)
    # Un producto con varias clases posibles solo se suma si todas están en la actividad; si no, queda como dudoso
    dentro = {c: [k.startswith(pre) for k in c.split(";")] for c in prod["clases"].unique() if c}
    grado = prod["clases"].map(lambda c: 0 if not c else 2 if all(dentro[c]) else int(any(dentro[c])))
    m = m.assign(grado=m["id"].map(grado))
    mio, duda = m[m["grado"] == 2], m[m["grado"] == 1]
    r = mio.groupby(["flujo", "anio"]).agg(
        visible=("valor", lambda s: s.sum(min_count=1)), productos=("id", "size"),
        reservados=("valor", lambda s: s.isna().sum()), sin_ref=("estimado", lambda s: s.isna().sum()),
        oculto=("estimado", "sum"))
    r["dudoso"] = duda.groupby(["flujo", "anio"])["valor"].sum().reindex(r.index).fillna(0)
    faltante = r["oculto"] + r["dudoso"]
    r["incierto"] = faltante / (r["visible"].fillna(0) + faltante)
    r["confiable"] = (r["visible"].notna() & (r["incierto"].fillna(1) <= MAX_INCIERTO)
                      & (r["sin_ref"] / r["productos"] <= MAX_SIN_REFERENCIA))
    return r, mio.merge(prod[["tigie", "descripcion", "clases"]], left_on="id", right_index=True)


@st.cache_data(show_spinner=False)
def reclasificado(ruta: str, mtime: float, codigo: str) -> dict[tuple[str, int], float]:
    """{(flujo, año de la tarifa nueva): parte del comercio de la actividad que entró o salió por el cambio de códigos}.

    Compara, antes y después, qué proporción de cada subpartida (6 dígitos) se asigna a la actividad; si la subpartida es
    nueva o desapareció, se compara la partida (4 dígitos)."""
    prod, m = cargar_comercio(ruta, mtime)
    pre = prefijos(codigo)
    dentro = {c: bool(c) and all(k.startswith(pre) for k in c.split(";")) for c in prod["clases"].unique()}
    m = m.assign(mio=m["id"].map(prod["clases"]).map(dentro), h6=m["id"].map(prod["tigie"]).str[:6])
    m = m[m["h6"].str[:4].isin(m.loc[m["mio"], "h6"].str[:4].unique())]
    r = {}
    for corte in CAMBIOS_TARIFA:
        for f, x in m[m["anio"].isin([corte - 1, corte])].groupby("flujo"):
            lados = x.groupby("h6")["anio"].nunique()
            sueltas = set(lados[lados < 2].index.str[:4])
            x = x.assign(k=x["h6"].where(~x["h6"].str[:4].isin(sueltas), x["h6"].str[:4]))
            total = x.pivot_table(index="k", columns="anio", values="valor", aggfunc="sum")
            hay = x.pivot_table(index="k", columns="anio", values="mio", aggfunc="size").reindex(total.index).notna()
            mio = x[x["mio"]].pivot_table(index="k", columns="anio", values="valor", aggfunc="sum").reindex(
                index=total.index, columns=total.columns).fillna(0)
            if total.shape[1] < 2 or not mio.to_numpy().sum():
                continue
            parte = (mio / total.where(total > 0)).where(hay, 0)  # todo reservado: no se sabe y no se compara
            cambio = (parte[corte] - parte[corte - 1]).abs() * total.fillna(0).mean(axis=1)
            r[f, corte] = float(cambio.sum() / mio.sum().mean())
    return r


def resolver_comercio(codigo: str) -> str | None:
    """El código o su nivel superior más cercano que tenga bienes con comercio."""
    prod, _ = datos_comercio()
    if prod is None:
        return None
    clases = {k for c in prod["clases"].unique() if c and ";" not in c for k in [c]}
    return next((a for a in get_ancestros(codigo) if any(k.startswith(prefijos(a)) for k in clases)), None)


def nombre_producto(fila: pd.Series, codigo: str) -> str:
    """«8708299900 Los demás · …»: a los nombres genéricos se les agrega la actividad, o la partida si ya es la clase."""
    d = fila["descripcion"].rstrip(". ")
    if len(d) < 25 or _norm_texto(d).startswith(("los demas", "las demas", "cuando la")):
        clase = fila["clases"].split(";")[0]
        actividad = TITULOS.get(clase, clase)
        d = corto(d, 25) + (f" · {actividad}" if actividad != TITULOS.get(codigo) else f" · partida {fila['tigie'][:4]}")
    return f"{fila['tigie']} {corto(d, 52)}"


def fig_balanza(vis: dict, ok: dict, saldos: dict[int, float], anios: list[int], reservado: dict[str, list[int]]) -> go.Figure:
    """Exportaciones hacia arriba, importaciones hacia abajo y la balanza como línea, en millones de dólares.

    Los años sin información suficiente van en un tono más claro, como otra serie, y los reservados solo con un rótulo."""
    x = [str(a) for a in anios]
    datos = {f: (vis[f] / 1e6).reindex(anios).where(lambda s, f=f: ~s.index.isin(reservado[f])) for f in FLUJOS_COMERCIO}
    maximo = max((s.max() for s in datos.values() if s.notna().any()), default=0)
    dec = 0 if maximo >= 1000 else 1
    fig = go.Figure()
    for f, (nombre, color) in FLUJOS_COMERCIO.items():
        firme = ok[f].reindex(anios)
        for s, nom, col in ((datos[f].where(firme), nombre, color),
                            (datos[f].where(~firme), f"{nombre} (parcial)", COLOR_PARCIAL[f])):
            if s.notna().any():
                fig.add_trace(go.Bar(x=x, y=(s if f == "exportaciones" else -s).values, name=nom, marker_color=col,
                                     text=["" if pd.isna(v) else fmt(v, dec) for v in s], textposition="outside",
                                     textfont=dict(color="black"), cliponaxis=False,
                                     hovertemplate="%{x}: %{text} mdd<extra>" + nom + "</extra>"))
        for a in reservado[f]:
            fig.add_annotation(x=anios.index(a), y=0, text="Reservado", showarrow=False, font=dict(size=11, color="#666"),
                               yshift=10 if f == "exportaciones" else -10)
    b = pd.Series(saldos).reindex(anios) / 1e6
    if b.notna().any():
        rot = ["" if pd.isna(v) else fmt(v, dec) for v in b]
        fig.add_trace(go.Scatter(x=x, y=b.values, name="Balanza comercial", mode="lines+markers", text=rot,
                                 line=dict(color=PALETA[1], width=2.5), marker=dict(symbol="diamond", size=9, color=PALETA[1]),
                                 hovertemplate="%{x}: %{text} mdd<extra>Balanza comercial</extra>"))
        for i, (v, t) in enumerate(zip(b, rot)):  # x = posición: un «2023» se leería como la categoría número 2023
            if t:  # hacia el cero, para no encimarse con el valor de la barra
                fig.add_annotation(x=i, y=v, text=t, showarrow=False, yshift=-17 if v >= 0 else 17,
                                   bgcolor="rgba(255,255,255,0.88)", borderpad=1, font=dict(size=12, color="black"))
    fig.add_hline(y=0, line_width=1, line_color="black")
    lo, hi = min([0, *(-datos["importaciones"].dropna())]), max([0, *datos["exportaciones"].dropna()])
    aire = (hi - lo) * 0.09
    fig.update_layout(template="plotly_white", barmode="overlay", bargap=0.25, height=430, showlegend=True,
                      margin=dict(l=10, r=20, t=30, b=10), legend=LEYENDA_ARRIBA,
                      xaxis=dict(type="category", title=None, categoryorder="array", categoryarray=x),
                      yaxis=dict(title="Millones de dólares", rangemode="tozero", tickformat=",",
                                 range=[lo - aire * (lo < 0), hi + aire * (hi > 0)]))
    return fig


def seccion_comercio(codigo: str, key: str) -> None:
    anc = resolver_comercio(codigo)
    r_ = ubicar(RUTA_COMERCIO)
    res, prod = comercio_de(str(r_), r_.stat().st_mtime, anc)
    etq = f"{anc} · {TITULOS.get(anc, anc)}"
    if anc != codigo:
        st.markdown(badge("Aproximado", "Aproximado") + f"<span style='margin-left:8px;'>{html.escape(codigo)} no tiene "
                    f"bienes en la correlación; se muestra <b>{html.escape(etq)}</b></span>", unsafe_allow_html=True)
    else:
        st.markdown(f"**{etq}**")
    anios = sorted(int(a) for a in res.index.get_level_values("anio").unique())
    completos = [a for a in anios if a not in PARCIAL]
    if not completos:
        st.info("Solo hay comercio en el año en curso, que aún está incompleto.")
        return
    tabla = {f: res.loc[f].reindex(anios) if f in res.index.get_level_values("flujo") else
             pd.DataFrame(index=anios, columns=res.columns) for f in FLUJOS_COMERCIO}
    ok = {f: t["confiable"].eq(True) for f, t in tabla.items()}
    vis = {f: pd.to_numeric(t["visible"]) for f, t in tabla.items()}

    c_anio, c_n, _ = st.columns([1, 1, 3])
    anio = c_anio.selectbox("Año", completos[::-1], key=f"anio_{key}")
    previos = [a for a in completos if a < anio]
    n = 0
    if previos:
        tope = anio - previos[0]
        k_n = f"tmac_{key}"
        if st.session_state.get(k_n, 1) > tope:  # al elegir un año anterior quedan menos años hacia atrás
            st.session_state[k_n] = tope
        n = int(c_n.number_input("Años para la TMAC", 1, tope, key=k_n, **({} if k_n in st.session_state else
                                                                           {"value": min(2, tope)})))

    movido = reclasificado(str(r_), r_.stat().st_mtime, anc)

    def comparables(f: str, a: int, b: int) -> bool:
        """¿Hay información suficiente en ambos años y ningún cambio de tarifa entre ellos movió demasiado comercio?"""
        return bool(ok[f][a] and ok[f][b] and vis[f][a] > 0) and all(
            movido.get((f, c), 1) <= MAX_RECLASIFICADO for c in CAMBIOS_TARIFA if a < c <= b)

    # Tarjetas: monto, variación anual y TMAC de cada flujo, y saldo
    ambos = {f: vis[f][anio] for f in FLUJOS_COMERCIO}
    cols = fila_tarjetas(5, key)
    for i, (f, (nombre, _c)) in enumerate(FLUJOS_COMERCIO.items()):
        v, delta = ambos[f], None if ok[f][anio] else "monto parcial"
        if anio - 1 in previos and comparables(f, anio - 1, anio):
            delta = f"{pct((v / vis[f][anio - 1] - 1) * 100)} anual"
        cols[i].metric(f"{nombre} {anio} (mdd)", fmt(v / 1e6), delta,
                       **({} if ok[f][anio] else {"delta_color": "off", "delta_arrow": "off"}))
        t = tmac(vis[f][anio - n], v, n) if n and comparables(f, anio - n, anio) else np.nan
        cols[3 + i].metric(f"TMAC {nombre.lower()}", pct(t, 2) if pd.notna(t) else "N/D",
                           help=f"Tasa compuesta: (valor final / valor inicial)^(1/{n}) − 1, {anio - n}–{anio}. N/D si "
                           "alguno de los dos años es parcial o si un cambio de tarifa entre ellos movió más de "
                           f"{MAX_RECLASIFICADO:.0%} del comercio de la actividad."
                           if n else "Se necesita un año anterior.")

    def margen_en(a: int) -> float:
        return sum(tabla[f].at[a, c] for f in FLUJOS_COMERCIO for c in ("oculto", "dudoso"))

    def saldo_en(a: int) -> float:
        """Exportaciones − importaciones; NaN si falta información o si lo oculto podría cambiar hasta el signo."""
        s = vis["exportaciones"][a] - vis["importaciones"][a]
        return s if all(ok[f][a] for f in FLUJOS_COMERCIO) and abs(s) > margen_en(a) else np.nan

    margen, saldo = margen_en(anio), saldo_en(anio)
    cols[2].metric(f"Saldo {anio} (mdd)", fmt(saldo / 1e6) if pd.notna(saldo) else "N/D",
                   help="Exportaciones − importaciones. No se muestra si algún flujo no tiene información suficiente o si "
                        f"el saldo es menor que lo reservado o sin asignar (aprox. {fmt(margen / 1e6)} mdd).")
    malos = {f: [a for a in completos if not ok[f][a] and pd.notna(tabla[f].at[a, "productos"])] for f in FLUJOS_COMERCIO}
    hay_malos = any(malos.values())
    reservado = {f: [a for a in malos[f] if not vis[f][a] > MIN_VISIBLE * (vis[f][a] + tabla[f].at[a, "oculto"])]
                 for f in FLUJOS_COMERCIO}
    lista = {k: "; ".join(f"{FLUJOS_COMERCIO[f][0].lower()} {', '.join(map(str, a))}" for f, a in d_.items() if a)
             for k, d_ in {"parcial": {f: [a for a in malos[f] if a not in reservado[f]] for f in malos},
                           "reservado": reservado}.items()}
    movidos = [f"{FLUJOS_COMERCIO[f][0].lower()} en {c} ({v:.0%})" for (f, c), v in movido.items()
               if v > MAX_RECLASIFICADO and completos[0] < c <= completos[-1]]
    fig = fig_balanza(vis, ok, {a: vis["exportaciones"][a] - vis["importaciones"][a]
                                if not any(a in r for r in reservado.values()) else np.nan for a in completos},
                      completos, reservado)
    aviso = (f" Montos parciales: {lista['parcial']}." if lista["parcial"] else "") + (
        f" Reservado: {lista['reservado']}." if lista["reservado"] else "") + (
        f" Cambio de códigos: {'; '.join(movidos)}." if movidos else "")
    if fig.data:
        st.markdown("**Exportaciones, importaciones y balanza comercial** (millones de dólares)")
        st.plotly_chart(estilo_ejes(fig), width="stretch", key=f"serie_{key}", config=CONFIG_ES)
        if hay_malos:
            st.caption(f"**Tono claro = monto parcial**: Banxico reserva montos (NA) o hay productos que no se pueden "
                       f"asignar a una sola actividad, y eso pesa más de {MAX_INCIERTO:.0%} o no se puede estimar. El monto "
                       "real es mayor, la balanza de esos años también es parcial y no se calculan tasas con ellos."
                       + (" «Reservado» = casi todo el monto está oculto." if lista["reservado"] else ""))
        if movidos:
            st.caption(f"**Cambio de códigos**: {'; '.join(movidos)}. Entre paréntesis, la parte del comercio de la "
                       "actividad que entró o salió al cambiar la tarifa; un salto en ese año puede deberse a eso.")
        registrar("Comercio exterior · Balanza comercial", f"Comercio exterior (millones de dólares), "
                  f"{completos[0]}-{completos[-1]}. {etq}", FUENTE_COMERCIO + aviso, fig)
    else:
        st.info("Todos los montos de esta actividad están reservados.")

    with st.expander("Tabla y calidad del dato por año", expanded=False):
        filas = []
        for f, (nombre, _c) in FLUJOS_COMERCIO.items():
            for a in anios:
                t = tabla[f].loc[a]
                if pd.isna(t["productos"]):
                    continue
                filas.append({"Flujo": nombre, "Año": f"{a} ({PARCIAL[a][0]})" if a in PARCIAL else str(a),
                              "Monto visible (mdd)": t["visible"] / 1e6 if pd.notna(t["visible"]) else None,
                              "Productos": int(t["productos"]), "Con monto reservado": int(t["reservados"]),
                              "Reservado estimado (mdd)": t["oculto"] / 1e6, "Reservados sin estimar": int(t["sin_ref"]),
                              "Sin asignar a una actividad (mdd)": t["dudoso"] / 1e6,
                              "Suficiente": "Sí" if t["confiable"] else "No"})
        mdd = st.column_config.NumberColumn(format="%,.1f")
        st.dataframe(pd.DataFrame(filas), hide_index=True, width="stretch", column_config={
            c: mdd for c in ("Monto visible (mdd)", "Reservado estimado (mdd)", "Sin asignar a una actividad (mdd)")})
        st.caption("Reservado estimado = promedio de los años completos en que ese producto sí es visible; es una "
                   "aproximación y no se suma al monto. Sin asignar = productos cuyo código corresponde a esta y a otras "
                   "actividades; tampoco se suman.")

    st.markdown(f"**Principales productos en {anio}**")
    for col, (f, (nombre, color)) in zip(st.columns(2), FLUJOS_COMERCIO.items()):
        p = prod[(prod["flujo"] == f) & (prod["anio"] == anio) & (prod["valor"] > 0)].nlargest(10, "valor").iloc[::-1]
        with col:
            st.markdown(f"{nombre}")
            if p.empty:
                st.info("Sin montos visibles.")
                continue
            etiquetas = [nombre_producto(x, anc) for _, x in p.iterrows()]
            v = p["valor"] / 1e6
            fig = fig_barras_h(etiquetas, v, [color] * len(p), [fmt(x) for x in v],
                               "%{customdata}<br>%{x:,.1f} mdd<extra></extra>",
                               [html.escape(corto(x, 120)) for x in p["descripcion"]], "Millones de dólares", [0, v.max() * 1.25])
            st.plotly_chart(estilo_ejes(fig), width="stretch", key=f"top_{f}_{key}", config=CONFIG_ES)
            registrar(f"Comercio exterior · Productos {'exportados' if f == 'exportaciones' else 'importados'}",
                      f"Principales productos de {'exportación' if f == 'exportaciones' else 'importación'}, {anio}. {etq}",
                      FUENTE_COMERCIO, fig)
    st.caption("Fuente: Banco de México, Cubo de Información de Comercio Exterior (cifras anuales del valor en dólares, "
               "preliminares), agrupadas por actividad con la tabla de correlación TIGIE–SCIAN 2026 del INEGI y, para los códigos que ya no existen, con las de 2018 a 2022. Es el "
               "comercio de los **bienes que produce** la actividad, sin importar qué empresa los exporta o importa. "
               "Los productos con monto reservado no aparecen en la lista. Quedan fuera los capítulos 98 y 99 "
               "(operaciones especiales).")


# --------------------------------------------------------------------------------------
# Pestaña «Comercio internacional» (Trade Map o Banxico): suma de los códigos que se elijan, sin depender del selector SCIAN
# --------------------------------------------------------------------------------------
RAMAS_INICIALES = ["3113", "3114", "3119"]
DESDE_INTERNACIONAL = 2022  # primer año que se muestra al abrir
COLOR_INTERNACIONAL = {"exportaciones": "#487B78", "importaciones": "#B3E4D6", "saldo": "#D4C19C"}
TRADE_MAP, CUBO = "Trade Map", "Cubo de Banxico"
# El nombre de la fuente hace las veces del código SCIAN en la lista de la presentación y en el título de la lámina
FUENTES_INTERNACIONAL = {
    TRADE_MAP: "ITC, Trade Map (México con el mundo, 6 dígitos); INEGI, correlación TIGIE–SCIAN. Las subpartidas que "
               "comparten varias ramas se reparten con el peso de cada rama en Banco de México.",
    CUBO: FUENTE_COMERCIO,
}
MIN_COBERTURA = 0.5  # se avisa si Trade Map trae menos de la mitad de lo que Banxico reporta para la rama


@st.cache_data(show_spinner="Leyendo Trade Map…")
def cargar_trademap(ruta: str, mtime: float) -> pd.DataFrame:  # noqa: ARG001
    return pd.read_csv(ruta, dtype={"rama": str}, encoding="utf-8-sig")


def internacional_cubo(codigos: list[str]) -> pd.DataFrame:
    """Mismas cifras que la sección «Comercio exterior» de la ficha, por código; sin el año en curso, que está incompleto."""
    r_ = ubicar(RUTA_COMERCIO)
    partes = [comercio_de(str(r_), r_.stat().st_mtime, c)[0].reset_index().assign(codigo=c) for c in codigos]
    d = pd.concat(partes).rename(columns={"visible": "valor"})
    return d[~d["anio"].isin(PARCIAL)]


def nombres_ramas(ramas: list[str]) -> str:
    """«A (3113), B (3114) y C (3119)»; con más de cuatro, solo los códigos."""
    if len(ramas) > 4:
        return f"{len(ramas)} actividades: {', '.join(ramas)}"
    n = [f"{TITULOS.get(r, r)} ({r})" for r in ramas]
    return n[0] if len(n) == 1 else f"{', '.join(n[:-1])} y {n[-1]}"


def spec_internacional(t: pd.DataFrame, dec: int) -> dict:
    """Datos y acomodo de rótulos, comunes a la pantalla y a la presentación. `t`: año × flujo, ya en la unidad final."""
    e, m = t["exportaciones"], t["importaciones"]
    s = e - m
    amplitud = float(e.max() + m.max()) or 1
    lado, claro = [], []
    # El valor va dentro de la barra, en su extremo; si no cabe, afuera
    cabe = {f: [bool(v > amplitud * 0.09) for v in t[f]] for f in ("exportaciones", "importaciones")}
    for i, (v, exp_, imp) in enumerate(zip(s, e, m)):
        # El rótulo del saldo se aleja del cero, salvo que ahí choque con el valor de la barra; si el saldo casi llega
        # al extremo de la barra, el valor de la barra sale para dejarle el lugar
        signo, tope, f = (1, exp_, "exportaciones") if v >= 0 else (-1, imp, "importaciones")
        lado.append(signo if tope - abs(v) > amplitud * 0.15 else -signo)
        if tope - abs(v) < amplitud * 0.09:
            cabe[f][i] = False
        claro.append(bool(0 < v + lado[-1] * amplitud * 0.05 < exp_))  # cae sobre la barra oscura: letra blanca
    datos = {"exportaciones": e, "importaciones": m, "saldo": s}
    return {"tipo": "balanza", "x": [str(a) for a in t.index], "dec": dec, "colores": dict(COLOR_INTERNACIONAL),
            **{f: [float(v) for v in y] for f, y in datos.items()},
            "textos": {f: [fmt(v, dec) for v in y] for f, y in datos.items()},
            "cabe": cabe, "lado": lado, "claro": claro}


def fig_internacional(t: pd.DataFrame, dec: int) -> go.Figure:
    """Exportaciones hacia arriba, importaciones hacia abajo y saldo como línea. `t`: año × flujo, ya en la unidad final."""
    g = spec_internacional(t, dec)
    x, e, m, s = g["x"], t["exportaciones"], t["importaciones"], g["saldo"]
    amplitud = (e.max() + m.max()) or 1
    fig = go.Figure()
    for f, nombre, signo, tinta in (("exportaciones", "Exportaciones", 1, "white"), ("importaciones", "Importaciones", -1, "black")):
        fig.add_trace(go.Bar(x=x, y=(signo * t[f]).values, name=nombre, marker_color=COLOR_INTERNACIONAL[f], width=0.62,
                             customdata=g["textos"][f], hovertemplate="%{x}: %{customdata}<extra>" + nombre + "</extra>"))
        for i, (v, cabe) in enumerate(zip(t[f], g["cabe"][f])):
            fig.add_annotation(x=i, y=signo * v, text=g["textos"][f][i], showarrow=False, yshift=signo * (-14 if cabe else 11),
                               font=dict(size=13, color=tinta if cabe else "black"))
    fig.add_trace(go.Scatter(x=x, y=s, name="Saldo comercial", mode="lines+markers", customdata=g["textos"]["saldo"],
                             line=dict(color=COLOR_INTERNACIONAL["saldo"], width=2), marker=dict(size=9),
                             hovertemplate="%{x}: %{customdata}<extra>Saldo comercial</extra>"))
    for i, v in enumerate(s):
        fig.add_annotation(x=i, y=v, text=g["textos"]["saldo"][i], showarrow=False, yshift=g["lado"][i] * 15,
                           font=dict(size=13, color="white" if g["claro"][i] else "#404040"))
    for i in range(len(x) + 1):  # marcas entre años sobre la línea del cero
        fig.add_shape(type="line", x0=i - 0.5, x1=i - 0.5, y0=-amplitud * 0.012, y1=amplitud * 0.012,
                      line=dict(color="black", width=1))
    fig.add_shape(type="line", x0=-0.5, x1=len(x) - 0.5, y0=0, y1=0, line=dict(color="black", width=1))
    fig.update_layout(template="plotly_white", barmode="overlay", height=430, showlegend=True,
                      margin=dict(l=10, r=10, t=10, b=10),
                      legend=dict(orientation="h", yanchor="top", y=-0.1, x=0.5, xanchor="center", font=dict(color="black")),
                      xaxis=dict(type="category", showgrid=False, tickfont=dict(size=13, color="black"),
                                 range=[-0.5, len(x) - 0.5]),
                      yaxis=dict(visible=False, range=[-m.max() - amplitud * 0.08, e.max() + amplitud * 0.08]))
    return fig


@st.cache_data(show_spinner=False)
def codigos_comercio(ruta_cubo: str | None, mtime_cubo: float, ruta_tm: str | None, mtime_tm: float) -> list[str]:
    """Códigos SCIAN de cualquier nivel que producen bienes con comercio en alguna de las dos fuentes."""
    s: set[str] = set()
    if ruta_cubo:
        for c in cargar_comercio(ruta_cubo, mtime_cubo)[0]["clases"].unique():
            if c:  # un producto con varias clases posibles solo cuenta en los niveles que todas comparten
                s |= set.intersection(*(set(get_ancestros(k)) for k in c.split(";")))
    if ruta_tm:
        for r in cargar_trademap(ruta_tm, mtime_tm)["rama"].unique():
            s |= set(get_ancestros(r))
    return sorted(s, key=lambda c: (c.replace("-", ""), len(c)))


def selector_comercio(key: str, defecto: list[str]) -> list[str]:
    rutas = [ubicar(r) for r in (RUTA_COMERCIO, RUTA_TRADEMAP)]
    disponibles = codigos_comercio(*(x for r in rutas for x in ((str(r), r.stat().st_mtime) if r else (None, 0.0))))
    return st.multiselect(
        "Códigos SCIAN que quieres ver y sumar", disponibles, default=[r for r in defecto if r in disponibles], key=key, select_all=False,
        format_func=lambda c: f"{c} — {TITULOS.get(c, c)}", placeholder="Escribe un código o un nombre",
        help="Puedes mezclar sectores, subsectores, ramas, subramas y clases. Es independiente de la actividad SCIAN de la barra "
             "lateral. Solo aparecen las actividades que producen bienes con comercio.")


def datos_por_codigo(fuente: str, codigos: list[str]) -> tuple[pd.DataFrame | None, list[str]]:
    """(montos por código, flujo y año; códigos sin dato en la fuente). Avisa en pantalla de los que faltan."""
    if not codigos:
        return None, []
    if fuente == CUBO:
        d = internacional_cubo(codigos)
    else:
        r = ubicar(RUTA_TRADEMAP)
        t = cargar_trademap(str(r), r.stat().st_mtime)
        partes = [t[t["rama"].str.startswith(prefijos(c))].groupby(["flujo", "anio"], as_index=False)[
            ["valor", "repartido", "banxico"]].sum().assign(codigo=c) for c in codigos]
        d = pd.concat(partes)
    faltan = [c for c in codigos if c not in set(d["codigo"])]
    if faltan:
        st.warning(f"Sin dato en {fuente}: {', '.join(faltan)}." + (
            " Trade Map llega hasta rama (4 dígitos); para subramas y clases usa el Cubo de Banxico."
            if fuente == TRADE_MAP and any(len(c) > 4 and "-" not in c for c in faltan) else ""))
    return (d if len(d) else None), faltan


def sin_traslape(codigos: list[str]) -> list[str]:
    """Quita los códigos contenidos en otro de la lista, para no contar dos veces el mismo comercio en la suma."""
    return [c for c in codigos if not any(a in codigos for a in get_ancestros(c)[1:])]


def avisar_traslape(codigos: list[str], sumables: list[str]) -> None:
    dentro = [f"{c} (parte de {next(a for a in get_ancestros(c)[1:] if a in codigos)})" for c in codigos if c not in sumables]
    if dentro:
        st.info(f"Para no contar dos veces el mismo comercio, la suma no agrega: {', '.join(dentro)}. "
                f"Se suman {', '.join(sumables)}.")


def flujos_por_anio(x: pd.DataFrame, rango: list[int]) -> pd.DataFrame:
    return x.pivot_table(index="anio", columns="flujo", values="valor", aggfunc="sum").reindex(
        index=rango, columns=["exportaciones", "importaciones"]).fillna(0)


def aviso_comercio(v: pd.DataFrame, fuente: str) -> str:
    """Montos que se quedan cortos en los códigos y años mostrados; vacío si no hay."""
    if fuente == CUBO:
        bajos = v[~v["confiable"]].sort_values(["codigo", "flujo", "anio"])
        lista = "; ".join(f"{r}, {f} de {', '.join(str(a) for a in x['anio'])}" for (r, f), x in bajos.groupby(["codigo", "flujo"]))
        return (f"Montos parciales: {lista}. En esos años, lo que Banxico reserva o no se puede asignar a un solo código "
                f"pesa más de {MAX_INCIERTO:.0%} o no se puede estimar, así que el monto real es mayor.") if lista else ""
    bajos = v[(v["banxico"] >= 2e7) & (v["valor"] < MIN_COBERTURA * v["banxico"])].sort_values(["codigo", "flujo", "anio"])
    lista = "; ".join(f"{b.codigo}, {b.flujo} de {b.anio} ({b.valor / b.banxico:.0%})" for b in bajos.itertuples())
    return (f"Trade Map trae menos de la mitad de lo que reporta Banxico en: {lista}. Entre paréntesis, qué parte "
            "trae. Un salto en esos años puede deberse a la fuente y no al comercio.") if lista else ""


def pie_comercio(v: pd.DataFrame, fuente: str) -> str:
    """Fuente al pie de la lámina, con los montos parciales de los códigos que muestra."""
    aviso = aviso_comercio(v, fuente)
    if len(aviso) > 420:
        aviso = f"Hay montos parciales en {', '.join(dict.fromkeys(v.loc[~v['confiable'], 'codigo'])) if fuente == CUBO else 'varios códigos'}: el monto real es mayor."
    return f"{FUENTES_INTERNACIONAL[fuente]} {aviso}".strip()


def unidad_comercio(maximo: float) -> tuple[float, str, int]:
    return (1e9, "miles de millones de dólares", 2) if maximo >= 1e8 else (1e6, "millones de dólares", 1)


def item_comercio(t: pd.DataFrame, v: pd.DataFrame, fuente: str, codigos: list[str], titulo: str) -> dict:
    """Balanza (exportaciones, importaciones y saldo) lista para la presentación. `t`: año × flujo, en dólares."""
    escala, unidad, dec = unidad_comercio(t.to_numpy().max())
    anios = f"{t.index[0]}–{t.index[-1]}" if len(t) > 1 else str(t.index[0])
    return {"codigo": fuente, "clave": f"{', '.join(codigos)} · {anios}", "nombre": "Comercio exterior",
            "titulo": f"{titulo} ({unidad}), {anios}", "fuente": pie_comercio(v[v["codigo"].isin(codigos)], fuente),
            "spec": spec_internacional(t / escala, dec)}


def tabla_comercio(v: pd.DataFrame, codigos: list[str], sumables: list[str], anio: int) -> pd.DataFrame:
    """Exportaciones, importaciones y saldo por código en un año, en dólares, con el renglón «Suma» al final."""
    t = v[v["anio"] == anio].pivot_table(index="codigo", columns="flujo", values="valor", aggfunc="sum").reindex(
        index=codigos, columns=["exportaciones", "importaciones"]).fillna(0)
    if len(codigos) > 1:
        t.loc["Suma"] = t.loc[sumables].sum()
    t["saldo"] = t["exportaciones"] - t["importaciones"]
    return t


def graficas_comercio(v: pd.DataFrame, fuente: str, codigos: list[str], sumables: list[str], rango: list[int],
                      vistas: list[str]) -> list[dict]:
    salida = []
    pie = pie_comercio(v, fuente)
    anios = f"{rango[0]}–{rango[-1]}" if len(rango) > 1 else str(rango[0])
    por_codigo = {c: flujos_por_anio(v[v["codigo"] == c], rango) for c in codigos}
    if "Suma de los códigos" in vistas:
        salida.append(item_comercio(sum(por_codigo[c] for c in sumables), v, fuente, sumables,
                                    f"Comercio exterior de {nombres_ramas(sumables)}"))
    if "Una gráfica por código" in vistas:
        salida += [item_comercio(por_codigo[c], v, fuente, [c], nombres_ramas([c])) for c in codigos]
    if "Tabla por código y suma" in vistas:
        t = tabla_comercio(v, codigos, sumables, rango[-1]) / 1e6
        filas = [[c if c == "Suma" else etq_codigo(c)] + [fmt(x, 1) for x in f] for c, f in zip(t.index, t.to_numpy())]
        fuera = [c for c in codigos if c not in sumables]
        nota = f" La suma no agrega {', '.join(fuera)}, que ya están incluidos en otro código." if fuera else ""
        salida.append(ficha_comparativa("Tabla de comercio", f"Exportaciones, importaciones y saldo por actividad, {rango[-1]}",
                                        pie_comercio(v[v["anio"] == rango[-1]], fuente) + nota,
                                        {"tipo": "tabla", "columnas": ["Millones de dólares", "Exportaciones", "Importaciones", "Saldo"],
                                         "filas": filas, "total": True}, "Comercio exterior"))
    for vista, f in (("Exportaciones por código", "exportaciones"), ("Importaciones por código", "importaciones"),
                     ("Saldo por código", "saldo")):
        if vista not in vistas:
            continue
        cs = codigos[:len(PALETA)]
        t = pd.DataFrame({c: por_codigo[c]["exportaciones"] - por_codigo[c]["importaciones"] if f == "saldo" else por_codigo[c][f]
                          for c in cs})
        escala, unidad, dec = unidad_comercio(t.abs().to_numpy().max())
        rotulo = "Saldo comercial" if f == "saldo" else f.capitalize()
        corte = f" Se muestran los primeros {len(PALETA)} códigos." if len(codigos) > len(PALETA) else ""
        salida.append(ficha_comparativa(vista, f"{rotulo} por actividad ({unidad}), {anios}", pie + corte, spec_lineas(
            t / escala, [str(a) for a in rango], {c: PALETA[i] for i, c in enumerate(cs)}, unidad.capitalize(), dec,
            0.0 if f == "saldo" else None, True), "Comercio exterior"))
    return salida


def grafica_internacional(t: pd.DataFrame, v: pd.DataFrame, fuente: str, codigos: list[str], titulo: str, key: str) -> dict:
    """Dibuja la gráfica con su botón para la presentación y devuelve su ficha. `t`: año × flujo, en dólares."""
    escala, unidad, dec = unidad_comercio(t.to_numpy().max())
    st.markdown(f"<div style='text-align:center;font-weight:600;line-height:1.35;'>{html.escape(titulo)}<br>"
                f"<span style='font-weight:400;font-size:0.9em;'>({unidad})</span></div>", unsafe_allow_html=True)
    st.plotly_chart(fig_internacional(t / escala, dec), width="stretch", key=key, config=CONFIG_ES)
    g = item_comercio(t, v, fuente, codigos, titulo)
    if leer_figura is not None:  # sin python-pptx o reportlab no hay presentación
        puesta = any((o["codigo"], o["clave"]) == (g["codigo"], g["clave"]) for x in laminas_pres() for o in x["graficas"])
        with st.container(horizontal=True, horizontal_alignment="center"):
            if puesta:
                st.button("Quitar de la presentación", key=f"pres_{key}", icon=":material/check:", on_click=quitar_grafica,
                          args=(g["codigo"], g["clave"]))
            else:
                st.button("Agregar a la presentación", key=f"pres_{key}", icon=":material/add:",
                          on_click=poner_internacional, args=([g],))
    return g


def nota_cubo() -> None:
    with st.expander("Cómo se relacionan el SCIAN y el Cubo de Banxico", expanded=True, icon=":material/info:"):
        st.markdown(
            "El Cubo de Comercio Exterior del Banco de México no usa el SCIAN: clasifica **productos** con la tarifa mexicana "
            "(TIGIE), a 8 o 10 dígitos. El SCIAN clasifica **actividades**. La tabla de correlación TIGIE–SCIAN del INEGI "
            "asigna una clase SCIAN a cada uno de esos productos, así que los dos se unen **código por código**, sin repartir "
            "montos entre ramas.\n\n"
            "1. **Del producto a la rama.** El código TIGIE 1704.90.99.00 (dulces) tiene la clase 311340, que es de la rama "
            "**3113**. Sus exportaciones de 2025, 1,232 millones de dólares, se suman a esa rama.\n"
            "2. **Productos parecidos de ramas distintas** se separan con su propio código. En coliflor y brócoli, los "
            "cortados (0704.10.03.01) van a la 3119 y los demás (0704.10.03.99) a la 1112.\n"
            "3. **Códigos que ya no existen:** se buscan en las tablas del INEGI de 2018 a 2022 y su clase se actualiza al "
            "SCIAN 2023. Si un código puede ser de varias ramas, no se suma a ninguna.\n"
            "4. **Suma.** El monto de una rama es la suma de sus productos, y la gráfica agregada suma las ramas elegidas.\n\n"
            "Quedan fuera los montos que Banxico reserva y los capítulos 98 y 99 (operaciones especiales).")


def nota_trademap() -> None:
    with st.expander("Cómo se obtienen las exportaciones e importaciones de una actividad SCIAN en Trade Map", expanded=True,
                     icon=":material/info:"):
        st.markdown(
            "En Trade Map no se puede buscar una actividad SCIAN, porque ahí el comercio está clasificado por **producto** "
            "(Sistema Armonizado, 6 dígitos). Por eso primero se identifica qué productos corresponden a la actividad y "
            "después se suma lo que México exporta e importa de ellos. Ejemplo con la rama **3113**, Elaboración de azúcares, "
            "chocolates, dulces y similares:\n\n"
            "1. **De la actividad a sus productos.** La tabla de correlación TIGIE–SCIAN del INEGI dice qué productos de la tarifa "
            "mexicana (TIGIE) corresponden a cada clase SCIAN. A la 3113 le tocan 36, como los dulces, 1704.90.99.00.\n"
            "2. **Del producto a su código en Trade Map.** Los primeros 6 dígitos de la TIGIE son el código del producto en Trade "
            "Map: 1704.90.99.00 se busca como **1704.90**. Los 36 productos de la 3113 quedan en 25 códigos.\n"
            "3. **Del código a su comercio.** De cada código se toma lo que México exporta al mundo e importa de él.\n"
            "4. **Suma.** El total de la actividad es la suma de sus códigos.\n\n"
            "| Clase SCIAN | Código en Trade Map | Exportaciones 2025 (mdd) | Importaciones 2025 (mdd) |\n"
            "|---|---|--:|--:|\n"
            "| 311340 | 1704.10 Chicles | 81 | 11 |\n"
            "| 311340 | 1704.90 Dulces y confitería sin cacao | 1,212 | 213 |\n"
            "| 311350 | 1806.90 Los demás chocolates y preparaciones con cacao | 467 | 232 |\n"
            "| | Los otros 22 códigos | 688 | 495 |\n"
            "| | **Total de la rama 3113** | **2,448** | **951** |\n\n"
            "**Cuando un código es de varias actividades** (4% de los códigos), su monto se reparte entre ellas y es una "
            "**estimación**. Por ejemplo, 0704.10 (coliflor y brócoli) incluye el producto fresco, de la 1112, y el cortado, de la "
            "3119. Trade Map no los separa, así que se usa la proporción que tienen en los datos de Banxico.\n\n"
            "**Queda fuera** lo que Trade Map publica sin especificar el producto (código 999999): en 2025, 11% de las "
            "exportaciones y 13% de las importaciones de México.")


def seccion_internacional() -> None:
    titulo_pildora("Comercio internacional")
    fuente = st.segmented_control("Fuente", list(FUENTES_INTERNACIONAL), default=TRADE_MAP, required=True, key="int_fuente",
                                  help="Las dos fuentes no dan el mismo monto: cambian el detalle de los productos y lo que "
                                       "cada una reserva o publica sin especificar. Evita mezclarlas en una comparación.")
    (nota_cubo if fuente == CUBO else nota_trademap)()
    rutas = {TRADE_MAP: ubicar(RUTA_TRADEMAP), CUBO: ubicar(RUTA_COMERCIO)}
    ruta = rutas[fuente]
    if ruta is None:
        falta, script = (RUTA_COMERCIO, "comercio_exterior") if fuente == CUBO else (RUTA_TRADEMAP, "trademap")
        st.info(f"No se encontró `{falta.as_posix()}`. Genera el archivo con `python scripts/{script}.py`.")
        return
    codigos = selector_comercio("int_ramas", RAMAS_INICIALES)
    if not codigos:
        st.info("Elige al menos un código.")
        return
    d, _ = datos_por_codigo(fuente, codigos)
    if d is None:
        st.info("Esta fuente no tiene comercio para los códigos elegidos.")
        return
    codigos = [c for c in codigos if c in set(d["codigo"])]
    sumables = sin_traslape(codigos)
    avisar_traslape(codigos, sumables)
    anios = sorted(int(a) for a in d["anio"].unique())
    if len(anios) > 1:
        inicio, fin = st.columns([1, 2])[0].select_slider(
            "Años", anios, value=(min(max(DESDE_INTERNACIONAL, anios[0]), anios[-1]), anios[-1]), key="int_anios")
    else:
        inicio = fin = anios[0]
    rango = list(range(inicio, fin + 1))
    v = d[d["anio"].isin(rango)]
    suma = v[v["codigo"].isin(sumables)]

    graficas = [grafica_internacional(flujos_por_anio(suma, rango), v, fuente, sumables,
                                      f"Comercio exterior de {nombres_ramas(sumables)}", "int_total")]
    if len(codigos) > 1:
        st.markdown("**Por código**")
        for i in range(0, len(codigos), 2):
            for col, c in zip(st.columns(2), codigos[i:i + 2]):
                with col:
                    graficas.append(grafica_internacional(flujos_por_anio(v[v["codigo"] == c], rango), v, fuente, [c],
                                                          nombres_ramas([c]), f"int_{c}"))
        if leer_figura is not None:
            st.button(f"Agregar las {len(graficas)} gráficas a la presentación", key="pres_int_todas", icon=":material/playlist_add:",
                      on_click=poner_internacional, args=(graficas,))

    aviso = aviso_comercio(v, fuente)
    if aviso:
        st.warning(aviso)

    with st.expander("Tabla de datos", expanded=len(codigos) > 1):
        filas = []
        for nombre, x in [("Suma", suma)] * (len(codigos) > 1) + [(etq_codigo(c), v[v["codigo"] == c]) for c in codigos]:
            t = flujos_por_anio(x, rango) / 1e6
            t["saldo"] = t["exportaciones"] - t["importaciones"]
            for f, rotulo in (("exportaciones", "Exportaciones"), ("importaciones", "Importaciones"), ("saldo", "Saldo comercial")):
                filas.append({"Actividad": nombre, "Concepto": rotulo} | {str(a): t.at[a, f] for a in rango})
        st.dataframe(pd.DataFrame(filas), hide_index=True, width="stretch",
                     column_config={str(a): st.column_config.NumberColumn(format="%,.1f") for a in rango})
        st.caption("Millones de dólares.")
    if fuente == CUBO:
        st.caption("Fuente: Banco de México, Cubo de Información de Comercio Exterior (cifras anuales del valor en dólares, "
                   "preliminares); INEGI, correlación TIGIE–SCIAN. Son las mismas cifras de la sección «Comercio exterior» de "
                   "la ficha. No incluye los montos que Banxico reserva ni el año en curso, que está incompleto.")
        return
    total = v["valor"].sum()
    st.caption("Fuente: ITC, Trade Map (México con el mundo, productos a 6 dígitos); INEGI, correlación TIGIE–SCIAN. Las "
               "subpartidas que comparten varias ramas se reparten según el peso de cada rama en Banxico: es una estimación y "
               f"representa {v['repartido'].sum() / total if total else 0:.0%} del monto mostrado. No incluye lo que Trade Map "
               "publica sin especificar el producto (código 999999), así que los montos pueden ser menores que los de Banxico.")


# --------------------------------------------------------------------------------------
# Pestaña «Presentación»: lámina de la actividad elegida (el dibujo está en scripts/lamina.py)
# --------------------------------------------------------------------------------------
ANIOS_TMAC_LAMINA = 3
TAMANOS_GRANDES = ["101 a 250 personas", "251 y más personas"]  # «grande» en la lámina = más de 100 personas
TAMANOS_LAMINA = {"Micro": TAMANOS[:2], "PyME": TAMANOS[2:5], "Grande": TAMANOS_GRANDES}

# Fuentes en personas cuya TMAC se toma del índice que publica el INEGI
INDICE_PUBLICADO = {"EMIM · Personal ocupado": "EMIM · Índice de personal ocupado"}
# (fuente, nombre en la lámina, cómo se anualiza, unidad)
ENCUESTAS_LAMINA = [
    ("EMIM · Valor de producción", "Valor de producción", "sum", "miles"),
    ("EMIM · Personal ocupado", "Personal ocupado total", "mean", "personas"),
    ("EMEC · Ingresos por suministro de bienes y servicios", "Ingresos por suministro de bienes y servicios", "mean", "indice"),
    ("EMEC · Personal ocupado", "Personal ocupado total", "mean", "indice"),
    ("EMS · Ingresos por suministro de bienes y servicios", "Ingresos por suministro de bienes y servicios", "mean", "indice"),
    ("EMS · Personal ocupado", "Personal ocupado total", "mean", "indice"),
    ("ENEC · Valor de la producción de obras", "Valor de la producción de obras", "sum", "miles"),
]


@st.cache_data(show_spinner=False)
def cargar_censos_ingresos(ruta: str, mtime: float) -> pd.DataFrame:  # noqa: ARG001
    return pd.read_csv(ruta, dtype={"CODIGO": str}).set_index("CODIGO")


@st.cache_data(show_spinner=False)
def estados_lamina() -> dict | None:
    gj = cargar_geojson()
    return proyectar_estados(gj) if gj is not None else None


def anualizar(F: "Fuente", clave: str, como: str) -> pd.Series:
    """Serie anual (índice = año) solo con años completos: suma o promedio de sus meses o trimestres."""
    return anualizar_serie(F.wide[clave], como, {"A": 1, "Q": 4}.get(F.freq, 12))


def anualizar_serie(s: pd.Series, como: str, periodos: int = 12) -> pd.Series:
    s = s.dropna()
    g = s.groupby(s.index.year)
    return g.agg(como)[g.count() == periodos]


def anio_en_curso(s: pd.Series, como: str, periodos: int = 12) -> tuple[int, float, int] | None:
    """(año, valor, último mes) del año incompleto de una serie mensual o trimestral. None si no hay.

    Regla de Luis (28-dic-2026): mientras no haya dato anual se usa el promedio realizado, es decir, el de los meses o
    trimestres ya publicados. Si el indicador se suma, ese promedio se lleva a 12 meses para compararlo con años completos.
    """
    s = s.dropna()
    completos = anualizar_serie(s, como, periodos)
    if s.empty or completos.empty or periodos == 1:
        return None
    anio = int(s.index.max().year)
    act = s[s.index.year == anio]
    mes = int(s.index.max().month) if periodos == 12 else int(s.index.max().quarter) * 3
    if completos.index.max() != anio - 1 or len(act) != mes * periodos // 12:
        return None
    return anio, float(act.mean() * (periodos if como == "sum" else 1)), mes


def nota_en_curso(anio: int, mes: int, como: str) -> str:
    return f" * {anio}: promedio de ene-{MESES_ES[mes]}{' llevado a 12 meses' if como == 'sum' else ''}; cifras preliminares."


def texto_tmac(s: pd.Series, n: int = ANIOS_TMAC_LAMINA) -> str:
    """TMAC compuesta de los últimos n años (ver tmac)."""
    fin = int(s.index.max())
    t = tmac(s.get(fin - n, np.nan), s[fin], n)
    valor = "n.d." if pd.isna(t) else f"{t:.1f}%"
    return f"TMAC<sup>2</sup> {fin - n}-{fin}: {valor}{'' if valor.endswith('.') else '.'}"


def texto_monto(mdp: float) -> str:
    """Millones de pesos → «2.36 bdp», «493.2 mil mdp» o «850 mdp»."""
    if abs(mdp) >= 1e6:
        return f"{mdp / 1e6:,.2f} bdp"
    return f"{mdp / 1e3:,.1f} mil mdp" if abs(mdp) >= 1e3 else f"{mdp:,.0f} mdp"


def texto_personas(v: float) -> str:
    return f"{v / 1e6:,.2f} millones" if v >= 1e6 else f"{v / 1e3:,.1f} mil"


def participacion_censos(codigo: str, sector: str, que: str) -> float:
    """% de `codigo` en su sector según los Censos 2024 (que = "ingresos" | "po"). NaN si algo no se publica."""
    if que == "ingresos":
        r = ubicar(RUTA_CENSOS_INGRESOS)
        if r is None:
            return np.nan
        c = cargar_censos_ingresos(str(r), r.stat().st_mtime)
        if not {codigo, sector} <= set(c.index) or c.loc[[codigo, sector], "ENT_OCULTAS"].sum() > 0:
            return np.nan
        return cociente(c.at[codigo, "INGRESOS"], c.at[sector, "INGRESOS"]) * 100
    r = ubicar(RUTA_CENSOS_PO)
    if r is None:
        return np.nan
    po = cargar_censos_po(str(r), r.stat().st_mtime)
    nac = po[po["E03"] == "00"].set_index("CODIGO")["PO_INEGI"]
    return cociente(nac.get(codigo, np.nan), nac.get(sector, np.nan)) * 100


def bloque_lamina(codigo: str, sector: str) -> tuple[dict, set[str]]:
    """Indicadores que cada fuente publica para `codigo` (sin aproximar con niveles superiores) y las notas usadas."""
    indicadores, notas = [], set()

    def agregar(nombre: str, titulo: str, como: str, unidad: str, sup: str) -> bool:
        F = obtener(nombre)
        if F.resolver(codigo) != codigo:
            return False
        s = anualizar(F, codigo, como)
        if s.empty:
            return False
        s_tmac = s
        if nombre in INDICE_PUBLICADO:
            I = obtener(INDICE_PUBLICADO[nombre])
            s_tmac = anualizar(I, codigo, como) if I.resolver(codigo) == codigo else pd.Series(dtype=float)
        fin = int(s.index.max())
        detalle = [texto_tmac(s_tmac) if len(s_tmac) else "TMAC<sup>2</sup>: n.d."]
        if unidad == "indice":
            encabezado = f"{titulo}<sup>{sup}</sup>"
            if codigo != sector:
                p = participacion_censos(codigo, sector, "ingresos" if titulo.startswith("Ingresos") else "po")
                if pd.notna(p):
                    detalle.append(f"Participación: {p:.1f}% del sector {sector} (Censos 2024).")
                    notas.add("censos")
                else:
                    detalle.append("Participación: n.d.")
        else:
            v = s[fin]
            monto = {"mdp": texto_monto, "miles": lambda x: texto_monto(x / 1e3)}.get(unidad, texto_personas)(v)
            encabezado = f"{titulo}<sup>{sup}</sup>: {monto} ({fin})."
            es_total = codigo == sector
            ref = F.raiz if es_total else sector
            # En la EMIM y la ENEC la raíz es el propio sector: no hay un total nacional con el cual comparar
            if ref != codigo and ref in F.wide.columns:
                p = cociente(v, anualizar(F, ref, como).get(fin, np.nan)) * 100
                if pd.notna(p):
                    detalle.append(f"Participación: {p:.1f}% del " + ("total nacional" if es_total else f"sector {sector}")
                                   + f" ({fin}).")
        indicadores.append({"titulo": encabezado, "detalle": detalle})
        notas.add(nombre.split(" · ")[0])
        return True

    # PIB: los trimestres vienen a tasa anual, por eso el dato del año es su promedio
    agregar("PIB trimestral (precios constantes)", "PIB", "mean", "mdp", "1")
    if codigo == sector:
        agregar("Puestos de trabajo ocupados remunerados", "Puestos de trabajo remunerados, dependientes de la razón social",
                "sum", "personas", "3")
    hay_encuesta = [agregar(n, t, c, u, "4") for n, t, c, u in ENCUESTAS_LAMINA
                    if codigo != sector or u != "indice"]
    if codigo != sector and not any(hay_encuesta):  # sin encuesta, los puestos remunerados dan la ocupación
        agregar("Puestos de trabajo ocupados remunerados", "Puestos de trabajo remunerados, dependientes de la razón social",
                "sum", "personas", "3")
    return {"codigo": codigo, "nombre": TITULOS.get(codigo, codigo), "indicadores": indicadores}, notas


def caja_lamina(codigo: str) -> dict | None:
    """Recuadro con los hermanos SCIAN de la actividad. Para subrama y clase se listan las subramas de la rama."""
    anc = get_ancestros(codigo)
    if nivel_de(codigo) == "Sector":
        padre, elegido = codigo, None
    else:
        elegido = codigo[:5] if len(codigo) > 5 else codigo
        padre = anc[anc.index(elegido) + 1]
    hijos = HIJOS_NAV.get(padre, [])
    if not hijos:
        return None
    # Se quita el arranque común de los nombres («Comercio al por mayor de …») para que la lista sea legible
    palabras = [TITULOS[h].split() for h in hijos]
    comun = 0
    while len(hijos) > 1 and all(len(w) > comun + 1 and w[comun] == palabras[0][comun] for w in palabras):
        comun += 1
    comun = comun if comun >= 3 and palabras[0][comun - 1] == "de" else 0
    nombres = [" ".join(w[comun:]) for w in palabras]
    niv_p, niv_h, n = nivel_de(padre).lower(), nivel_de(hijos[0]).lower(), len(hijos)
    plural = {"subsector": "subsectores"}.get(niv_h, niv_h + "s")
    intro = f"{'La' if niv_p in ('rama', 'subrama') else 'El'} {niv_p} {padre} incluye {n} {niv_h if n == 1 else plural}"
    intro += f" de {' '.join(palabras[0][:comun]).removesuffix(' de')}:" if comun else ":"
    return {"intro": intro, "elegidos": {elegido}, "hijos": [(h, corto(x[:1].upper() + x[1:], 60 if n <= 10 else 38)) for h, x in zip(hijos, nombres)]}


def nombre_empresa(razon: str) -> str:
    """«PRODUCTOS VERDE VALLE» → «Productos Verde Valle» (deja en mayúsculas siglas y formas societarias)."""
    menores = {"DE", "DEL", "LA", "LAS", "LOS", "EL", "Y", "E", "EN", "PARA", "POR", "A"}
    siglas = {"SA", "CV", "RL", "SAB", "SAPI", "SC", "AC", "SPR", "SOFOM", "ENR", "IMSS", "ISSSTE"}
    salida = []
    for i, w in enumerate(razon.split()):
        if w in menores and i:
            salida.append(w.lower())
        elif w in siglas or "." in w or not set(w) & set("AEIOUÁÉÍÓÚ"):
            salida.append(w)
        else:
            salida.append(w.capitalize())
    return " ".join(salida)


def razones_lamina(codigos: list[str], n: int = 12) -> list[str]:
    """Las n razones sociales con más establecimientos de 251 y más personas (luego, de más de 100), en orden alfabético."""
    r = ubicar(RUTA_DENUE_RAZONES)
    if r is None:
        return []
    d = cargar_denue_razones(str(r), r.stat().st_mtime)
    d = d[d["clase_scian"].str.startswith(sum(map(prefijos, codigos), ())) & (d["raz_social"] != "SIN RAZÓN SOCIAL")]
    if not d["sector_publico"].all():  # como en la ficha, sin sector público (salvo en actividades solo públicas)
        d = d[~d["sector_publico"]]
    t = (d.assign(muy_grandes=d["establecimientos"].where(d["estrato"].str.startswith("251"), 0))
          .groupby("raz_social", as_index=False)[["muy_grandes", "establecimientos"]].sum()
          .sort_values(["muy_grandes", "establecimientos", "raz_social"], ascending=[False, False, True]).head(n))
    return sorted(nombre_empresa(x) for x in t["raz_social"])


def unir(partes: list[str]) -> str:
    return partes[0] if len(partes) == 1 else f"{', '.join(partes[:-1])} y {partes[-1]}"


def grupos_hermanos(codigos: list[str]) -> list[list[str]]:
    """Junta los códigos con el mismo padre SCIAN (y, por tanto, los mismos dígitos), en el orden en que se eligieron.
    Los sectores no tienen padre en el SCIAN: cada uno queda solo."""
    grupos: dict[str, list[str]] = {}
    for c in codigos:
        grupos.setdefault((get_ancestros(c) + [c])[1] if nivel_de(c) != "Sector" else f"sector {c}", []).append(c)
    return list(grupos.values())


def rotulo_grupo(grupo: list[str]) -> tuple[str, str]:
    """(nombre, códigos) de una suma: «suma de 2 ramas del subsector 311», «3111 + 3113»."""
    padre, nivel = get_ancestros(grupo[0])[1], nivel_de(grupo[0]).lower()
    articulo = "de la" if nivel_de(padre) in ("Rama", "Subrama") else "del"
    plural = "subsectores" if nivel == "subsector" else nivel + "s"
    return (f"suma de {len(grupo)} {plural} {articulo} {nivel_de(padre).lower()} {padre}",
            " + ".join(grupo) if len(grupo) <= 6 else f"{len(grupo)} códigos de {padre}")


def denue_grupo(grupo: list[str]) -> tuple[dict | None, list[str]]:
    """(datos del DENUE sumados para códigos hermanos, códigos sin registros). Ninguno se sustituye por su nivel superior."""
    r = ubicar(RUTA_DENUE)
    if r is None:
        return None, []
    d = cargar_denue(str(r), r.stat().st_mtime)
    ue = {c: float(filtrar_denue(d, c)["total_establecimientos"].sum()) for c in grupo}
    con_dato = [c for c in grupo if ue[c] > 0]
    faltan = [c for c in grupo if c not in con_dato]
    if not con_dato:
        return None, faltan
    padre = get_ancestros(grupo[0])[1]
    niveles = pd.Series({"TOTAL": d["total_establecimientos"].sum(),
                         **{a: filtrar_denue(d, a)["total_establecimientos"].sum() for a in get_ancestros(padre)}})
    suma = sum(ue.values())
    nivel = nivel_de(padre).lower()
    vinetas = vinetas_participacion_ue(niveles, padre) + [
        f"{unir(con_dato)} suman el {suma / niveles[padre] * 100:.1f}% de las UE "
        f"{'de la' if nivel in ('rama', 'subrama') else 'del'} {nivel} {padre}."]
    if 1 < len(con_dato) <= 4:
        vinetas.append("De esa suma, " + unir([f"{c} aporta el {ue[c] / suma * 100:.1f}%" for c in con_dato]) + ".")
    nombre, codigos = rotulo_grupo(grupo)
    return datos_denue(filtrar_denue(d, con_dato), con_dato, nombre, codigos, vinetas), faltan


def denue_lamina(codigo: str) -> dict | None:
    anc, sub = resolver_denue(codigo)
    if anc is None:
        return None
    r = ubicar(RUTA_DENUE)
    d = cargar_denue(str(r), r.stat().st_mtime)
    ue = pd.Series({"TOTAL": d["total_establecimientos"].sum(),
                    **{a: filtrar_denue(d, a)["total_establecimientos"].sum() for a in get_ancestros(anc)}})
    return datos_denue(sub, [anc], TITULOS.get(anc, anc), anc, vinetas_participacion_ue(ue, anc))


def datos_denue(sub: pd.DataFrame, codigos: list[str], nombre: str, rotulo: str, vinetas: list[str]) -> dict:
    """Mapa, razones sociales y tamaños de los establecimientos `sub`, que son los de `codigos`."""
    por_tam = sub.groupby("tamano")["total_establecimientos"].sum()
    grandes = sub[sub["tamano"].isin(TAMANOS_GRANDES)].groupby("estado")["total_establecimientos"].sum()
    conteo = [{"entidad": e, "geo": CVE_A_GEO[c], "n": float(grandes.get(c, 0))} for c, e in ENTIDADES.items()]
    estados = estados_lamina()
    return {"codigo": rotulo, "nombre": nombre,
            "mapa": None if estados is None else (svg_mapa(conteo, estados) if grandes.sum() > 0 else ""),
            "razones": razones_lamina(codigos),
            "tamanos": [(t, float(por_tam.reindex(e).sum())) for t, e in TAMANOS_LAMINA.items()],
            "vinetas": vinetas}


@st.cache_data(show_spinner=False)
def cargar_gastos_emec(ruta: str, mtime: float) -> pd.DataFrame:  # noqa: ARG001
    """Gastos por consumo de bienes y servicios (K000A, índice mensual): una columna por actividad."""
    d = pd.read_csv(ruta, dtype=str, usecols=["CODIGO_ACTIVIDAD", "ANIO", "MES", "K000A"])
    d["K000A"] = pd.to_numeric(d["K000A"], errors="coerce")
    d["Fecha"] = pd.to_datetime(d["ANIO"] + "-" + d["MES"].str.zfill(2) + "-01")
    return d.pivot(index="Fecha", columns="CODIGO_ACTIVIDAD", values="K000A")


BASE_LAMINA = 2018
# (título, [(fuente, nombre de la serie, cómo se anualiza)], nota). Se usa la primera opción que cubra la actividad.
PRODUCCION_LAMINA = [
    ("Ingresos y gastos totales", [("EMEC · Ingresos por suministro de bienes y servicios",
                                    "Ingresos por suministro de bienes y servicios", "mean")],
     "Encuesta Mensual sobre Empresas Comerciales, promedio anual"),
    ("Ingresos y gastos totales", [("EMS · Ingresos por suministro de bienes y servicios",
                                    "Ingresos por suministro de bienes y servicios", "mean"),
                                   ("EMS · Gastos por consumo de bienes y servicios",
                                    "Gastos por consumo de bienes y servicios", "mean")],
     "Encuesta Mensual de Servicios, promedio anual"),
    ("Producción", [("EMIM · Valor de producción", "Valor de producción (pesos corrientes)", "sum"),
                    ("EMIM · Índice de volumen físico", "Volumen físico", "mean")],
     "Encuesta Mensual de la Industria Manufacturera"),
    ("Valor de la producción de obras", [("ENEC · Valor de la producción de obras", "Valor de las obras", "sum")],
     "Encuesta Nacional de Empresas Constructoras, valores constantes"),
    ("PIB", [("PIB trimestral (precios constantes)", "PIB", "mean")], "INEGI, valores constantes"),
]
OCUPACION_LAMINA = [
    *[("Personal ocupado total", [(f, "Personal ocupado", "mean")], f"{n}, promedio anual")
      for f, n in (("EMEC · Personal ocupado", "Encuesta Mensual sobre Empresas Comerciales"),
                   ("EMS · Personal ocupado", "Encuesta Mensual de Servicios"),
                   ("EMIM · Índice de personal ocupado",
                    "Encuesta Mensual de la Industria Manufacturera, índice publicado"))],
    ("Puestos de trabajo remunerados", [("Puestos de trabajo ocupados remunerados", "Puestos", "sum")],
     "INEGI, Sistema de Cuentas Nacionales; el último año es preliminar"),
]

REMUNERACIONES_LAMINA = [
    ("Remuneraciones totales", [("EMEC · Remuneraciones totales", "Remuneraciones totales", "mean")],
     "Encuesta Mensual sobre Empresas Comerciales, promedio anual"),
    ("Remuneraciones totales", [("EMS · Remuneraciones totales", "Remuneraciones totales", "mean")],
     "Encuesta Mensual de Servicios, términos reales, promedio anual"),
]


def grafica_lamina(codigo: str, opciones: list) -> dict | None:
    """Índices anuales (2018 = 100) del código o, si no se publica, de su nivel superior más cercano."""
    for titulo, fuentes, nota in opciones:
        series, clave, en_curso = [], None, {}
        for nombre, etiqueta, como in fuentes:
            F = obtener(nombre)
            c = F.resolver(codigo)
            # Los agregados propios de cada encuesta (p. ej. «Comercio 43 y 46») no son un nivel SCIAN
            if c is None or not es_codigo(c) or (clave is not None and c != clave):
                continue
            pares = [(etiqueta, anualizar(F, c, como), F.wide[c])]
            if nombre.startswith("EMEC · Ingresos"):
                r = ubicar(RUTA_EMEC_GASTOS)
                g = cargar_gastos_emec(str(r), r.stat().st_mtime) if r is not None else pd.DataFrame()
                if c in g.columns:
                    pares.append(("Gastos por consumo de bienes y servicios", anualizar_serie(g[c], como), g[c]))
            for e, x, mensual in pares:
                parcial = anio_en_curso(mensual, como, {"A": 1, "Q": 4}.get(F.freq, 12))
                if parcial:
                    x = pd.concat([x, pd.Series({parcial[0]: parcial[1]})])
                x = x.loc[BASE_LAMINA:].dropna()
                if len(x) > 1 and x.index[0] == BASE_LAMINA and x.iloc[0] > 0:
                    series.append({"nombre": e, "valores": {int(a): float(v) for a, v in (x / x.iloc[0] * 100).items()}})
                    clave = c
                    if parcial:
                        en_curso[parcial[0]] = parcial[2]
        if series:
            if titulo == "Ingresos y gastos totales" and len(series) == 1:
                titulo = series[0]["nombre"]
            return {"titulo": titulo, "codigo": clave, "nombre": TITULOS.get(clave, clave), "series": series,
                    "nota": nota, "en_curso": en_curso, "unidad": f"{'Índices' if len(series) > 1 else 'Índice'}, {BASE_LAMINA}=100"}
    return None


def registrar_anuales(codigo: str) -> None:
    """Ofrece en el diseñador los índices anuales (2018 = 100) de producción o ingresos, ocupación y remuneraciones. No están en la ficha."""
    for opciones in (PRODUCCION_LAMINA, OCUPACION_LAMINA, REMUNERACIONES_LAMINA):
        g = grafica_lamina(codigo, opciones)
        if g is None:
            continue
        anios = sorted({a for s in g["series"] for a in s["valores"]})
        series = [{"nombre": s["nombre"], "valores": [s["valores"].get(a) for a in anios], "barra": False,
                   "color": PALETA[i], "ancho": 2.5, "guiones": False, "marcas": True} for i, s in enumerate(g["series"])]
        nota = g["nota"] if g["nota"].startswith("INEGI") else f"INEGI, {g['nota']}"
        aviso = "".join(nota_en_curso(a, m, "mean") for a, m in g["en_curso"].items())
        registrar(f"Anual · {g['titulo']}", f"{g['titulo']}: {g['unidad'][0].lower()}{g['unidad'][1:]}. "
                  f"{g['codigo']} · {g['nombre']}", f"{nota}.{aviso}",
                  spec={"tipo": "xy", "x": [f"{a}*" if a in g["en_curso"] else str(a) for a in anios], "series": series, "referencia": 100.0,
                        "titulo_eje": g["unidad"], "final": True})


MAX_BLOQUES_GRUPO = 3  # con más códigos, sus recuadros de PIB y ocupación ya no serían legibles


def datos_lamina_1(codigo: str, grupo: list[str] | None = None) -> dict:
    """Lámina de resumen de una actividad. Con `grupo` (códigos hermanos), sus unidades económicas van sumadas; el PIB y
    las encuestas se muestran por código, porque sus índices no se pueden sumar."""
    grupo = grupo if grupo and len(grupo) > 1 else None
    niveles = [a for a in reversed(get_ancestros(codigo)[1 if grupo else 0:]) if nivel_de(a) in ("Sector", "Subsector", "Rama")]
    escalones = list(enumerate(niveles))
    if grupo and nivel_de(codigo) in ("Subsector", "Rama") and len(grupo) <= MAX_BLOQUES_GRUPO:
        escalones += [(len(niveles), c) for c in grupo]
    bloques, usadas = [], set()
    for i, a in escalones:
        b, u = bloque_lamina(a, niveles[0])
        bloques.append(b | {"escalon": i})
        usadas |= u
    encuesta = {"EMIM": "Encuesta Mensual de la Industria Manufacturera, valores corrientes; la TMAC del personal ocupado usa el "
                        "índice publicado",
                "EMEC": "Encuesta Mensual sobre Empresas Comerciales, índices (promedio anual)",
                "EMS": "Encuesta Mensual de Servicios, índices (promedio anual)",
                "ENEC": "Encuesta Nacional de Empresas Constructoras, valores constantes, según los tipos de obra asignados"}
    n4 = "; ".join(v for k, v in encuesta.items() if k in usadas)
    if "censos" in usadas:
        n4 += ". Participaciones: Censos Económicos 2024 (datos de 2023), porque la encuesta solo publica índices"
    notas = ["Fuente: elaborado con información del INEGI. 1/ Valores constantes; promedio de los trimestres del año.",
             "2/ TMAC: Tasa Media Anual de Crecimiento compuesta: (valor final / valor inicial)<sup>1/n</sup> – 1."]
    if "Puestos de trabajo ocupados remunerados" in usadas:
        notas.append("3/ Sistema de Cuentas Nacionales; el último año es preliminar.")
    if n4:
        notas.append(f"4/ {n4}.")
    notas.append("5/ DENUE, establecimientos con más de 100 personas ocupadas. 6/ DENUE.")
    if grupo:
        D, faltan = denue_grupo(grupo)
        notas.append(f"Unidades económicas: suma de {unir(grupo)}." + (
            f" El DENUE no tiene registros para {unir(faltan)}." if faltan else ""))
        caja = caja_lamina(codigo)
        if caja:
            caja["elegidos"] = {c[:5] for c in grupo}
        nombres = unir([TITULOS.get(c, c) for c in grupo])
        nombre, codigos = rotulo_grupo(grupo)
        if len(nombres) > 110:
            nombres = f"{TITULOS.get(get_ancestros(codigo)[1], '')}: {nombre}"
        return {"titulo": nombres, "codigo": codigos, "bloques": bloques, "caja": caja, "denue": D, "notas": " ".join(notas)}
    D = denue_lamina(codigo)
    if D and D["codigo"] != codigo:
        notas.append(f"El DENUE no tiene registros para {codigo}; se muestra {D['codigo']}.")
    return {"titulo": TITULOS.get(codigo, codigo), "codigo": codigo, "bloques": bloques,
            "caja": caja_lamina(codigo), "denue": D, "notas": " ".join(notas)}


# --------------------------------------------------------------------------------------
# Diseñador de presentación. st.session_state["pres_laminas"] son las láminas que siguen a las de resumen, en orden:
# {"id", "titulo", "graficas": [{"id", "codigo", "clave", "nombre", "titulo", "fuente", "spec"}]}
# --------------------------------------------------------------------------------------
def leer_catalogo(codigo: str, clave: str) -> dict:
    g = CATALOGO[clave]
    return {"codigo": codigo, "clave": clave, "nombre": f"{TITULOS.get(codigo, codigo)} – {codigo}", "titulo": g["titulo"],
            "fuente": g["fuente"], "spec": g["spec"] or leer_figura(g["fig"], **g["lectura"])}


def laminas_pres() -> list[dict]:
    return st.session_state.setdefault("pres_laminas", [])


def primera_libre() -> int:
    """Número de la primera lámina de gráficas: antes van las de resumen."""
    return max(1, len(grupos_resumen(st.session_state.get("dis_resumenes") or []))) + 1


def grupos_resumen(codigos: list[str]) -> list[list[str]]:
    """Una lámina de resumen por elemento: cada código por separado o, con la opción activa, los hermanos juntos."""
    return grupos_hermanos(codigos) if st.session_state.get("dis_sumar_ue") else [[c] for c in codigos]


def _nuevo_id() -> int:
    st.session_state["pres_id"] = st.session_state.get("pres_id", 0) + 1
    return st.session_state["pres_id"]


def _cabe(lamina: dict, g: dict) -> bool:
    return len(lamina["graficas"]) < cupo(lamina["graficas"] + [g])


def agregar_graficas(graficas: list[dict], destino: int | None = None, por_lamina: int = 2, limpiar: str | None = None) -> None:
    """Pone las gráficas en la lámina `destino` mientras quepan; las demás van en láminas nuevas, al final."""
    lista = laminas_pres()
    actual = next((x for x in lista if x["id"] == destino), None)
    llenando_nueva = False
    for g in graficas:
        g = g | {"id": _nuevo_id()}
        if actual is None or not _cabe(actual, g) or (
                llenando_nueva and (len(actual["graficas"]) >= por_lamina or actual["titulo"] != g["nombre"])):
            actual, llenando_nueva = {"id": _nuevo_id(), "titulo": g["nombre"], "graficas": []}, True
            lista.append(actual)
        actual["graficas"].append(g)
    if limpiar:
        st.session_state[limpiar] = []
    # Un callback no puede dibujar dentro de un fragmento: el aviso lo muestra disenador()
    st.session_state["pres_aviso"] = f"{len(graficas)} gráfica{'s' * (len(graficas) > 1)} en la presentación"


def poner_internacional(graficas: list[dict]) -> None:
    """Agrega gráficas de «Comercio internacional», sin repetir las que ya están."""
    ya = {(g["codigo"], g["clave"]) for x in laminas_pres() for g in x["graficas"]}
    nuevas = [g for g in graficas if (g["codigo"], g["clave"]) not in ya]
    if nuevas:
        agregar_graficas(nuevas)


def quitar_grafica(codigo: str, clave: str) -> None:
    for x in laminas_pres():
        x["graficas"] = [g for g in x["graficas"] if (g["codigo"], g["clave"]) != (codigo, clave)]
    _sin_vacias()


def _sin_vacias() -> None:
    st.session_state["pres_laminas"] = [x for x in laminas_pres() if x["graficas"]]


def mover_lamina(i: int, paso: int) -> None:
    lista = laminas_pres()
    if 0 <= i + paso < len(lista):
        lista[i], lista[i + paso] = lista[i + paso], lista[i]


def eliminar_lamina(id_: int | None = None) -> None:
    """Elimina una lámina, o todas si no se indica cuál."""
    st.session_state["pres_laminas"] = [x for x in laminas_pres() if id_ is not None and x["id"] != id_]


def cambiar_titulo(objeto: dict, key: str) -> None:
    objeto["titulo"] = st.session_state[key].strip() or objeto["titulo"]
    st.session_state[key] = objeto["titulo"]


def mover_en_lamina(lamina: dict, j: int, paso: int) -> None:
    gs = lamina["graficas"]
    if 0 <= j + paso < len(gs):
        gs[j], gs[j + paso] = gs[j + paso], gs[j]


def eliminar_de_lamina(lamina: dict, id_: int) -> None:
    lamina["graficas"] = [g for g in lamina["graficas"] if g["id"] != id_]
    _sin_vacias()


def cambiar_de_lamina(origen: dict, g: dict, destino: int) -> None:
    """destino = 0: a una lámina nueva, justo después de la de origen."""
    lista = laminas_pres()
    if destino:
        d = next(x for x in lista if x["id"] == destino)
        if not _cabe(d, g):
            return
    else:
        d = {"id": _nuevo_id(), "titulo": g["nombre"], "graficas": []}
        lista.insert(lista.index(origen) + 1, d)
    origen["graficas"] = [o for o in origen["graficas"] if o["id"] != g["id"]]
    d["graficas"].append(g)
    _sin_vacias()


# ---- Comparar actividades -------------------------------------------------------------
MAX_COMPARAR = len(PALETA)
# Indicadores con serie de tiempo. Para cada código se usa la primera fuente que lo publique
COMPARABLES = {
    "Producto Interno Bruto": dict(fuentes=["PIB trimestral (precios constantes)"], como="mean", unidad="mdp", factor=1),
    "Puestos de trabajo remunerados": dict(fuentes=["Puestos de trabajo ocupados remunerados"], como="sum",
                                           unidad="puestos", factor=1),
    "Personal ocupado, índice (EMIM, EMEC y EMS)": dict(
        fuentes=["EMIM · Índice de personal ocupado", "EMEC · Personal ocupado", "EMS · Personal ocupado"],
        como="mean", unidad="indice", factor=1),
    "Ingresos por suministro de bienes y servicios, índice (EMEC y EMS)": dict(
        fuentes=["EMEC · Ingresos por suministro de bienes y servicios", "EMS · Ingresos por suministro de bienes y servicios"],
        como="mean", unidad="indice", factor=1),
    "Remuneraciones totales, índice (EMEC y EMS)": dict(
        fuentes=["EMEC · Remuneraciones totales", "EMS · Remuneraciones totales"], como="mean", unidad="indice", factor=1),
    "Gastos por consumo de bienes y servicios, índice (EMEC y EMS)": dict(
        fuentes=["EMEC · Gastos por consumo de bienes y servicios", "EMS · Gastos por consumo de bienes y servicios"], como="mean", unidad="indice", factor=1),
    "Valor de producción manufacturera (EMIM)": dict(fuentes=["EMIM · Valor de producción"], como="sum", unidad="mdp", factor=1e-3),
    "Volumen físico manufacturero, índice (EMIM)": dict(fuentes=["EMIM · Índice de volumen físico"], como="mean",
                                                        unidad="indice", factor=1),
    "Personal ocupado manufacturero (EMIM)": dict(fuentes=["EMIM · Personal ocupado"], como="mean", unidad="personas", factor=1),
    "Valor de la producción de obras (ENEC)": dict(fuentes=["ENEC · Valor de la producción de obras"], como="sum",
                                                   unidad="mdp", factor=1e-3),
}
# Indicadores de un solo corte (o, en la IED, acumulados del año): solo se comparan con barras
CORTES = {
    "Inversión Extranjera Directa": ("mdd", "Secretaría de Economía, RNIE. Cifras originalmente publicadas; las "
                                            "confidenciales cuentan como 0."),
    "Establecimientos (DENUE)": ("establecimientos", "INEGI, DENUE."),
    "Establecimientos de 101 y más personas (DENUE)": ("establecimientos", "INEGI, DENUE."),
    "Unidades económicas (Censos 2024)": ("unidades", "INEGI, Censos Económicos 2024 (datos de 2023)."),
    "Personal ocupado (Censos 2024)": ("personas", "INEGI, Censos Económicos 2024 (datos de 2023)."),
    "Ingresos (Censos 2024)": ("mdp", "INEGI, Censos Económicos 2024 (datos de 2023)."),
}
MEDIDAS = ["Valor", "Índice (año base = 100)", "Variación % anual", "Tasa media anual (TMAC)", "Participación en el total nacional"]


def etq_codigo(c: str, n: int = 200) -> str:
    return corto(f"{c} {TITULOS.get(c, c)}", n)


def en_unidad(maximo: float, unidad: str) -> tuple[float, str, int]:
    """(divisor, rótulo del eje, decimales) para que las cifras queden cortas."""
    if unidad == "mdp":
        return (1e3, "Miles de millones de pesos", 1) if maximo >= 1e4 else (1, "Millones de pesos", 0 if maximo >= 100 else 1)
    if unidad == "mdd":
        return 1, "Millones de dólares", 0 if maximo >= 100 else 1
    if unidad == "indice":
        return 1, "Índice (2018 = 100)", 1
    nombre = {"puestos": "puestos de trabajo", "unidades": "unidades económicas"}.get(unidad, unidad)
    return (1e3, f"Miles de {nombre}", 1) if maximo >= 1e5 else (1, nombre.capitalize(), 0)


def anual_con_avance(F: "Fuente", clave: str, como: str) -> tuple[pd.Series, tuple[int, int] | None]:
    """(serie anual con el año en curso al final, (año, último mes) si lo hay)."""
    s = anualizar(F, clave, como)
    p = anio_en_curso(F.wide[clave], como, {"A": 1, "Q": 4}.get(F.freq, 12))
    return (pd.concat([s, pd.Series({p[0]: p[1]})]), (p[0], p[2])) if p else (s, None)


def mismos_meses(F: "Fuente", clave: str, mes: int) -> pd.Series:
    """Promedio de enero a `mes` de cada año (solo años con todos esos meses o trimestres). Con esto se miden la variación
    y la TMAC del año en curso: su promedio realizado no trae los meses de fin de año y no se compara con años completos."""
    s = F.wide[clave].dropna()
    s = s[s.index.month <= mes]
    g = s.groupby(s.index.year)
    return g.mean()[g.count() == mes * {"Q": 4}.get(F.freq, 12) // 12]


def series_comparables(indicador: str, codigos: list[str], anual: bool) -> tuple[dict, list[str], list[str]]:
    """({código: (serie, Fuente, año en curso o None)}, fuentes usadas, avisos). Un código que la fuente no publica se omite: sustituirlo por
    su nivel superior compararía actividades distintas de las elegidas."""
    cfg, series, usadas, avisos = COMPARABLES[indicador], {}, [], []
    for c in codigos:
        cercano = None
        for nombre in cfg["fuentes"]:
            F = obtener(nombre)
            k = F.resolver(c)
            if k == c:
                s, parcial = anual_con_avance(F, c, cfg["como"]) if anual else (F.wide[c].dropna(), None)
                s = s * cfg["factor"]
                if len(s):
                    series[c] = (s, F, parcial)
                    usadas += [nombre] * (nombre not in usadas)
                break
            cercano = cercano or (k if k and es_codigo(k) else None)
        if c not in series:
            avisos.append(f"**{etq_codigo(c, 60)}**: sin dato en este indicador" +
                          (f"; el nivel más cercano con dato es {cercano}" if cercano else ""))
    return series, usadas, avisos


def valor_corte(indicador: str, codigo: str, anios: list[int] | None) -> tuple[float, int]:
    """(valor, celdas confidenciales). NaN si no se publica. `codigo` = "TOTAL" para el total nacional. `anios`: solo en
    la IED, los años que se suman (el último, hasta el trimestre publicado)."""
    if indicador == "Inversión Extranjera Directa":
        d, _ = datos_ied()
        f = d[(d["codigo"] == (TOTAL_IED if codigo == "TOTAL" else codigo)) & d["anio"].isin(anios)]
        u = f.sort_values("trimestre").groupby("anio").tail(1)
        return float(u["valor_acum_mdd"].sum()) if len(u) == len(anios) else np.nan, int(u["n_confidencial"].sum())
    if "DENUE" in indicador:
        r = ubicar(RUTA_DENUE)
        d = cargar_denue(str(r), r.stat().st_mtime)
        d = d if codigo == "TOTAL" else filtrar_denue(d, codigo)
        if "101" in indicador and len(d):
            return float(d.loc[d["tamano"].isin(TAMANOS_GRANDES), "total_establecimientos"].sum()), 0
        return float(d["total_establecimientos"].sum()) or np.nan, 0
    if indicador.startswith("Ingresos"):
        r = ubicar(RUTA_CENSOS_INGRESOS)
        t = cargar_censos_ingresos(str(r), r.stat().st_mtime)
        ok = codigo in t.index and t.at[codigo, "ENT_OCULTAS"] == 0
        return (float(t.at[codigo, "INGRESOS"]) if ok else np.nan), 0
    r = ubicar(RUTA_CENSOS_PO)
    t = cargar_censos_po(str(r), r.stat().st_mtime)
    f = t[(t["E03"] == "00") & (t["CODIGO"] == codigo)]
    return (float(f["UE" if indicador.startswith("Unidades") else "PO_INEGI"].iloc[0]) if len(f) else np.nan), 0


def spec_barras(valores: dict[str, float], colores: dict[str, str], eje: str, dec: int, sufijo: str = "") -> dict:
    orden = sorted(valores, key=valores.get)  # la primera barra va abajo
    return {"tipo": "barras", "horizontal": True, "etiquetas": [etq_codigo(c, 60) for c in orden],
            "valores": [float(valores[c]) for c in orden], "textos": [f"{fmt(valores[c], dec)}{sufijo}" for c in orden],
            "colores": [colores[c] for c in orden], "titulo_eje": eje}


def spec_lineas(tabla: pd.DataFrame, etiquetas: list[str], colores: dict[str, str], eje: str, dec: int,
                referencia: float | None, marcas: bool) -> dict:
    """tabla: una columna por código SCIAN."""
    return {"tipo": "xy", "x": etiquetas, "referencia": referencia, "titulo_eje": eje, "final": True, "dec_final": dec,
            "series": [{"nombre": etq_codigo(c, 60), "corto": c, "valores": [None if pd.isna(v) else float(v) for v in tabla[c]],
                        "barra": False, "color": colores[c], "ancho": 2.5, "guiones": False, "marcas": marcas}
                       for c in tabla.columns]}


def ficha_comparativa(clave: str, titulo: str, fuente: str, spec: dict, nombre: str = "Comparativo de actividades") -> dict:
    return {"codigo": "", "clave": clave, "nombre": nombre, "titulo": titulo, "fuente": fuente, "spec": spec}


def ficha_ied_anual(codigos: list[str], colores: dict[str, str], anios: list[int], medida: str,
                    rotulo) -> tuple[dict | None, list[str]]:
    """IED de cada año, con una columna por actividad."""
    indicador = "Inversión Extranjera Directa"
    unidad, fuente = CORTES[indicador]
    t, avisos, ocultos = {}, [], []
    for c in codigos:
        v = [valor_corte(indicador, c, [a]) for a in anios]
        if all(pd.isna(x) for x, _ in v):
            avisos.append(f"**{etq_codigo(c, 60)}**: sin dato publicado en este indicador")
            continue
        t[c] = [x for x, _ in v]
        ocultos += [c] * any(n > 0 for _, n in v)
    if not t:
        return None, avisos
    if medida == MEDIDAS[4]:
        total = [valor_corte(indicador, "TOTAL", [a])[0] for a in anios]
        t = {c: [cociente(x, y) * 100 for x, y in zip(v, total)] for c, v in t.items()}
        div, eje, dec = 1, "% del total nacional", 1
    else:
        div, eje, dec = en_unidad(max(abs(x) for v in t.values() for x in v if pd.notna(x)), unidad)
    series = [{"nombre": etq_codigo(c, 60), "corto": c, "valores": [None if pd.isna(x) else float(x / div) for x in v],
               "textos": ["" if pd.isna(x) else fmt(x / div, dec) for x in v], "barra": True, "color": colores[c],
               "ancho": 2.5, "guiones": False, "marcas": False} for c, v in t.items()]
    spec = {"tipo": "xy", "agrupadas": True, "cero": True, "x": [rotulo(a, True) for a in anios], "referencia": None,
            "titulo_eje": eje, "final": False, "series": series}
    if ocultos:
        fuente += f" Con cifras confidenciales: {', '.join(ocultos)}."
    if rotulo(anios[-1], True).endswith("*"):
        fuente += f" * {rotulo(anios[-1])}: acumulado, no comparable con años completos."
    texto = "participación en el total nacional, " if medida == MEDIDAS[4] else ""
    return ficha_comparativa(indicador, f"{indicador}: {texto}{anios[0]}–{rotulo(anios[-1])}", fuente, spec), avisos


FORMAS_IED = ["Media dona: proporción del nivel superior", "Columnas por año", "Barras: suma del periodo"]


def ficha_ied_dona(codigos: list[str], ini: tuple[int, int], fin: tuple[int, int]) -> tuple[dict | None, list[str]]:
    """Medias donas de la IED acumulada en el periodo, como en la ficha: con un código, él y sus niveles superiores; con
    varios, cada uno frente a su nivel superior inmediato."""
    d, acum = datos_ied()
    publicados = set(d["codigo"])
    avisos = [f"**{etq_codigo(c, 60)}**: la IED se publica hasta rama (4 dígitos)" if len(c) > 4 and "-" not in c else
              f"**{etq_codigo(c, 60)}**: sin dato publicado en este indicador" for c in codigos if c not in publicados]
    pares = niveles_ied(codigos[0], publicados) if len(codigos) == 1 else [
        niveles_ied(c, publicados)[-1] for c in codigos if c in publicados]
    if not pares:
        return None, avisos
    niveles = [nivel_ied_lamina(c, monto_periodo_ied(acum, c, ini, fin), monto_periodo_ied(acum, p, ini, fin),
                                "de la IED total" if p == TOTAL_IED else f"del {nivel_de(p).lower()} {p}") for c, p in pares]
    a, b = etiqueta_trim(*ini, True), etiqueta_trim(*fin, False)
    rotulo = a if a == b else f"{ini[1]}T{a} – {b}" if ini[0] == fin[0] else f"{a} – {b}"
    fuente = CORTES["Inversión Extranjera Directa"][1]
    conf = d[(d["n_confidencial"] > 0) & d["anio"].between(ini[0], fin[0])
             & (d["trimestre"] == d.groupby("anio")["trimestre"].transform("max"))]["codigo"]
    ocultos = [c for c, _ in pares if c in set(conf)]
    if ocultos:
        fuente += f" Con cifras confidenciales: {', '.join(ocultos)}."
    return ficha_comparativa("Inversión Extranjera Directa", f"IED, {rotulo}: proporción del nivel superior", fuente,
                             {"tipo": "ied", "rotulo": rotulo, "niveles": niveles}), avisos


def elegir_corte(indicador: str, codigos: list[str], colores: dict[str, str]) -> tuple[dict | None, list[str]]:
    unidad, fuente = CORTES[indicador]
    anios, periodo = None, {"DENUE": "edición más reciente", "Censos": "2023"}["DENUE" if "DENUE" in indicador else "Censos"] \
        if indicador != "Inversión Extranjera Directa" else ""
    if not periodo:
        d, _ = datos_ied()
        ultimo = d.groupby("anio")["trimestre"].max().to_dict()
        rotulo = lambda a, corta=False: str(a) if ultimo[a] == 4 else f"{a}*" if corta else (  # noqa: E731
            f"{a} (ene–{MESES_ES[ultimo[a] * 3]})")
        todos = sorted(ultimo)
        ini, fin = st.select_slider("Años", todos, value=(todos[0], todos[-1]), format_func=lambda a: rotulo(a, True),
                                    key=f"dis_ied_rango_{todos[0]}_{todos[-1]}",
                                    help="Junta los dos extremos para ver un solo año. * Año en curso: acumulado hasta "
                                         f"{MESES_ES[ultimo[todos[-1]] * 3]}.")
        anios = [a for a in todos if ini <= a <= fin]
        forma = st.selectbox("Gráfica", FORMAS_IED, key="dis_ied_forma",
                             help="Media dona: IED acumulada en los años elegidos y qué parte es del nivel superior. Con un solo "
                                  "código muestra también sus niveles superiores; con varios, una media dona por código.")
        if forma == FORMAS_IED[0]:
            return ficha_ied_dona(codigos, (ini, 1), (fin, ultimo[fin]))
        por_anio = len(anios) > 1 and forma == FORMAS_IED[1]
        periodo = rotulo(fin) if ini == fin else f"suma {ini}–{rotulo(fin)}"
    medida = st.selectbox("Medida", [MEDIDAS[0], MEDIDAS[4]], key="dis_medida_corte")
    if anios and por_anio:
        return ficha_ied_anual(codigos, colores, anios, medida, rotulo)
    valores, avisos, ocultos = {}, [], []
    for c in codigos:
        v, n = valor_corte(indicador, c, anios)
        if pd.isna(v):
            avisos.append(f"**{etq_codigo(c, 60)}**: sin dato publicado en este indicador")
            continue
        valores[c] = v
        ocultos += [c] * (n > 0)
    if not valores:
        return None, avisos
    if medida == MEDIDAS[4]:
        total = valor_corte(indicador, "TOTAL", anios)[0]
        valores = {c: cociente(v, total) * 100 for c, v in valores.items()}
        spec = spec_barras(valores, colores, "% del total nacional", 1, " %")
    else:
        div, eje, dec = en_unidad(max(abs(v) for v in valores.values()), unidad)
        spec = spec_barras({c: v / div for c, v in valores.items()}, colores, eje, dec)
    if ocultos:
        fuente += f" Con cifras confidenciales: {', '.join(ocultos)}."
    texto = "participación en el total nacional, " if medida == MEDIDAS[4] else ""
    return ficha_comparativa(indicador, f"{indicador}: {texto}{periodo}", fuente, spec), avisos


def elegir_serie(indicador: str, codigos: list[str], colores: dict[str, str]) -> tuple[dict | None, list[str]]:
    cfg = COMPARABLES[indicador]
    F0 = obtener(cfg["fuentes"][0])
    medidas = MEDIDAS if F0.aditivo and F0.raiz == "TOTAL" else MEDIDAS[:4]
    if st.session_state.get("dis_medida") not in medidas:
        st.session_state["dis_medida"] = medidas[0]
    medida = st.selectbox("Medida", medidas, key="dis_medida")
    es_tmac = medida == MEDIDAS[3]
    forma = "Barras" if es_tmac else st.segmented_control(
        "Forma", ["Líneas", "Barras"], default="Líneas", required=True, key="dis_forma",
        help="Líneas: evolución en el tiempo. Barras: compara las actividades en un año.")
    nativa = {"Q": "Trimestral", "M": "Mensual"}.get(F0.freq)
    anual = forma == "Barras" or nativa is None or st.segmented_control(
        "Frecuencia", ["Anual", nativa], default="Anual", required=True, key=f"dis_frec_{nativa}",
        help="Anual: el año en curso (*) es el promedio de lo publicado hasta ahora; su variación y su TMAC se miden contra "
             "los mismos meses.") == "Anual"
    series, usadas, avisos = series_comparables(indicador, codigos, anual)
    if not series:
        return None, avisos
    t = pd.DataFrame({c: s for c, (s, _, _) in series.items()}).sort_index()
    avances = {p for _, _, p in series.values() if p}  # {(año, último mes)}
    en_curso = {a for a, _ in avances}
    rotulo = lambda a: f"{a}*" if a in en_curso else str(a)  # noqa: E731
    pie = lambda visibles: "".join(nota_en_curso(a, m, cfg["como"]) for a, m in sorted(avances) if a in visibles)  # noqa: E731
    anio_de = (lambda i: i) if anual else (lambda i: i.year)
    anios = sorted({int(anio_de(i)) for i in t.index})

    base = None
    if medida == MEDIDAS[1]:
        comunes = [a for a in anios if a not in en_curso and t[[anio_de(i) == a for i in t.index]].mean().gt(0).all()]
        if not comunes:
            return None, avisos + ["No hay un año con dato en todas las actividades para usarlo como base."]
        base = st.selectbox("Año base", comunes[::-1], index=comunes[::-1].index(2018) if 2018 in comunes else len(comunes) - 1,
                            key=f"dis_base_{indicador}_{anual}_{comunes[0]}_{comunes[-1]}")
        t = t / t[[anio_de(i) == base for i in t.index]].mean() * 100
    elif medida == MEDIDAS[2]:
        t = (t / t.shift(1 if anual else F0.rezago) - 1) * 100
        for c, (_, F, p) in series.items():
            if p:
                m = mismos_meses(F, c, p[1])
                t.loc[p[0], c] = (cociente(m.get(p[0], np.nan), m.get(p[0] - 1, np.nan)) - 1) * 100
        pie = lambda visibles: "".join(  # noqa: E731
            f" * {a}: ene-{MESES_ES[m]} frente a los mismos meses de {a - 1}; cifras preliminares."
            for a, m in sorted(avances) if a in visibles)
    elif medida == MEDIDAS[4]:
        nacional = anual_con_avance(F0, F0.raiz, cfg["como"])[0] if anual else F0.wide[F0.raiz]
        t = t.div(nacional.reindex(t.index), axis=0) * 100
    t = t.dropna(how="all")
    anios = sorted({int(anio_de(i)) for i in t.index})
    if not anios:
        return None, avisos

    id_ = f"{indicador}_{medida}_{anual}_{anios[0]}_{anios[-1]}"
    eje, dec, ref, sufijo = {MEDIDAS[1]: (f"Índice ({base} = 100)", 1, 100.0, ""), MEDIDAS[2]: ("Variación % anual", 1, 0.0, " %"),
                             MEDIDAS[4]: ("% del total nacional", 1, None, " %")}.get(medida, ("", 1, None, ""))
    fuentes = " ".join(FUENTE_LAMINA[f][1] for f in usadas)
    if forma == "Barras" and not es_tmac:
        anio = st.selectbox("Año", anios[::-1], format_func=rotulo, key=f"dis_anio_{id_}")
        v = t.loc[anio].dropna()
        avisos += [f"**{etq_codigo(c, 60)}**: sin dato en {rotulo(anio)}" for c in t.columns if c not in v.index]
        if medida == MEDIDAS[0]:
            div, eje, dec = en_unidad(v.abs().max(), cfg["unidad"])
            v = v / div
        return ficha_comparativa(indicador, f"{indicador}: {'' if medida == MEDIDAS[0] else eje[0].lower() + eje[1:] + ', '}{rotulo(anio)}",
                                 fuentes + pie({anio}), spec_barras(v.to_dict(), colores, eje, dec, sufijo)), avisos
    if len(anios) < 2:
        return None, avisos + ["Se necesitan al menos dos años."]
    ini, fin = st.select_slider("Años", anios, value=(max(anios[0], min(BASE_LAMINA, anios[-2])), anios[-1]), format_func=rotulo,
                                key=f"dis_rango_{id_}")
    if es_tmac:
        if ini == fin:
            return None, avisos + ["Elige dos años distintos para calcular la tasa."]
        tasas = {}
        for c, (s, F, p) in series.items():
            v = mismos_meses(F, c, p[1]) if p and p[0] == fin else s
            tasas[c] = tmac(v.get(ini, np.nan), v.get(fin, np.nan), fin - ini)
        pie_tmac = "".join(f" * {a}: ene-{MESES_ES[m]} de {a} frente a los mismos meses de {ini}; cifras preliminares."
                           for a, m in sorted(avances) if a == fin)
        avisos += [f"**{etq_codigo(c, 60)}**: sin dato en {ini} o {fin}" for c, v in tasas.items() if pd.isna(v)]
        tasas = {c: v for c, v in tasas.items() if pd.notna(v)}
        if not tasas:
            return None, avisos
        return ficha_comparativa(indicador, f"{indicador}: tasa media anual de crecimiento, {ini}-{rotulo(fin)}",
                                 fuentes + " TMAC compuesta: (valor final / valor inicial)^(1/n) − 1." + pie_tmac,
                                 spec_barras(tasas, colores, "% anual", 1, " %")), avisos
    t = t[[ini <= anio_de(i) <= fin for i in t.index]].dropna(how="all", axis=1)
    if t.empty:
        return None, avisos + ["Sin datos en los años elegidos."]
    if medida == MEDIDAS[0]:
        div, eje, dec = en_unidad(np.nanmax(t.abs().to_numpy()), cfg["unidad"])
        t = t / div
    x = [rotulo(i) if anual else F0.etiqueta_periodo(i) for i in t.index]
    detalle = "" if medida == MEDIDAS[0] else f"{eje[0].lower()}{eje[1:]}, "
    return ficha_comparativa(indicador, f"{indicador}: {detalle}{x[0]} a {x[-1]}", fuentes + pie(set(t.index) if anual else set()),
                             spec_lineas(t, x, colores, eje, dec, ref, anual)), avisos


def destino_y_boton(graficas: list[dict], key: str, varias: bool = False, limpiar: str | None = None) -> None:
    """«Colocar en» + «Agregar»."""
    lista = laminas_pres()
    libres = {x["id"]: f"Lámina {i} · {corto(x['titulo'], 40)} ({len(x['graficas'])} de {cupo(x['graficas'])})"
              for i, x in enumerate(lista, primera_libre()) if not graficas or _cabe(x, graficas[0])}
    k = f"dis_destino_{key}"
    if st.session_state.get(k) not in libres:
        st.session_state[k] = 0
    destino = st.selectbox("Colocar en", [0, *libres], key=k, format_func=lambda i: libres.get(i, "Lámina nueva"))
    por = 1
    if varias:
        por = st.segmented_control("Gráficas por lámina nueva", [1, 2, 4], default=2, required=True, key=f"dis_por_{key}")
    n = len(graficas)
    st.button("Agregar a la presentación" if n < 2 else f"Agregar {n} gráficas a la presentación", key=f"dis_agregar_{key}",
              type="primary", icon=":material/add:", disabled=not n, on_click=agregar_graficas, args=(graficas, destino, por, limpiar))


def vista_previa(graficas: list[dict], por_lamina: int = 1) -> None:
    hojas = [{"titulo": graficas[i]["nombre"], "graficas": graficas[i:i + por_lamina]} for i in range(0, len(graficas), por_lamina)]
    st.iframe(CSS_LAMINA + "<style>.lam{min-width:0}</style>" + html_graficas(hojas, estados_lamina()), alt="Vista previa de la gráfica")


def disenar_comparacion() -> None:
    codigos = st.multiselect(f"Actividades que quieres comparar (hasta {MAX_COMPARAR}, de cualquier nivel)", list(TITULOS),
                             key="dis_codigos", max_selections=MAX_COMPARAR, select_all=False, format_func=lambda c: f"{c} — {TITULOS[c]}",
                             placeholder="Escribe un código o un nombre")
    controles, vista = st.columns([1, 2], gap="medium")
    with controles:
        indicador = st.selectbox("Indicador", [*COMPARABLES, *CORTES], key="dis_indicador")
        if not codigos:
            vista.info("Elige una o más actividades SCIAN. Puedes mezclar sectores, subsectores, ramas, subramas y clases.")
            return
        colores = {c: PALETA[i] for i, c in enumerate(codigos)}
        g, avisos = (elegir_corte if indicador in CORTES else elegir_serie)(indicador, codigos, colores)
        if g:
            destino_y_boton([g], "comparar")
    with vista:
        if avisos:
            st.warning("No se incluyen:\n" + "\n".join(f"- {a}" for a in avisos) if g else "\n".join(f"- {a}" for a in avisos))
        contenidos = [c for c in codigos if any(a in codigos for a in get_ancestros(c)[1:])]
        if contenidos:
            st.caption(f"{', '.join(contenidos)} {'está incluido' if len(contenidos) == 1 else 'están incluidos'} en otra de las "
                       "actividades elegidas: se comparan, pero no se deben sumar.")
        if g:
            vista_previa([g])


# ---- Comercio exterior de varios códigos ----------------------------------------------
VISTAS_COMERCIO = ["Suma de los códigos", "Una gráfica por código", "Tabla por código y suma", "Exportaciones por código",
                   "Importaciones por código", "Saldo por código"]


def disenar_comercio() -> None:
    fuente = st.segmented_control("Fuente", list(FUENTES_INTERNACIONAL), default=CUBO, required=True, key="dis_com_fuente",
                                  help="El Cubo de Banxico permite cualquier nivel SCIAN; Trade Map llega hasta rama (4 dígitos).")
    codigos = selector_comercio("dis_com_codigos", [])
    v, _ = datos_por_codigo(fuente, codigos)
    if v is None:
        st.info("Elige uno o más códigos SCIAN que produzcan bienes.")
        return
    presentes = list(dict.fromkeys(v["codigo"]))
    sumables = sin_traslape(presentes)
    controles, vista = st.columns([1, 2], gap="medium")
    with controles:
        anios = sorted(int(a) for a in v["anio"].unique())
        ini, fin = st.select_slider("Años", anios, value=(max(anios[0], min(DESDE_INTERNACIONAL, anios[-1])), anios[-1]),
                                    key=f"dis_com_anios_{anios[0]}_{anios[-1]}") if len(anios) > 1 else (anios[0], anios[0])
        opciones = VISTAS_COMERCIO if len(presentes) > 1 else VISTAS_COMERCIO[1:2]
        elegidas = st.multiselect("Qué mostrar", opciones, default=[o for o in VISTAS_COMERCIO[:3] if o in opciones],
                                  key=f"dis_com_vistas_{len(opciones)}", placeholder="Elige gráficas")
        rango = list(range(ini, fin + 1))
        v = v[v["anio"].isin(rango)]
        graficas = graficas_comercio(v, fuente, presentes, sumables, rango, elegidas)
        destino_y_boton(graficas, "comercio", varias=len(graficas) > 1)
    with vista:
        avisar_traslape(presentes, sumables)
        texto = aviso_comercio(v, fuente)
        if texto:
            st.warning(texto)
        if graficas:
            vista_previa(graficas, 2 if len(graficas) > 1 else 1)


# ---- Gráficas de la ficha ---------------------------------------------------------------
def disenar_ficha(codigo: str) -> None:
    st.markdown(f"Actividad de la barra lateral: **{etq_codigo(codigo)}**")
    st.caption("Se agregan tal como se ven ahora en «Ficha completa»: mismo periodo, componentes y transformación. Las «Anual» "
               "son índices 2018 = 100 que solo están aquí. Para agregar las de otra actividad, elígela en la barra lateral: "
               "lo que ya pusiste en la presentación se conserva.")
    controles, vista = st.columns([1, 2], gap="medium")
    key = f"dis_ficha_{codigo}"
    with controles:
        claves = [c for c in st.multiselect("Gráficas", list(CATALOGO), key=key, placeholder="Elige gráficas") if c in CATALOGO]
        graficas = [leer_catalogo(codigo, c) for c in claves]
        destino_y_boton(graficas, "ficha", varias=len(graficas) > 1, limpiar=key)
    with vista:
        if graficas:
            vista_previa(graficas, 2 if len(graficas) > 1 else 1)
        else:
            st.info("Elige una o más gráficas de la ficha para verlas aquí.")


# ---- Láminas y descarga -------------------------------------------------------------------
def editor_laminas() -> None:
    lista = laminas_pres()
    for i, x in enumerate(lista):
        id_, n = x["id"], len(x["graficas"])
        with st.expander(f"Lámina {i + primera_libre()} · {corto(x['titulo'], 70)} ({n} gráfica{'s' * (n > 1)})", expanded=False, key=f"dis_exp_{id_}"):
            with st.container(horizontal=True, vertical_alignment="bottom"):
                k = f"dis_tit_{id_}"
                st.session_state.setdefault(k, x["titulo"])
                st.text_input("Título de la lámina", key=k, on_change=cambiar_titulo, args=(x, k))
                st.button("Subir", key=f"dis_sube_{id_}", icon=":material/arrow_upward:", disabled=i == 0,
                          on_click=mover_lamina, args=(i, -1))
                st.button("Bajar", key=f"dis_baja_{id_}", icon=":material/arrow_downward:", disabled=i == len(lista) - 1,
                          on_click=mover_lamina, args=(i, 1))
                st.button("Eliminar", key=f"dis_borra_{id_}", icon=":material/delete:", on_click=eliminar_lamina, args=(id_,))
            for j, g in enumerate(x["graficas"]):
                with st.container(horizontal=True, vertical_alignment="bottom"):
                    k = f"dis_gtit_{g['id']}"
                    st.session_state.setdefault(k, g["titulo"])
                    st.text_input(f"Gráfica {j + 1}", key=k, on_change=cambiar_titulo, args=(g, k))
                    if n > 1:
                        st.button("Antes", key=f"dis_ant_{g['id']}", icon=":material/arrow_back:", disabled=j == 0,
                                  on_click=mover_en_lamina, args=(x, j, -1))
                        st.button("Después", key=f"dis_des_{g['id']}", icon=":material/arrow_forward:", disabled=j == n - 1,
                                  on_click=mover_en_lamina, args=(x, j, 1))
                    with st.popover("Mover", icon=":material/drive_file_move:", key=f"dis_mov_{g['id']}"):
                        st.button("A una lámina nueva", key=f"dis_a0_{g['id']}", disabled=n == 1, on_click=cambiar_de_lamina, args=(x, g, 0))
                        for m, y in enumerate(lista, primera_libre()):
                            if y["id"] != id_ and _cabe(y, g):
                                st.button(f"A la lámina {m} · {corto(y['titulo'], 40)}", key=f"dis_a{y['id']}_{g['id']}",
                                          on_click=cambiar_de_lamina, args=(x, g, y["id"]))
                    st.button("Quitar", key=f"dis_quita_{g['id']}", icon=":material/close:", on_click=eliminar_de_lamina,
                              args=(x, g["id"]))


@st.fragment
def disenador(codigo: str) -> None:
    """Pestaña completa. Es un fragmento: al diseñar no se vuelve a calcular la ficha."""
    if html_graficas is None:
        st.info("Para diseñar y descargar presentaciones, instala las librerías: `pip install -r requirements.txt`")
        st.iframe(CSS_LAMINA + html_lamina(datos_lamina_1(codigo)), alt=f"Lámina de {etq_codigo(codigo)}")
        return
    if aviso := st.session_state.pop("pres_aviso", None):
        st.toast(aviso, icon=":material/check:")
    titulo_pildora("1 · Láminas de resumen")
    elegidos = st.multiselect(
        "Actividades con lámina de resumen (una lámina por código, de cualquier nivel)", list(TITULOS), key="dis_resumenes",
        select_all=False, format_func=lambda c: f"{c} — {TITULOS[c]}",
        placeholder=f"La de la barra lateral: {etq_codigo(codigo, 80)}",
        help="La presentación siempre empieza con estas láminas, en el orden en que elijas los códigos. Si no eliges ninguno, "
             "lleva la de la actividad de la barra lateral.") or [codigo]
    hermanos = [g for g in grupos_hermanos(elegidos) if len(g) > 1]
    st.toggle("Sumar las unidades económicas de los códigos del mismo padre", key="dis_sumar_ue", disabled=not hermanos,
              help="Junta en una sola lámina los códigos con el mismo padre y el mismo número de dígitos (p. ej. 3111 y 3113). El "
                   "mapa, las razones sociales y la dona de tamaño muestran la suma; el PIB y las encuestas siguen por código. Los "
                   "sectores no se suman, porque no tienen padre en el SCIAN.")
    grupos = grupos_resumen(elegidos)
    if st.session_state["dis_sumar_ue"] and hermanos:
        st.caption("Se suman en una lámina: " + "; ".join(" + ".join(g) for g in hermanos) + ".")

    titulo_pildora("2 · Agrega gráficas")
    t_comparar, t_comercio, t_ficha = st.tabs(["Comparar actividades", "Comercio exterior por códigos", "Gráficas de la ficha"])
    for pestana, dibujar in ((t_comparar, disenar_comparacion), (t_comercio, disenar_comercio), (t_ficha, partial(disenar_ficha, codigo))):
        with pestana:
            try:
                dibujar()
            except Exception as e:  # noqa: BLE001
                st.error(f"No se pudo preparar la gráfica: {e}")

    lista = laminas_pres()
    titulo_pildora("3 · Ordena y descarga")
    resumenes = [datos_lamina_1(g[0], g) for g in grupos]
    n_res, total = len(resumenes), len(resumenes) + len(lista)
    titulo = f"{TITULOS.get(elegidos[0], elegidos[0])} – {elegidos[0]}" if len(elegidos) == 1 else f"Actividades {', '.join(elegidos)}"
    archivo = "presentacion_" + "_".join(elegidos[:5]) + ("_y_mas" if len(elegidos) > 5 else "")
    with st.container(horizontal=True, vertical_alignment="center"):
        st.markdown(f"**{total} lámina{'s' * (total > 1)}**: {n_res} de resumen y {len(lista)} de gráficas")
        # Los archivos se generan al dar clic (data recibe una función), no en cada recarga
        for etiqueta, ext, mime, generar in (
                ("Descargar PowerPoint", "pptx",
                 "application/vnd.openxmlformats-officedocument.presentationml.presentation", presentacion_pptx),
                ("Descargar PDF", "pdf", "application/pdf", presentacion_pdf)):
            st.download_button(etiqueta, partial(generar, titulo, resumenes, lista, estados_lamina()), f"{archivo}.{ext}",
                               mime, key=f"descarga_{ext}", icon=":material/download:", on_click="ignore")
        if lista:
            st.button("Quitar todas las gráficas", key="dis_vaciar", icon=":material/delete:", on_click=eliminar_lamina)
    if lista:
        editor_laminas()
        st.caption("Cada lámina admite hasta 4 gráficas (2 si lleva un mapa, una dona o la IED). La presentación se pierde al "
                   "cerrar o recargar la página: descárgala antes.")
    # st.iframe y no st.html: st.html elimina los SVG (mapa y dona). Todo texto de datos va escapado en lamina.py
    st.iframe(CSS_LAMINA + "".join(map(html_lamina, resumenes)) + (html_graficas(lista, estados_lamina()) if lista else ""),
              alt=f"Vista previa de la presentación: {titulo}")


# --------------------------------------------------------------------------------------
# Selector SCIAN en cascada (como dash.py)
# --------------------------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def arbol_navegacion(ruta: str, mtime: float):
    titulos = cargar_scian(ruta, mtime)
    hijos_nav: dict[str, list[str]] = {}
    for c in titulos:
        padre = next((a for a in get_ancestros(c)[1:] if a in titulos), None)
        if padre:
            hijos_nav.setdefault(padre, []).append(c)
    sectores = sorted((c for c in titulos if nivel_de(c) == "Sector"), key=lambda c: c.replace("-", ""))
    return titulos, {k: sorted(v) for k, v in hijos_nav.items()}, sectores


ruta_scian = ubicar(RUTA_SCIAN)
if ruta_scian is None:
    st.error(f"No se encontró `{RUTA_SCIAN.as_posix()}`. Ejecuta la app desde la raíz del proyecto.")
    st.stop()
TITULOS, HIJOS_NAV, SECTORES = arbol_navegacion(str(ruta_scian), ruta_scian.stat().st_mtime)

c_l1, c_l2 = st.sidebar.columns(2)
for col, logo in ((c_l1, "logos/logo-01.png"), (c_l2, "logos/logo-02.png")):
    r = ubicar(Path(logo))
    if r is not None:
        col.image(str(r), width="stretch")

titulo_pildora("Actividad SCIAN", tamano="1.05rem", padding="4px 16px", margen="8px 0", contenedor=st.sidebar)
TODO = "— Ver nivel completo —"
NIVELES = ["sector", "subsector", "rama", "subrama", "clase"]
DIGITOS = {"sector": 2, "subsector": 3, "rama": 4, "subrama": 5, "clase": 6}
st.sidebar.caption("Solo el sector es obligatorio; deja «Ver nivel completo» para consultar "
                   "el nivel superior agregado.")
padre_nav, CODIGO = None, None
for idx, niv in enumerate(NIVELES):
    key = f"select_{niv}"
    if idx == 0:
        valores = list(SECTORES)
    else:
        if padre_nav is None:
            break
        opciones = HIJOS_NAV.get(padre_nav, [])
        if not opciones:
            break
        valores = [None] + opciones
    # Si el valor guardado ya no es hijo del nivel superior, se limpia antes de crear el widget
    if key in st.session_state and st.session_state[key] not in valores:
        st.session_state[key] = valores[0]
    elegido = st.sidebar.selectbox(f"{niv.capitalize()} ({DIGITOS[niv]} dígitos)", valores, key=key,
                                   format_func=lambda c: TODO if c is None else f"{c} — {TITULOS.get(c, c)}")
    padre_nav = elegido
    if elegido is not None:
        CODIGO = elegido

titulo_pildora("Gráficas", tamano="1.05rem", padding="4px 16px", margen="8px 0", contenedor=st.sidebar)
MODO = st.sidebar.selectbox("Transformación de las series", MODOS, key="modo")
ANIOS = st.sidebar.slider("Años a mostrar", 1, 20, 5, key="anios",
                          help="Ventana de las gráficas y tablas, terminando en el periodo de referencia de cada fuente.")

# --------------------------------------------------------------------------------------
# Tabla de fuentes: último dato cargado, última actualización y próxima publicación
#   Las fechas están en scripts/calendario_fuentes.py
# --------------------------------------------------------------------------------------
def periodo_cargado(serie: str) -> str:
    """Último periodo con dato de una fuente: AAAA/MM o AAAA/T#."""
    if serie == "IED":
        d, _ = datos_ied()
        if d is None:
            raise FileNotFoundError(RUTA_IED.as_posix())
        u = d.sort_values(["anio", "trimestre"]).iloc[-1]
        return f"{int(u['anio'])}/T{int(u['trimestre'])}"
    F = obtener(serie)
    ts = F.wide.dropna(how="all").index.max()
    return f"{ts.year}/T{ts.quarter}" if F.freq == "Q" else f"{ts.year}/{ts.month:02d}"


def tabla_fuentes() -> pd.DataFrame:
    def dia(f) -> str:
        return f"{f.day} {MESES[f.month].lower()} {f.year}"

    hoy = pd.Timestamp.now(tz="America/Mexico_City").date()
    filas = []
    for c in CALENDARIO:
        try:  # si las series de una encuesta van a distinto mes, cuenta la más atrasada
            periodo = c.get("cargada") or min(periodo_cargado(s) for s in c["series"])
        except Exception:  # noqa: BLE001  (el detalle del error sale en la ficha)
            periodo = None
        ultima, proxima = fechas_de(c, periodo)
        anio, _, sub = (periodo or "").partition("/")
        if "series" in c and periodo:
            texto = f"{sub[1:]}T {anio}" if sub.startswith("T") else f"{MESES[int(sub)]} {anio}"
        else:
            texto = periodo or "No disponible"
        filas.append({
            "Fuente": c["fuente"], "Institución": c["institucion"], "Último dato": texto,
            "Última actualización": "—" if ultima is None else dia(ultima) + (" (consulta)" if c.get("consulta") else ""),
            "Próxima actualización": "Sin fecha anunciada" if proxima is None else
                                     ("A más tardar " if c.get("limite") else "") + dia(proxima),
            "Estado": "Sin verificar" if ultima is None else
                      "Vigente a la consulta" if c.get("consulta") else
                      "Hay datos nuevos por cargar" if proxima and hoy >= proxima else "Vigente"})
    return pd.DataFrame(filas)


with st.expander("Fuentes de información y fechas de actualización", expanded=True, icon=":material/event_available:"):
    st.dataframe(tabla_fuentes(), hide_index=True, width="stretch", height="content",
                 alt="Fuentes del tablero con su último dato, última actualización y próxima publicación")
    st.caption("Última actualización = día en que la institución publicó los datos cargados. «(consulta)» = la fuente no "
               "anuncia fechas y se muestra el día en que se descargó. Próximas fechas: calendario de difusión 2027 del "
               "INEGI; para la IED, plazo de publicación de la Secretaría de Economía.")

# --------------------------------------------------------------------------------------
# Encabezado de la ficha
# --------------------------------------------------------------------------------------
cadena = list(reversed(get_ancestros(CODIGO)))
st.caption(" › ".join(f"{c} {TITULOS.get(c, c)}" for c in cadena))
titulo_pildora(TITULOS.get(CODIGO, CODIGO), tamano="2rem", padding="8px 24px", margen="0 0 16px 0")
st.markdown(badge(f"Nivel {nivel_de(CODIGO)}", "Exacto") +
            f"<span style='color:#64748B;margin-left:10px;'>Código SCIAN: <b>{CODIGO}</b></span>",
            unsafe_allow_html=True)

# --------------------------------------------------------------------------------------
# Secciones por fuente
# --------------------------------------------------------------------------------------
def diagnosticar(nombre: str, codigo: str) -> tuple[dict, bool]:
    """Fila de disponibilidad de una fuente para `codigo` y si tiene algo que mostrar."""
    fila = {"Fuente": nombre, "Disponible": "No cubre este sector", "Código mostrado": "—",
            "Nivel del dato": "—", "Tipo": "—", "Último periodo": "—"}
    try:
        F = obtener(nombre)
        clave = F.resolver(codigo)
        if clave is not None:
            s_ = F.wide[clave].dropna()
            fila.update({"Disponible": "Sí", "Código mostrado": F.etq(clave), "Nivel del dato": F.nivel(clave),
                         "Tipo": F.tipo_resolucion(codigo, clave),
                         "Último periodo": F.etiqueta_periodo(s_.index.max()) if not s_.empty else "—"})
            return fila, True
        if codigo in F.A.index:
            fila["Disponible"] = "Sin dato (ni en niveles superiores)"
    except Exception as e:  # noqa: BLE001
        fila["Disponible"] = f"Error al cargar: {e}"
    return fila, False


# Primero se evalúa la cobertura de TODAS las fuentes para el código elegido
DIAG, APLICA = [], {}
for _, fuentes in SECCIONES:
    for f in fuentes:
        fila, ok = diagnosticar(f, CODIGO)
        DIAG.append(fila)
        APLICA[f] = ok

# DENUE (aplica a todas las actividades)
try:
    anc_denue, _ = resolver_denue(CODIGO)
    disp_denue = "Sí" if anc_denue else "Sin dato (ni en niveles superiores)"
except Exception as e:  # noqa: BLE001
    anc_denue, disp_denue = None, f"Error al cargar: {e}"
DIAG.append({"Fuente": "DENUE · Establecimientos", "Disponible": disp_denue,
             "Código mostrado": f"{anc_denue} · {TITULOS.get(anc_denue, anc_denue)}" if anc_denue else "—",
             "Nivel del dato": nivel_de(anc_denue) if anc_denue else "—",
             "Tipo": ("Exacto" if anc_denue == CODIGO else "Aproximado") if anc_denue else "—",
             "Último periodo": "Corte más reciente" if anc_denue else "—"})

# Censos Económicos 2024 (personal ocupado por entidad)
try:
    anc_censos, po_censos = resolver_censos(CODIGO)
    if po_censos is None:
        disp_censos = f"No se encontró {RUTA_CENSOS_PO.as_posix()} (ejecuta scripts/censos_ue.py)"
    else:
        disp_censos = "Sí" if anc_censos else "No cubre este sector"
except Exception as e:  # noqa: BLE001
    anc_censos, disp_censos = None, f"Error al cargar: {e}"
DIAG.append({"Fuente": "Censos Económicos 2024 · Unidades económicas y personal ocupado", "Disponible": disp_censos,
             "Código mostrado": f"{anc_censos} · {TITULOS.get(anc_censos, anc_censos)}" if anc_censos else "—",
             "Nivel del dato": nivel_de(anc_censos) if anc_censos else "—",
             "Tipo": ("Exacto" if anc_censos == CODIGO else "Aproximado") if anc_censos else "—",
             "Último periodo": "2023 (Censos 2024)" if anc_censos else "—"})

# Inversión Extranjera Directa (SE · RNIE): sector, subsector y rama
try:
    df_ied, _ = datos_ied()
    if df_ied is None:
        niv_ied, disp_ied = [], f"No se encontró {RUTA_IED.as_posix()} (ejecuta scripts/ied.py)"
    else:
        niv_ied = niveles_ied(CODIGO, set(df_ied["codigo"]))
        disp_ied = "Sí" if niv_ied else "No cubre este sector"
except Exception as e:  # noqa: BLE001
    niv_ied, disp_ied = [], f"Error al cargar: {e}"
if niv_ied:
    _ult = df_ied.sort_values(["anio", "trimestre"]).iloc[-1]
DIAG.append({"Fuente": "Inversión Extranjera Directa (SE)", "Disponible": disp_ied,
             "Código mostrado": " · ".join(c for c, _ in niv_ied) if niv_ied else "—",
             "Nivel del dato": nivel_de(niv_ied[-1][0]) if niv_ied else "—",
             "Tipo": ("Exacto" if niv_ied[-1][0] == CODIGO else "Aproximado") if niv_ied else "—",
             "Último periodo": f"{int(_ult['trimestre'])}T{int(_ult['anio'])}" if niv_ied else "—"})

# Comercio exterior (Banxico): solo actividades que producen bienes
try:
    anc_comercio = resolver_comercio(CODIGO)
    disp_comercio = ("Sí" if anc_comercio else "No cubre este sector" if ubicar(RUTA_COMERCIO) else
                     f"No se encontró {RUTA_COMERCIO.as_posix()} (ejecuta scripts/comercio_exterior.py)")
except Exception as e:  # noqa: BLE001
    anc_comercio, disp_comercio = None, f"Error al cargar: {e}"
DIAG.append({"Fuente": "Comercio exterior (Banxico)", "Disponible": disp_comercio,
             "Código mostrado": f"{anc_comercio} · {TITULOS.get(anc_comercio, anc_comercio)}" if anc_comercio else "—",
             "Nivel del dato": nivel_de(anc_comercio) if anc_comercio else "—",
             "Tipo": ("Exacto" if anc_comercio == CODIGO else "Aproximado") if anc_comercio else "—",
             "Último periodo": str(max(a for a in datos_comercio()[1]["anio"].unique() if a not in PARCIAL))
             if anc_comercio else "—"})

tab_ficha, tab_internacional, tab_presentacion = st.tabs(["Ficha completa", "Comercio internacional", "Diseñador de presentación"])

with tab_ficha:
    # Resumen de cobertura: qué fuente aporta dato, a qué nivel, y cuáles no tienen
    DF_DIAG = pd.DataFrame(DIAG)
    con_dato = DF_DIAG[DF_DIAG["Disponible"] == "Sí"]
    sin_dato = DF_DIAG[DF_DIAG["Disponible"] != "Sí"]
    st.markdown(f"**{len(con_dato)} de {len(DF_DIAG)} fuentes** tienen información para "
                f"`{CODIGO}` (exacta, calculada o de un nivel superior).")
    with st.expander("📋 Cobertura de fuentes para este código", expanded=True):
        st.dataframe(DF_DIAG, hide_index=True, width="stretch")
        st.caption("Exacto = la fuente publica el código · Suma de componentes = se calcula sumando lo publicado "
                   "debajo · Tipos de obra ENEC = suma de los tipos de obra asignados · Aproximado = se muestra el "
                   "nivel superior más cercano con dato («Nivel del dato» indica de qué nivel viene).")
    if con_dato.empty:
        st.warning(f"Ninguna fuente tiene datos para {CODIGO} ni para sus niveles superiores.")
    for _, r in sin_dato.iterrows():
        if r["Disponible"].startswith("Error"):
            st.error(f"**{r['Fuente']}**: {r['Disponible']}")
        elif r["Disponible"].startswith("Sin dato"):
            st.info(f"**{r['Fuente']}** cubre este sector pero no publica datos para {CODIGO} "
                    "ni para ninguno de sus niveles superiores.")
    # Las fuentes que «No cubren este sector» solo se listan en la tabla para no saturar la ficha.

    num = 0
    for titulo, fuentes in SECCIONES:
        aplicables = [f for f in fuentes if APLICA[f]]
        if not aplicables:
            continue
        num += 1
        st.divider()
        titulo_pildora(f"{num} · {titulo}")
        for j, f in enumerate(aplicables):
            if j:
                st.markdown("<div style='margin-top:1.5rem'></div>", unsafe_allow_html=True)
            try:
                seccion_fuente(f, CODIGO, key=f"s{num}_{j}")
            except Exception as e:  # noqa: BLE001
                st.error(f"No se pudo mostrar {f}: {e}")

    if niv_ied:
        num += 1
        st.divider()
        titulo_pildora(f"{num} · Inversión Extranjera Directa")
        try:
            seccion_ied(CODIGO, key="ied")
        except Exception as e:  # noqa: BLE001
            st.error(f"No se pudo mostrar la IED: {e}")

    if anc_comercio:
        num += 1
        st.divider()
        titulo_pildora(f"{num} · Comercio exterior")
        try:
            seccion_comercio(CODIGO, key="comercio")
        except Exception as e:  # noqa: BLE001
            st.error(f"No se pudo mostrar el comercio exterior: {e}")

    if anc_censos:
        num += 1
        st.divider()
        titulo_pildora(f"{num} · Unidades económicas y personal ocupado por entidad (Censos Económicos 2024)")
        try:
            seccion_censos(CODIGO, key="censos")
        except Exception as e:  # noqa: BLE001
            st.error(f"No se pudo mostrar los Censos Económicos: {e}")

    if anc_denue:
        num += 1
        st.divider()
        titulo_pildora(f"{num} · Establecimientos (DENUE)")
        try:
            seccion_denue(CODIGO, key="denue")
        except Exception as e:  # noqa: BLE001
            st.error(f"No se pudo mostrar el DENUE: {e}")

# Después de la ficha: las secciones ya registraron sus gráficas en CATALOGO
if leer_figura is not None:
    try:
        registrar_anuales(CODIGO)
    except Exception as e:  # noqa: BLE001
        st.error(f"No se pudieron calcular los índices anuales: {e}")

with tab_internacional:
    try:
        seccion_internacional()
    except Exception as e:  # noqa: BLE001
        st.error(f"No se pudo mostrar el comercio internacional: {e}")

with tab_presentacion:
    try:
        disenador(CODIGO)
    except Exception as e:  # noqa: BLE001
        st.error(f"No se pudo mostrar la presentación: {e}")

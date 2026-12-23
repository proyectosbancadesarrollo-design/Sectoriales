"""
Exportaciones e importaciones anuales por producto (TIGIE) con las clases SCIAN a las que pertenece cada uno.

    python scripts/comercio_exterior.py     →  data/intermediate/comercio_exterior.csv

Origen:
    raw/banxico_comercio/exportaciones_AAAA-MM-DD.xlsx e importaciones_AAAA-MM-DD.xlsx (se usa el más reciente).
        Cubo de Comercio Exterior de Banxico, cifras anuales del valor en dólares, «Series por Producto»:
        Tipo Operación = Exportación o Importación, Periodos = (All); clic derecho en «Todos los productos» →
        Interacciones de datos → Explorar hasta nivel → Fracción; clic derecho → Imprimir informe → Excel.
        https://www.banxico.org.mx/CuboComercioExterior/ValorDolaresAnual/seriesproducto
    data/intermediate/tigie_scian.csv (lo genera scripts/tigie_scian.py): correlación vigente
    raw/tigie/tabla-correlacion-actualizacion-AAAA.xlsx, de 2018 a 2025: las tablas anteriores del INEGI, para los
        códigos que ya no existen. https://www.inegi.org.mx/contenidos/app/tigie/tabla-correlacion-actualizacion-AAAA.xlsx

Columnas: flujo, tigie, descripcion, clases, desde y hasta (años en que ese código estuvo vigente) y una por año, en
dólares («NA» = monto reservado; vacío = sin comercio). Fuera de su vigencia un código solo trae residuos de unos días.

`clases` son las clases SCIAN 2023 posibles, separadas por «;». El código se busca en la correlación vigente y, si no
está, en la última tabla anterior que lo tenga; esas usan el SCIAN 2013 o 2018 y se actualizan al 2023 (ver `actualizar`).
Si no está en ninguna (se publicó con menos dígitos), son todas las de su fracción, subpartida o partida. El tablero solo suma un producto a una actividad si todas sus clases posibles están en ella.
Vacío = fuera de la correlación (capítulos 98 y 99, operaciones especiales).
"""
from pathlib import Path
import warnings

import pandas as pd

ORIGEN = Path("raw/banxico_comercio")
CORRELACION = Path("data/intermediate/tigie_scian.csv")
SALIDA = Path("data/intermediate/comercio_exterior.csv")
ANTERIORES = [2022, 2021, 2020, 2019, 2018]  # tablas donde buscar los códigos que ya no existen, de la más nueva a la más vieja
DESDE = 2018  # primer año con tabla de correlación propia en el sitio del INEGI
# Año en curso: hasta qué mes llega el cubo («El reporte contempla información hasta el…») y qué parte del año es
PARCIAL = {2026: ("ene–sep", 0.75)}
# Primer año completo con cada tarifa nueva (TIGIE 2020 y 2022): los códigos cambian y puede haber productos que pasen de
# una actividad a otra. El tablero mide cuánto pesa eso en cada actividad antes de calcular tasas que crucen esos años
CAMBIOS_TARIFA = (2021, 2023)
FLUJOS = {"exportaciones": "Exportación", "importaciones": "Importación"}


def leer(flujo: str) -> pd.DataFrame:
    archivos = sorted(ORIGEN.glob(f"{flujo}_*.xlsx"))
    if not archivos:
        raise FileNotFoundError(f"Falta {ORIGEN.as_posix()}/{flujo}_AAAA-MM-DD.xlsx")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")  # el Excel de Banxico no trae estilo predeterminado
        d = pd.read_excel(archivos[-1], header=None, dtype=object, keep_default_na=False)
    if not str(d.iloc[1, 0]).endswith(f"Todas las regiones, Todos los productos, {FLUJOS[flujo]})"):
        raise ValueError(f"{archivos[-1].name} no es la consulta esperada: {d.iloc[1, 0]}")
    anios = [str(a) for a in d.iloc[3, 1:]]
    d = d.iloc[4:].set_axis(["producto"] + anios, axis=1)
    partes = d["producto"].str.split(" --- ", n=1, expand=True)
    d.insert(0, "flujo", flujo)
    d.insert(1, "tigie", partes[0].str.strip())
    d.insert(2, "descripcion", partes[1].str.strip())
    if d["tigie"].duplicated().any():
        raise ValueError(f"Hay códigos repetidos en {archivos[-1].name}")
    usar = [a for a in anios if int(a) >= DESDE]
    textos = {v for a in usar for v in d[a] if isinstance(v, str)} - {"", "NA"}
    if textos:
        raise ValueError(f"Valores inesperados en {archivos[-1].name}: {sorted(textos)[:5]}")
    d = d[(d[usar] != "").any(axis=1)]
    print(f"{archivos[-1].name}: {len(d)} productos con comercio desde {DESDE}")
    return d[["flujo", "tigie", "descripcion"] + usar]


def tabla(anio: int) -> pd.Series:
    """Código TIGIE sin puntos → clase SCIAN, según la tabla de correlación publicada ese año."""
    d = pd.read_excel(f"raw/tigie/tabla-correlacion-actualizacion-{anio}.xlsx", sheet_name="TIGIE-SCIAN", header=None,
                      skiprows=4, dtype=str)
    d = d[d[0].str.strip().str.fullmatch(r"\d{4}\.\d{2}\.\d{2}(\.\d{2})?", na=False)]
    s = pd.Series(d[3].str.strip().values, d[0].str.strip().str.replace(".", "", regex=False))
    if s.index.duplicated().any() or s.isna().any():
        raise ValueError(f"La tabla de correlación {anio} tiene códigos repetidos o sin clase")
    return s


def actualizador():
    """Función (código, clase del SCIAN 2013 o 2018) → clases del SCIAN 2023, separadas por «;».

    Las tablas 2024 (SCIAN 2018) y 2025 (SCIAN 2023) traen los mismos códigos TIGIE: comparándolas se ve a qué clase pasó
    cada producto. Se usa el cambio de los productos más parecidos (misma fracción, si no subpartida o partida)."""
    par = pd.DataFrame({"antes": tabla(2024), "despues": tabla(2025)}).dropna()
    vigentes = set(par["despues"])
    por_nivel = {n: par.groupby([par.index.str[:n], "antes"])["despues"].agg(lambda s: tuple(sorted(set(s)))).to_dict()
                 for n in (8, 6, 4)}
    general = par.groupby("antes")["despues"].agg(lambda s: tuple(sorted(set(s)))).to_dict()
    # Clases del SCIAN 2013 que ya no estaban en 2018: mismo código TIGIE en las tablas 2019 y 2020
    previo = pd.DataFrame({"antes": tabla(2019), "despues": tabla(2020)}).dropna()
    previo = previo[~previo["antes"].isin(general)].groupby("antes")["despues"].agg(lambda s: tuple(sorted(set(s)))).to_dict()

    def actualizar(codigo: str, clase: str) -> str:
        nuevas = set()
        for k in previo.get(clase, (clase,)):
            opciones = next((por_nivel[n][codigo[:n], k] for n in (8, 6, 4) if (codigo[:n], k) in por_nivel[n]), None)
            opciones = opciones or ((k,) if k in vigentes else general.get(k, (k,)))
            nuevas |= {k} if k in opciones and k in vigentes else set(opciones)
        return ";".join(sorted(nuevas))
    return actualizar


def main() -> None:
    c = pd.read_csv(CORRELACION, dtype=str, encoding="utf-8-sig")
    actualizar = actualizador()
    anteriores = {}
    for a in ANTERIORES:
        for codigo, clase in tabla(a).items():
            anteriores.setdefault(codigo, (clase, a))
    posibles = {n: c.groupby(k)["clase"].agg(lambda s: ";".join(sorted(set(s))))
                for n, k in ((10, "tigie"), (8, "fraccion"), (6, "subpartida"), (4, "partida"))}

    vigente = set(c["tigie"])

    def clases(codigo: str) -> str:
        if codigo.isdigit():
            if codigo not in vigente and codigo in anteriores:
                return actualizar(codigo, anteriores[codigo][0])
            for n, de_nivel in posibles.items():
                if len(codigo) >= n and codigo[:n] in de_nivel.index:
                    return de_nivel[codigo[:n]]
        return ""

    d = pd.concat([leer(f) for f in FLUJOS], ignore_index=True)
    d.insert(3, "clases", d["tigie"].map(clases))
    codigos = {t: set().union(*(tabla(a).index for a in anios)) for t, anios in
               (("2012", (2018, 2019, 2020)), ("2020", (2021, 2022)), ("2022", (2023, 2024, 2025)))}
    codigos["2022"] |= vigente
    antes, medio, nueva = CAMBIOS_TARIFA[0] - 1, CAMBIOS_TARIFA[1] - 1, CAMBIOS_TARIFA[1]

    def vigencia(k: str) -> tuple[int, int]:
        en = [(DESDE, antes)] * (k in codigos["2012"]) + [(antes + 1, medio)] * (k in codigos["2020"]) \
            + [(nueva, 9999)] * (k in codigos["2022"])
        return (en[0][0], en[-1][1]) if en else (DESDE, 9999)
    d.insert(4, "desde", d["tigie"].map(lambda k: vigencia(k)[0]))
    d.insert(5, "hasta", d["tigie"].map(lambda k: vigencia(k)[1]))
    # Banxico recorta las descripciones; si el código está en la correlación se usa la de la TIGIE
    d["descripcion"] = d["tigie"].map(c.set_index("tigie")["descripcion"]).fillna(d["descripcion"])
    d.to_csv(SALIDA, index=False, encoding="utf-8-sig")

    v = d.drop(columns=["tigie", "descripcion", "desde", "hasta"]).set_index(["flujo", "clases"]).apply(pd.to_numeric, errors="coerce")
    unica = v.index.get_level_values("clases").str.fullmatch(r"\d{6}")
    print("Monto visible (miles de millones de dólares) y % con una sola clase SCIAN:")
    for f in FLUJOS:
        total = v.loc[f].sum()
        parte = v[unica].loc[f].sum()
        print(f"  {f}:", {a: f"{total[a] / 1e9:.1f} ({parte[a] / total[a]:.0%})" for a in v.columns})


if __name__ == "__main__":
    main()

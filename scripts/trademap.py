"""
Exportaciones e importaciones anuales de México con el mundo por rama SCIAN, según Trade Map.

    python scripts/trademap.py     →  data/intermediate/trademap.csv

Origen:
    raw/trademap/exportaciones.xlsx e importaciones.xlsx: Trade Map (ITC), México con el mundo, todos los productos a
        6 dígitos, serie anual en miles de dólares, descargadas en Excel. https://www.trademap.org
        Para actualizar: descarga las dos tablas, guárdalas con esos nombres y vuelve a correr este script.
    data/intermediate/comercio_exterior.csv (scripts/comercio_exterior.py): monto y clase SCIAN de cada fracción (Banxico)
    data/intermediate/tigie_scian.csv (scripts/tigie_scian.py): correlación TIGIE–SCIAN del INEGI

Columnas: flujo, rama, anio, valor (dólares), repartido (la parte del valor que viene de subpartidas compartidas) y
banxico (monto visible de esa rama en Banxico, solo como referencia: el tablero avisa si Trade Map trae mucho menos).

Trade Map llega a la subpartida (6 dígitos) y la correlación usa fracciones (8 o 10). Si todas las fracciones de una
subpartida son de la misma rama, se le asigna completa. Si son de varias, se reparte con lo que pesa cada rama en Banxico:
en ese mismo año; si ahí todo está reservado, en todos los años; y si tampoco, según el número de fracciones.
El código 999999 (sin especificar) y lo que no está en la correlación no se asignan a ninguna rama.
"""
from pathlib import Path
import re

import pandas as pd

ORIGEN = Path("raw/trademap")
BANXICO = Path("data/intermediate/comercio_exterior.csv")
CORRELACION = Path("data/intermediate/tigie_scian.csv")
SALIDA = Path("data/intermediate/trademap.csv")
DESDE = 2018  # primer año con correlación propia (ver scripts/comercio_exterior.py)
FLUJOS = {"exportaciones": "exports", "importaciones": "imports"}


def leer(flujo: str) -> pd.DataFrame:
    """Subpartida × año, en dólares."""
    d = pd.read_excel(ORIGEN / f"{flujo}.xlsx", sheet_name="Data", header=None, dtype=object)
    if FLUJOS[flujo] not in str(d.iloc[0, 0]).lower():
        raise ValueError(f"{flujo}.xlsx no es la tabla esperada: {d.iloc[0, 0]}")
    fila = next(i for i in range(len(d)) if "Code" in d.iloc[i].tolist())
    columnas = d.iloc[fila].tolist()
    anios = {i: int(m.group(1)) for i, c in enumerate(columnas) if (m := re.match(r"(\d{4}) \(USD Thousand\)", str(c)))}
    if not anios:
        raise ValueError(f"{flujo}.xlsx no trae columnas «AAAA (USD Thousand)»")
    d = d.iloc[fila + 1:]
    codigo = d[columnas.index("Code")].astype(str).str.strip()
    d = d[codigo.str.fullmatch(r"\d{6}")]
    if d.empty:
        raise ValueError(f"{flujo}.xlsx no trae productos a 6 dígitos")
    d = d[list(anios)].rename(columns=anios).apply(pd.to_numeric, errors="coerce").fillna(0) * 1000
    d.index = codigo[d.index]
    if d.index.duplicated().any():
        raise ValueError(f"{flujo}.xlsx trae códigos repetidos")
    return d[[a for a in d.columns if a >= DESDE]]


def fracciones() -> pd.DataFrame:
    """Un renglón por flujo, fracción, rama y año en que el código estuvo vigente, con su monto visible en Banxico."""
    b = pd.read_csv(BANXICO, dtype=str, encoding="utf-8-sig", keep_default_na=False)
    b = b[b["tigie"].str.fullmatch(r"\d{8,10}") & (b["clases"] != "")]
    anios = [c for c in b.columns if c.isdigit()]
    b["rama"] = b["clases"].map(lambda s: sorted({c[:4] for c in s.split(";")}))
    b["n"] = b["rama"].str.len()
    b = b.explode("rama").melt(["flujo", "tigie", "rama", "n", "desde", "hasta"], anios, var_name="anio", value_name="monto")
    b["anio"] = b["anio"].astype(int)
    b = b[b["anio"].between(b["desde"].astype(int), b["hasta"].astype(int))]
    b["monto"] = pd.to_numeric(b["monto"], errors="coerce").fillna(0) / b["n"]
    return b.assign(sub=b["tigie"].str[:6])


def proporciones(b: pd.DataFrame, c: pd.DataFrame, flujo: str, subs, anio: int) -> pd.DataFrame:
    """Parte de cada subpartida que corresponde a cada rama (sub, rama, parte)."""
    b = b[b["flujo"] == flujo]
    vigentes = b[b["anio"] == anio]
    todas = pd.concat([vigentes[["sub", "tigie", "rama"]], c[["sub", "tigie", "rama"]]] if anio >= 2023 else
                      [vigentes[["sub", "tigie", "rama"]]]).drop_duplicates()
    pesos = [vigentes.groupby(["sub", "rama"])["monto"].sum(), b.groupby(["sub", "rama"])["monto"].sum(),
             todas.groupby(["sub", "rama"]).size().astype(float), b.groupby(["sub", "rama"])["tigie"].nunique().astype(float),
             c.groupby(["sub", "rama"]).size().astype(float)]
    faltan, partes = set(subs), []
    for p in pesos:
        p = p[p.index.get_level_values("sub").isin(faltan)]
        total = p.groupby("sub").transform("sum")
        p = (p / total)[total > 0]
        partes.append(p)
        faltan -= set(p.index.get_level_values("sub"))
    r = pd.concat(partes).rename("parte").reset_index()
    return r[r["parte"] > 0]


def main() -> None:
    b = fracciones()
    c = pd.read_csv(CORRELACION, dtype=str, encoding="utf-8-sig").rename(columns={"subpartida": "sub"})
    salida = []
    for flujo in FLUJOS:
        t = leer(flujo)
        for anio in t.columns:
            v = t.loc[t[anio] > 0, anio].rename("total")
            p = proporciones(b, c, flujo, v.index, anio).merge(v, left_on="sub", right_index=True)
            p["valor"] = p["parte"] * p["total"]
            p["repartido"] = p["valor"].where(p["parte"] < 1, 0)
            r = p.groupby("rama")[["valor", "repartido"]].sum().reset_index()
            bx = b[(b["flujo"] == flujo) & (b["anio"] == anio)].groupby("rama")["monto"].sum()
            r["banxico"] = r["rama"].map(bx).fillna(0)
            salida.append(r.assign(flujo=flujo, anio=anio))
            print(f"{flujo} {anio}: {v.sum() / 1e9:.1f} mmd; asignado a ramas {r['valor'].sum() / v.sum():.1%}, "
                  f"sin especificar {v.get('999999', 0) / v.sum():.1%}, repartido {r['repartido'].sum() / v.sum():.1%}")
    d = pd.concat(salida)[["flujo", "rama", "anio", "valor", "repartido", "banxico"]].round(0)
    d.to_csv(SALIDA, index=False, encoding="utf-8-sig")
    print(f"{SALIDA.as_posix()}: {len(d)} renglones, {d['rama'].nunique()} ramas")


if __name__ == "__main__":
    main()

"""
Correlación TIGIE 2022 → SCIAN México 2023 (actualización 2026).

    python scripts/tigie_scian.py     →  data/intermediate/tigie_scian.csv

Origen: raw/tigie/tabla-correlacion-actualizacion-2026.xlsx. Un renglón por código TIGIE, con su única clase SCIAN:
    tigie        código sin puntos: 10 dígitos (fracción + NICO) u 8 si la tabla lo da sin NICO
    fraccion     8 dígitos · subpartida: 6 · partida: 4 · capitulo: 2
    nico         2 dígitos, vacío si la tabla no lo da
    descripcion  texto de la TIGIE
    clase        SCIAN a 6 dígitos · subrama, rama, subsector y sector (31-33 y 48-49 agrupados, como en el tablero)
Leer siempre los códigos como texto (dtype=str): los capítulos 01 a 09 empiezan con cero.
"""
from pathlib import Path

import pandas as pd

ORIGEN = Path("raw/tigie/tabla-correlacion-actualizacion-2026.xlsx")
CATALOGO = Path("data/intermediate/scian.xlsx")
SALIDA = Path("data/intermediate/tigie_scian.csv")
RANGOS = {"31": "31-33", "32": "31-33", "33": "31-33", "48": "48-49", "49": "48-49"}


def leer(hoja: str, tigie: int, scian: int) -> pd.DataFrame:
    d = pd.read_excel(ORIGEN, sheet_name=hoja, header=None, skiprows=4, dtype=str)
    d = pd.DataFrame({"tigie": d[tigie].str.strip(), "descripcion": d[tigie + 1].str.strip(),
                      "clase": d[scian].str.strip().ffill()}).dropna(subset=["tigie"])
    es_codigo = d["tigie"].str.fullmatch(r"\d{4}\.\d{2}\.\d{2}(\.\d{2})?")
    if not es_codigo.all():
        print(f"{hoja}: se omiten {(~es_codigo).sum()} renglones que no son códigos:",
              [t[:80] for t in d.loc[~es_codigo, "tigie"].head(5)])
    return d[es_codigo].assign(tigie=lambda x: x["tigie"].str.replace(".", "", regex=False))


def main() -> None:
    t, inversa = leer("TIGIE-SCIAN", 0, 3), leer("SCIAN-TIGIE", 3, 0)
    catalogo = set(pd.read_excel(CATALOGO, dtype=str)["Codigo"].str.strip())
    con_nico = set(t.loc[t["tigie"].str.len() == 10, "tigie"].str[:8])
    problemas = {
        "códigos TIGIE repetidos": t.loc[t["tigie"].duplicated(), "tigie"].tolist(),
        "clases que no están en el catálogo SCIAN": sorted(set(t["clase"]) - catalogo),
        "pares que difieren entre las dos hojas": sorted(set(zip(t["tigie"], t["clase"]))
                                                         ^ set(zip(inversa["tigie"], inversa["clase"]))),
        "fracciones que aparecen con y sin NICO": sorted(set(t["tigie"]) & con_nico),
    }
    for que, lista in problemas.items():
        if lista:
            raise ValueError(f"{len(lista)} {que}: {lista[:10]}")

    c = t["clase"]
    t = t.assign(fraccion=t["tigie"].str[:8], nico=t["tigie"].str[8:], subpartida=t["tigie"].str[:6],
                 partida=t["tigie"].str[:4], capitulo=t["tigie"].str[:2], subrama=c.str[:5], rama=c.str[:4],
                 subsector=c.str[:3], sector=c.str[:2].replace(RANGOS))
    t = t[["tigie", "fraccion", "nico", "subpartida", "partida", "capitulo", "descripcion",
           "clase", "subrama", "rama", "subsector", "sector"]].sort_values("tigie")
    t.to_csv(SALIDA, index=False, encoding="utf-8-sig")

    print(f"{SALIDA.as_posix()}: {len(t)} códigos TIGIE ({(t['nico'] == '').sum()} sin NICO), "
          f"{t['fraccion'].nunique()} fracciones, {t['clase'].nunique()} clases SCIAN")
    print("Por sector:", t["sector"].value_counts().to_dict())
    for nivel in ("fraccion", "subpartida", "partida"):
        n = t.groupby(nivel)[["clase", "rama", "sector"]].nunique()
        print(f"{nivel}: {len(n)}; en más de una clase {(n['clase'] > 1).sum()} ({(n['clase'] > 1).mean():.1%}), "
              f"rama {(n['rama'] > 1).sum()}, sector {(n['sector'] > 1).sum()}")


if __name__ == "__main__":
    main()

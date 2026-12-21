"""
Censos Económicos 2024 · Ingresos por suministro de bienes y servicios (M000A) nacionales por código SCIAN.

Lee los CSV estatales de `raw/censos/tr_ce_*_2024.csv`, toma la fila total de cada entidad × código (sin
municipio ni estrato) y suma las 32 entidades. Lo usa la pestaña «Presentación» de v_prueba.py para las
participaciones de comercio y servicios, porque la EMEC y la EMS solo publican índices.

Ejecutar desde la raíz del proyecto:
    python scripts/censos_ingresos.py

Guarda `data/intermediate/censos_ingresos.csv`:
    CODIGO, UE, INGRESOS (millones de pesos, año 2023), ENT_OCULTAS
ENT_OCULTAS = entidades con unidades económicas pero sin ingresos publicados (confidencialidad). Si es mayor
que 0, INGRESOS subestima el nacional.
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd

RAIZ = Path(__file__).resolve().parent.parent
RUTA_RAW = RAIZ / "raw" / "censos"
RUTA_SALIDA = RAIZ / "data" / "intermediate" / "censos_ingresos.csv"
NIVELES = ["SECTOR", "SUBSECTOR", "RAMA", "SUBRAMA", "CLASE"]


def main() -> None:
    archivos = sorted(RUTA_RAW.glob("tr_ce_*_2024.csv"))
    if len(archivos) != 32:
        raise FileNotFoundError(f"Se esperaban 32 archivos tr_ce_*_2024.csv en {RUTA_RAW}; hay {len(archivos)}")
    partes = []
    for f in archivos:
        d = pd.read_csv(f, dtype=str, encoding="utf-8-sig",
                        usecols=["E03", "E04", *NIVELES, "ID_ESTRATO", "UE", "M000A"])
        d = d.apply(lambda s: s.str.strip()).replace("", pd.NA)
        partes.append(d[d["E04"].isna() & d["ID_ESTRATO"].isna()])
    d = pd.concat(partes, ignore_index=True)
    # Código = el nivel más detallado con dato en el renglón
    d["CODIGO"] = d[NIVELES[::-1]].bfill(axis=1).iloc[:, 0].fillna("TOTAL")
    d["UE"] = pd.to_numeric(d["UE"], errors="coerce").fillna(0)
    d["M000A"] = pd.to_numeric(d["M000A"], errors="coerce")
    d["OCULTA"] = d["M000A"].isna() & (d["UE"] > 0)
    out = (d.groupby("CODIGO").agg(UE=("UE", "sum"), INGRESOS=("M000A", "sum"), ENT_OCULTAS=("OCULTA", "sum"))
            .reset_index())
    out["UE"] = out["UE"].astype(int)
    out["INGRESOS"] = out["INGRESOS"].round(3)
    out.to_csv(RUTA_SALIDA, index=False, encoding="utf-8")
    print(f"{len(out):,} códigos → {RUTA_SALIDA}")


if __name__ == "__main__":
    main()

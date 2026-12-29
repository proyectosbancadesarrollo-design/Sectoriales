"""
EMEC · Gastos por consumo de bienes y servicios (índice mensual, 2018 = 100, hasta rama).

    python scripts/emec_gastos.py     →  data/intermediate/emec_gastos.xlsx

Sale de la columna K000A de data/intermediate/emec_ingresos.csv: hay que volver a correrlo cada vez que se actualice.
"""
from pathlib import Path

import pandas as pd

CARPETA = Path(__file__).resolve().parents[1] / "data" / "intermediate"


def main() -> None:
    e = pd.read_csv(CARPETA / "emec_ingresos.csv", dtype={"CODIGO_ACTIVIDAD": str, "MES": str})
    nombres = pd.read_excel(CARPETA / "emec_ipsbs.xlsx", dtype=str).drop_duplicates("Codigo").set_index("Codigo")["Indicador"]
    t = pd.DataFrame({
        "Codigo": e["CODIGO_ACTIVIDAD"], "Identacion": e["CODIGO_ACTIVIDAD"].str.len(),
        "Indicador": e["CODIGO_ACTIVIDAD"].map(nombres),
        "Periodo": e["ANIO"].astype(str) + "/" + e["MES"].str.strip().str.zfill(2), "Valor": e["K000A"]})
    base = t[t["Periodo"].str.startswith("2018/")].groupby("Codigo")["Valor"].mean()
    if t["Indicador"].isna().any() or (base - 100).abs().max() > 0.01:
        raise ValueError("Hay actividades sin nombre o K000A no promedia 100 en 2018: revisa emec_ingresos.csv")
    t.to_excel(CARPETA / "emec_gastos.xlsx", index=False)
    print(f"{len(t):,} renglones, {t['Codigo'].nunique()} actividades, hasta {t['Periodo'].max()}")


if __name__ == "__main__":
    main()

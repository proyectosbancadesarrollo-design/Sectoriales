"""
EMEC · Remuneraciones totales (índice mensual, 2018 = 100), con el formato de las demás fuentes del tablero.

    python scripts/emec_remuneraciones.py     →  data/intermediate/emec_remuneraciones.xlsx

Sale de la columna J000A de data/intermediate/emec_ingresos.csv. El archivo no trae diccionario: se comprueba que
J000A / personal ocupado total (H000A_I000A) sea la columna REMUNERACION_MEDIA. Los nombres se toman de emec_po.xlsx.
"""
from pathlib import Path

import pandas as pd

CARPETA = Path("data/intermediate")


def main() -> None:
    e = pd.read_csv(CARPETA / "emec_ingresos.csv", dtype={"CODIGO_ACTIVIDAD": str, "MES": str})
    if (e["J000A"] / e["H000A_I000A"] * 100 - e["REMUNERACION_MEDIA"]).abs().max() > 0.001:
        raise ValueError("J000A no es consistente con REMUNERACION_MEDIA: revisa las columnas de emec_ingresos.csv")
    nombres = (pd.read_excel(CARPETA / "emec_po.xlsx", dtype={"Codigo": str}).dropna(subset=["Codigo"])
                 .drop_duplicates("Codigo").set_index("Codigo")["Indicador"])
    faltan = sorted(set(e["CODIGO_ACTIVIDAD"]) - set(nombres.index))
    if faltan:
        raise ValueError(f"Sin nombre en emec_po.xlsx: {', '.join(faltan)}")
    df = pd.DataFrame({
        "Codigo": e["CODIGO_ACTIVIDAD"], "Identacion": e["CODIGO_ACTIVIDAD"].str.len(),
        "Indicador": e["CODIGO_ACTIVIDAD"].map(nombres),
        "Periodo": e["ANIO"].astype(str) + "/" + e["MES"].str.strip().str.zfill(2), "Valor": e["J000A"]})
    df.to_excel(CARPETA / "emec_remuneraciones.xlsx", index=False)
    print(f"emec_remuneraciones.xlsx: {df['Codigo'].nunique()} actividades, {df['Periodo'].min()} a "
          f"{df['Periodo'].max()}, {len(df)} registros")


if __name__ == "__main__":
    main()

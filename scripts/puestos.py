"""
Puestos de trabajo ocupados remunerados, dependientes de la razón social (INEGI, SCNM,
Cuenta de Bienes y Servicios, base 2018, serie anual 2003-2025; 2025 preliminar).

Lee   data/raw/CBS_10.csv  (descarga del BIE: "Concepto" + una columna por año)
Genera data/intermediate/puestos.csv con el formato de las demás fuentes SCIAN del tablero:
    Codigo, Identacion, Indicador, Periodo, Valor

Vínculo con el SCIAN: cada renglón trae el código al inicio ("1111 - Cultivo de …"), así que se
vincula por código. Reglas:
  * "a  PTORDRS - …" es el total nacional → Codigo vacío, Identacion 0 (raíz del árbol).
  * Se quitan las llamadas de nota ("b  11 - …" → 11).
  * 430/4300 y 460/4600 son códigos creados por el SCNM que solo repiten al sector 43 y 46 (no existen
    en el SCIAN); se descartan para que las ramas 431…, 461… usen el sector como ancestro más cercano.
  * Solo se toma el bloque en "Unidades" (el archivo repite todo en "Variación porcentual").

Ejecutar desde la raíz del proyecto:  python scripts/puestos.py
"""

from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

RAIZ = Path(__file__).resolve().parents[1]
ENTRADA = RAIZ / "data" / "raw" / "CBS_10.csv"
SALIDA = RAIZ / "data" / "intermediate" / "puestos.csv"
CATALOGO = RAIZ / "data" / "intermediate" / "scian.xlsx"

CODIGOS_SCNM = {"430", "4300", "460", "4600"}  # agregados artificiales del SCNM (= sector 43 / 46)
PATRON = re.compile(r"^(?:[a-z]\s+)?(PTORDRS|\d{2}(?:-\d{2})?|\d{3,6})\s+-\s+(.+)$")


def leer(ruta: Path = ENTRADA) -> pd.DataFrame:
    crudo = pd.read_csv(ruta, encoding="utf-8-sig", dtype=str)
    conc = crudo["Concepto"].fillna("").str.strip()
    # Bloque de niveles: entre "Unidades" y "Variación porcentual"
    ini = conc.index[conc == "Unidades"][0] + 1
    fin = conc.index[conc.str.startswith("Variación porcentual")]
    fin = fin[0] if len(fin) else len(conc)
    bloque = crudo.iloc[ini:fin].copy()

    anios = [c for c in crudo.columns if re.match(r"^\d{4}", c)]
    filas = []
    for _, r in bloque.iterrows():
        m = PATRON.match(str(r["Concepto"]).strip())
        if not m:
            continue
        cod, nom = m.groups()
        if cod in CODIGOS_SCNM:
            continue
        total = cod == "PTORDRS"
        for a in anios:
            filas.append({
                "Codigo": None if total else cod,
                "Identacion": 0 if total else (2 if "-" in cod else len(cod)),
                "Indicador": "Total nacional" if total else nom.strip(),
                "Periodo": a[:4],
                "Valor": pd.to_numeric(str(r[a]).replace(",", ""), errors="coerce"),
            })
    return pd.DataFrame(filas)


def main() -> None:
    df = leer()
    SALIDA.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(SALIDA, index=False, encoding="utf-8-sig")

    # Resumen y validaciones
    cods = df["Codigo"].dropna().unique()
    scian = pd.read_excel(CATALOGO, dtype={"Codigo": str})["Codigo"].astype(str).str.strip()
    sin_vinculo = sorted(set(cods) - set(scian), key=lambda c: c.replace("-", ""))
    por_nivel = pd.Series([len(c) if "-" not in c else 2 for c in cods]).value_counts().sort_index()
    print(f"✅ [Puestos remunerados] {len(df):,} registros → {SALIDA.relative_to(RAIZ)}")
    print(f"   Periodos: {df['Periodo'].min()}–{df['Periodo'].max()} · códigos: {len(cods)} "
          f"({', '.join(f'{n} de {k} díg.' for k, n in por_nivel.items())})")
    print(f"   Códigos sin equivalente en scian.xlsx: {sin_vinculo or 'ninguno'}")
    w = df.pivot_table(index="Periodo", columns=df["Codigo"].fillna("TOTAL"), values="Valor")
    sectores = [c for c in w.columns if c != "TOTAL" and (len(c) == 2 or "-" in c)]
    dif = (w[sectores].sum(axis=1) - w["TOTAL"]).abs().max()
    print(f"   Máx. |suma de sectores − total|: {dif:,.0f}")


if __name__ == "__main__":
    main()

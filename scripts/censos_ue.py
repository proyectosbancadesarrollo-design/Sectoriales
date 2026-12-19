"""
Censos Económicos 2024 · Unidades económicas (UE) y personal ocupado (PO) por entidad y código SCIAN.

Lee la hoja `Hoja1` de `raw/censos/CensosEconomicos.xlsx` (columnas: Entidad federativa, Sector,
Subsector, Rama, Subrama, Clase, Tamaño UE, Denominacion, UE, Personal Ocupado, PO/UE) y se queda
con la fila total de cada entidad × código (la que no tiene tamaño de UE).

Limpieza:
    * Se descartan las filas sin UE: son renglones vacíos (Tamaño UE vacío) o un bloque de Michoacán
      con las etiquetas desfasadas y sin valores.
    * Se verifica que el código de las columnas coincida con el de la Denominación.

Personal ocupado faltante (INEGI no lo publica por confidencialidad):
    * Si la entidad × código tiene PO, se usa tal cual y PO medio = PO / UE.
    * Si no lo tiene, se sube de nivel (clase → subrama → rama → subsector → sector) dentro de la
      misma entidad hasta encontrar uno con PO, y se toma su PO/UE como «personal ocupado medio».
      Si ni el sector tiene dato, se usa el PO/UE del total de la entidad (siempre publicado).
    * Estimación por ancestro = UE × personal ocupado medio del ancestro (PO_ANCESTRO).
    * Cuadre nacional: si INEGI publica el PO nacional del código, el faltante (nacional − entidades
      publicadas) se reparte entre las entidades ocultas en proporción a su estimación por ancestro
      (PO = PO_ANCESTRO × FACTOR_CUADRE), de modo que la suma de entidades da el nacional publicado.
      Sin nacional publicado se queda la estimación por ancestro.
    * PO_MEDIO = PO / UE ya con el cuadre.

Ejecutar desde la raíz del proyecto (cierra el Excel antes, o se lee una copia temporal):
    python scripts/censos_ue.py

Guarda `data/intermediate/censos_ue_po.csv` con una fila por entidad (E03, '00' = nacional) × código:
    E03, ENTIDAD, NIVEL, SECTOR…CLASE, CODIGO, TITULO, UE, PO_INEGI, PO_MEDIO_ANC, NIVEL_PO_MEDIO,
    CODIGO_PO_MEDIO, IMPUTADO, PO_ANCESTRO, PO, FACTOR_CUADRE, CUADRADO, PO_MEDIO
"""

from __future__ import annotations

import shutil
import tempfile
from pathlib import Path

import numpy as np
import pandas as pd

RAIZ = Path(__file__).resolve().parent.parent
RUTA_EXCEL = RAIZ / "raw" / "censos" / "CensosEconomicos.xlsx"
HOJA = "Hoja1"
RUTA_SALIDA = RAIZ / "data" / "intermediate" / "censos_ue_po.csv"

NIVELES = ["SECTOR", "SUBSECTOR", "RAMA", "SUBRAMA", "CLASE"]
COLUMNAS = ["ENT", *NIVELES, "TAMANO", "DENOMINACION", "UE", "PO", "PO_UE"]
COLS_TEXTO = ["E03", "ENTIDAD", "NIVEL", "CODIGO", "TITULO", "NIVEL_PO_MEDIO", "CODIGO_PO_MEDIO"]
CLAVES_ENTIDAD = [f"{i:02d}" for i in range(1, 33)]
CODIGO_TOTAL = "TOTAL"


# --------------------------------------------------------------------------------------
# Construcción
# --------------------------------------------------------------------------------------
def leer_excel(ruta: Path = RUTA_EXCEL) -> pd.DataFrame:
    """Lee Hoja1. Si el archivo está abierto en Excel (bloqueado), lee una copia temporal."""
    try:
        return pd.read_excel(ruta, sheet_name=HOJA, dtype=object)
    except PermissionError:
        with tempfile.TemporaryDirectory() as tmp:
            copia = Path(tmp) / ruta.name
            shutil.copy2(ruta, copia)
            return pd.read_excel(copia, sheet_name=HOJA, dtype=object)


def construir_base(crudo: pd.DataFrame) -> pd.DataFrame:
    """Una fila por entidad × código (fila total, sin tamaño de UE), con UE y PO publicados."""
    df = crudo.copy()
    df.columns = COLUMNAS
    df["UE"] = pd.to_numeric(df["UE"], errors="coerce")
    df["PO"] = pd.to_numeric(df["PO"], errors="coerce")
    df = df[df["UE"].notna()]                                   # renglones vacíos o desfasados
    df = df[df["TAMANO"].astype(str).str.strip() == ""].copy()  # solo la fila total del código

    for c in NIVELES:  # 'Sector 31-33' -> '31-33'
        df[c] = df[c].astype("string").str.replace(r"^\s*\D+\s+", "", regex=True).str.strip()
    df["NIVEL"] = CODIGO_TOTAL
    df["CODIGO"] = CODIGO_TOTAL
    for c in NIVELES:
        m = df[c].notna()
        df.loc[m, "NIVEL"] = c
        df.loc[m, "CODIGO"] = df.loc[m, c]

    den = df["DENOMINACION"].astype(str).str.strip()
    cod_den = den.str.extract(r"^(?:Sector|Subsector|Rama|Subrama|Clase)\s+([\d-]+)")[0]
    malos = cod_den.notna() & (cod_den != df["CODIGO"])
    if malos.any():
        raise ValueError(f"{malos.sum()} filas con código distinto al de la Denominación:\n"
                         f"{df.loc[malos, ['ENT', 'CODIGO', 'DENOMINACION']].head()}")
    df["TITULO"] = np.where(cod_den.notna(),
                            den.str.replace(r"^\S+\s+[\d-]+\s*", "", regex=True), den)

    df["E03"] = df["ENT"].astype(str).str.extract(r"^(\d{2})")[0]
    df["ENTIDAD"] = df["ENT"].astype(str).str.replace(r"^\d{2}\s*", "", regex=True).str.strip()
    out = df[["E03", "ENTIDAD", "NIVEL", *NIVELES, "CODIGO", "TITULO", "UE", "PO"]]
    out = out.rename(columns={"PO": "PO_INEGI"}).reset_index(drop=True)
    dup = out.duplicated(["E03", "CODIGO"])
    if dup.any():
        raise ValueError(f"Hay entidad × código duplicados:\n{out[dup].head()}")
    return out


def ancestros(fila: pd.Series) -> list[tuple[str, str]]:
    """(nivel, código) del propio código y de sus niveles superiores, del más fino al sector."""
    hasta = NIVELES.index(fila["NIVEL"]) if fila["NIVEL"] in NIVELES else -1
    return [(n, fila[n]) for n in reversed(NIVELES[:hasta + 1])]


def imputar(base: pd.DataFrame, verbose: bool = True) -> pd.DataFrame:
    """PO medio (PO/UE) y PO estimado donde INEGI no publica personal ocupado."""
    b = base.copy()
    con_po = b["PO_INEGI"].notna() & (b["UE"] > 0)
    medio = (b.loc[con_po].set_index(["E03", "CODIGO"])["PO_INEGI"]
             / b.loc[con_po].set_index(["E03", "CODIGO"])["UE"]).to_dict()

    res_medio, res_nivel, res_cod = [], [], []
    for _, f in b.iterrows():
        cadena = ancestros(f) + [(CODIGO_TOTAL, CODIGO_TOTAL)]  # el total de la entidad siempre tiene PO
        nivel, cod = next(((n, c) for n, c in cadena if (f["E03"], c) in medio), (None, None))
        res_medio.append(medio.get((f["E03"], cod), np.nan))
        res_nivel.append(nivel)
        res_cod.append(cod)

    b["PO_MEDIO_ANC"] = res_medio
    b["NIVEL_PO_MEDIO"] = res_nivel
    b["CODIGO_PO_MEDIO"] = res_cod
    b["IMPUTADO"] = b["PO_INEGI"].isna()
    b["PO_ANCESTRO"] = np.where(b["IMPUTADO"], b["UE"] * b["PO_MEDIO_ANC"], np.nan)
    b["PO"] = b["PO_INEGI"].where(~b["IMPUTADO"], b["PO_ANCESTRO"])
    b = cuadrar_nacional(b)
    b["PO_MEDIO"] = np.where(b["UE"] > 0, b["PO"] / b["UE"].where(b["UE"] > 0), np.nan)
    if verbose:
        imp = b[b["IMPUTADO"]]
        print(f"Filas: {len(b):,} · sin PO publicado: {len(imp):,}")
        print("  PO medio tomado del nivel:", imp["NIVEL_PO_MEDIO"].value_counts().to_dict())
        print(f"  Ajustadas al nacional publicado: {imp['CUADRADO'].sum():,} de {len(imp):,}")
    return b


def cuadrar_nacional(b: pd.DataFrame) -> pd.DataFrame:
    """Ajusta las estimaciones de las entidades para que cuadren con el PO nacional publicado.

    Para cada código con PO nacional publicado (fila E03 '00') y entidades sin PO:
        faltante = PO nacional − suma del PO publicado de las entidades
        factor   = faltante / suma de las estimaciones por ancestro de las entidades ocultas
        PO       = estimación por ancestro × factor
    Así las entidades ocultas suman exactamente el faltante. Sin nacional publicado se queda el ancestro.
    """
    b = b.copy()
    b["FACTOR_CUADRE"] = np.nan
    b["CUADRADO"] = False
    nac = b.loc[(b["E03"] == "00") & b["PO_INEGI"].notna()].set_index("CODIGO")["PO_INEGI"]
    ent = b[(b["E03"] != "00") & b["CODIGO"].isin(nac.index)]
    pub = ent.groupby("CODIGO")["PO_INEGI"].sum()
    oc = ent[ent["IMPUTADO"] & (ent["UE"] > 0)]
    est = oc.groupby("CODIGO")["PO_ANCESTRO"].sum()
    ue_oc = oc.groupby("CODIGO")["UE"].sum()
    faltante = (nac.reindex(est.index) - pub.reindex(est.index).fillna(0)).clip(lower=0)
    factor = faltante / est.where(est > 0)
    idx = oc.index
    cod = b.loc[idx, "CODIGO"]
    f = cod.map(factor)
    # Si el ancestro estimó 0 para todas las ocultas, el faltante se reparte según las UE.
    por_ue = cod.map(faltante / ue_oc) * b.loc[idx, "UE"]
    b.loc[idx, "PO"] = np.where(f.notna(), b.loc[idx, "PO_ANCESTRO"] * f, por_ue)
    b.loc[idx, "FACTOR_CUADRE"] = f
    b.loc[idx, "CUADRADO"] = True
    return b


# --------------------------------------------------------------------------------------
# Lectura y consultas
# --------------------------------------------------------------------------------------
def cargar_base(ruta: Path = RUTA_SALIDA) -> pd.DataFrame:
    """Lee la base ya generada (códigos como texto)."""
    b = pd.read_csv(ruta, dtype={c: "string" for c in COLS_TEXTO + NIVELES})
    b["IMPUTADO"] = b["IMPUTADO"].astype(bool)
    if "CUADRADO" in b:
        b["CUADRADO"] = b["CUADRADO"].fillna(False).astype(bool)
    else:  # base generada antes del cuadre nacional
        b["CUADRADO"] = False
    return b


def por_entidad(base: pd.DataFrame, codigo: str) -> pd.DataFrame:
    """UE, PO y PO medio de un código en las 32 entidades (UE = 0 donde no hay registros)."""
    cols = ["E03", "UE", "PO_INEGI", "PO", "PO_MEDIO", "NIVEL_PO_MEDIO", "CODIGO_PO_MEDIO", "IMPUTADO", "CUADRADO"]
    r = base.loc[base["CODIGO"] == codigo, cols].set_index("E03").reindex(CLAVES_ENTIDAD)
    r["SIN_REGISTRO"] = r["UE"].isna() | (r["UE"] == 0)
    r[["UE", "PO"]] = r[["UE", "PO"]].fillna(0)
    r["IMPUTADO"] = r["IMPUTADO"].fillna(False).astype(bool) & ~r["SIN_REGISTRO"]
    r["CUADRADO"] = r["CUADRADO"].fillna(False).astype(bool) & r["IMPUTADO"]
    return r.reset_index()


# --------------------------------------------------------------------------------------
def main() -> None:
    print(f"Leyendo {RUTA_EXCEL.name} · {HOJA}…")
    base = construir_base(leer_excel())
    print(f"Base: {len(base):,} entidad × código · entidades: {base['E03'].nunique()}")
    base = imputar(base)
    RUTA_SALIDA.parent.mkdir(parents=True, exist_ok=True)
    base.to_csv(RUTA_SALIDA, index=False, encoding="utf-8")
    print(f"Guardado: {RUTA_SALIDA}")


if __name__ == "__main__":
    main()

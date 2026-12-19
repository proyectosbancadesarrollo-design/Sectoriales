"""
Censos Económicos 2024 · Personal ocupado total (H001A) por entidad federativa y actividad SCIAN.

Misma lógica que raw/censos/censos.ipynb, empaquetada para reutilizarla:
    * Lee los 32 CSV `raw/censos/tr_ce_<entidad>_2024.csv` y el catálogo `raw/censos/scian.xlsx`.
    * Se queda con el nivel estatal (E04 vacío) y sin estrato (ID_ESTRATO vacío): una fila por
      entidad × código SCIAN (sector, subsector, rama, subrama o clase) más el TOTAL DE SECTOR.
    * Estima los datos que INEGI no publica (H001A vacío) para que los hijos siempre sumen al padre:
        1) mínimos de abajo hacia arriba (un nodo sin dato vale al menos lo que suman sus
           descendientes con dato);
        2) reparto de arriba hacia abajo: cada hijo sin dato recibe su mínimo y el sobrante se
           divide en partes iguales entre los hijos sin dato.
    * Guarda `data/intermediate/censos_po.csv`.

Ejecutar desde la raíz del proyecto:
    python scripts/censos_po.py

Uso desde otro script / notebook:
    from scripts.censos_po import cargar_base, consulta, desglose, por_entidad
    po = cargar_base()                     # lee data/intermediate/censos_po.csv
    por_entidad(po, "21")                  # H001A de Minería en las 32 entidades
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd

RAIZ = Path(__file__).resolve().parent.parent
CARPETA_RAW = RAIZ / "raw" / "censos"
RUTA_SALIDA = RAIZ / "data" / "intermediate" / "censos_po.csv"

COLS_ID = ["E03", "E04", "SECTOR", "SUBSECTOR", "RAMA", "SUBRAMA", "CLASE", "ID_ESTRATO", "CODIGO"]
NIVELES = ["SECTOR", "SUBSECTOR", "RAMA", "SUBRAMA", "CLASE"]
PADRE_DE = {"SECTOR": "TOTAL", "SUBSECTOR": "SECTOR", "RAMA": "SUBSECTOR",
            "SUBRAMA": "RAMA", "CLASE": "SUBRAMA"}
CODIGO_TOTAL = "TOTAL DE SECTOR"
COLS_TEXTO = ["E03", "ENTIDAD", "NIVEL"] + NIVELES + ["CODIGO", "TITULO"]
CLAVES_ENTIDAD = [f"{i:02d}" for i in range(1, 33)]


# --------------------------------------------------------------------------------------
# Construcción
# --------------------------------------------------------------------------------------
def leer_censos(carpeta: Path = CARPETA_RAW) -> pd.DataFrame:
    """Apila los CSV de los Censos Económicos 2024 (uno por entidad)."""
    archivos = sorted(carpeta.glob("tr_ce_*_2024.csv"))
    if not archivos:
        raise FileNotFoundError(f"No hay archivos tr_ce_*_2024.csv en {carpeta}")
    dfs = []
    for f in archivos:
        tmp = pd.read_csv(f, usecols=COLS_ID + ["H001A"], dtype={c: "string" for c in COLS_ID})
        for c in COLS_ID:  # quitar espacios sobrantes en los códigos ('11 ' -> '11')
            tmp[c] = tmp[c].str.strip()
        tmp.insert(0, "ENTIDAD", f.stem.split("_")[2])  # ags, bc, cdmx...
        dfs.append(tmp)
    return pd.concat(dfs, ignore_index=True)


def leer_scian(ruta: Path = CARPETA_RAW / "scian.xlsx") -> pd.DataFrame:
    scian = pd.read_excel(ruta, dtype=str)
    scian.columns = ["CODIGO", "TITULO"]
    scian["CODIGO"] = scian["CODIGO"].str.strip()
    return scian


def construir_base(df: pd.DataFrame, scian: pd.DataFrame) -> pd.DataFrame:
    """Nivel estatal sin estrato, con NIVEL y TITULO."""
    po = df[df["E04"].isna() & df["ID_ESTRATO"].isna()].copy()
    po["NIVEL"] = "TOTAL"
    for c in NIVELES:
        po.loc[po[c].notna(), "NIVEL"] = c
    po = po.merge(scian, on="CODIGO", how="left", validate="many_to_one")
    po.loc[po["NIVEL"] == "TOTAL", "TITULO"] = "Total de la entidad"
    po = po[COLS_TEXTO + ["H001A"]].reset_index(drop=True)
    assert not po.duplicated(["E03", "CODIGO"]).any(), "Hay entidad × código duplicados"
    assert po["TITULO"].notna().all(), "Hay códigos sin título SCIAN"
    return po


def codigo_padre(filas: pd.DataFrame, hijo: str) -> pd.Series:
    """Código del padre de cada fila del nivel `hijo`."""
    p = PADRE_DE[hijo]
    if p == "TOTAL":
        return pd.Series(CODIGO_TOTAL, index=filas.index, dtype="string")
    return filas[p]


def imputar(po: pd.DataFrame, verbose: bool = True) -> pd.DataFrame:
    """Estima H001A donde INEGI no publica dato (mínimos + reparto). Agrega H001A_INEGI e IMPUTADO."""
    po = po.copy()
    po["H001A_INEGI"] = po["H001A"]
    po["IMPUTADO"] = po["H001A"].isna()
    sin_dato = po["IMPUTADO"]

    # 1) Mínimos, de abajo hacia arriba
    po["MINIMO"] = po["H001A_INEGI"]
    po.loc[sin_dato & (po["NIVEL"] == "CLASE"), "MINIMO"] = 0
    hijo_de = {padre: hijo for hijo, padre in PADRE_DE.items()}
    for nivel in ["SUBRAMA", "RAMA", "SUBSECTOR", "SECTOR"]:
        filas = po.loc[po["NIVEL"] == hijo_de[nivel]]
        suma = (filas.assign(PADRE=codigo_padre(filas, hijo_de[nivel]))
                     .groupby(["E03", "PADRE"])["MINIMO"].sum())
        m = sin_dato & (po["NIVEL"] == nivel)
        llaves = pd.MultiIndex.from_frame(po.loc[m, ["E03", "CODIGO"]])
        po.loc[m, "MINIMO"] = suma.reindex(llaves).fillna(0).to_numpy()

    # 2) Reparto, de arriba hacia abajo
    for hijo in NIVELES:
        filas = po.loc[po["NIVEL"] == hijo].assign(PADRE=lambda d: codigo_padre(d, hijo))
        filas["CON_DATO"] = filas["H001A_INEGI"].fillna(0)
        filas["MIN_SIN_DATO"] = filas["MINIMO"].where(filas["IMPUTADO"], 0)
        resumen = filas.groupby(["E03", "PADRE"]).agg(
            con_dato=("CON_DATO", "sum"), min_sin_dato=("MIN_SIN_DATO", "sum"),
            n_sin_dato=("IMPUTADO", "sum"))
        padres = po.loc[po["NIVEL"] == PADRE_DE[hijo]].set_index(["E03", "CODIGO"])["H001A"]
        padres.index.names = ["E03", "PADRE"]
        resumen["sobrante"] = padres - resumen["con_dato"] - resumen["min_sin_dato"]
        resumen["extra"] = resumen["sobrante"] / resumen["n_sin_dato"]

        m = sin_dato & (po["NIVEL"] == hijo)
        extra = filas.loc[m[m].index].join(resumen["extra"], on=["E03", "PADRE"])["extra"]
        po.loc[m, "H001A"] = po.loc[m, "MINIMO"] + extra
        if verbose:
            print(f"{hijo:>9}: {m.sum():>6} imputados")

    po = po.drop(columns="MINIMO")
    assert po["H001A"].notna().all(), "Quedaron valores sin imputar"
    assert (po["H001A"] >= -1e-9).all(), "Hay valores negativos"
    return po


def suma_hijos(po: pd.DataFrame, hijo: str, col: str = "H001A") -> pd.DataFrame:
    """Suma `col` de los hijos del nivel `hijo` y la compara con su padre."""
    filas = po.loc[po["NIVEL"] == hijo]
    hijos = (filas.assign(PADRE=codigo_padre(filas, hijo))
                  .groupby(["E03", "PADRE"])
                  .agg(hijos=(col, "sum"), hijos_sin_dato=(col, lambda x: x.isna().sum()))
                  .reset_index().rename(columns={"PADRE": "CODIGO"}))
    padres = (po.loc[po["NIVEL"] == PADRE_DE[hijo], ["E03", "CODIGO", col]]
                .rename(columns={col: "padre"}))
    out = padres.merge(hijos, on=["E03", "CODIGO"], how="left")
    out["dif"] = out["padre"] - out["hijos"]
    return out


def comprobar(po: pd.DataFrame, verbose: bool = True) -> bool:
    """True si en todos los niveles los hijos suman exactamente al padre."""
    ok = True
    for hijo in NIVELES:
        r = suma_hijos(po, hijo)
        malos = (r["dif"].abs() > 1e-6).sum()
        ok &= malos == 0
        if verbose:
            print(f"{hijo:>9} -> {PADRE_DE[hijo]:<9}  padres: {len(r):>6}  no cuadran: {malos}")
    return bool(ok)


# --------------------------------------------------------------------------------------
# Lectura y consultas
# --------------------------------------------------------------------------------------
def cargar_base(ruta: Path = RUTA_SALIDA) -> pd.DataFrame:
    """Lee la base ya generada (códigos como texto)."""
    po = pd.read_csv(ruta, dtype={c: "string" for c in COLS_TEXTO})
    po["IMPUTADO"] = po["IMPUTADO"].astype(bool)
    return po


def consulta(po: pd.DataFrame, e03=None, nivel: str | None = None, codigo: str | None = None) -> pd.DataFrame:
    """Filtra por entidad (clave o lista), nivel y/o código SCIAN (trae el código y lo que cuelga de él)."""
    r = po
    if e03 is not None:
        r = r[r["E03"].isin([e03] if isinstance(e03, str) else e03)]
    if nivel is not None:
        r = r[r["NIVEL"] == nivel]
    if codigo is not None:
        r = r[(r[NIVELES] == codigo).any(axis=1)]
    return r


def desglose(po: pd.DataFrame, e03: str, codigo: str | None = None, hasta: str = "CLASE") -> pd.DataFrame:
    """Árbol de una actividad en una entidad, ordenado por código y con sangría por nivel."""
    orden = ["TOTAL"] + NIVELES
    r = consulta(po, e03=e03, codigo=codigo)
    r = r[r["NIVEL"].map(orden.index) <= orden.index(hasta)]
    r = r.sort_values("CODIGO", key=lambda s: s.where(s != CODIGO_TOTAL, ""))
    prof = r["NIVEL"].map(orden.index)
    sangria = (prof - prof.min()).map(lambda n: " " * 4 * n)
    return pd.DataFrame({
        "CODIGO": sangria + r["CODIGO"], "TITULO": r["TITULO"], "NIVEL": r["NIVEL"],
        "H001A_INEGI": r["H001A_INEGI"], "H001A": r["H001A"],
        "IMPUTADO": r["IMPUTADO"].map({True: "sí", False: ""}),
    }).reset_index(drop=True)


def por_entidad(po: pd.DataFrame, codigo: str) -> pd.DataFrame:
    """H001A de un código SCIAN en las 32 entidades (0 donde la entidad no tiene registros)."""
    r = po.loc[po["CODIGO"] == codigo, ["E03", "H001A", "H001A_INEGI", "IMPUTADO"]].set_index("E03")
    r = r.reindex(CLAVES_ENTIDAD)
    r["SIN_REGISTRO"] = r["H001A"].isna()
    r["H001A"] = r["H001A"].fillna(0)
    r["IMPUTADO"] = r["IMPUTADO"].fillna(False).astype(bool)
    return r.reset_index()


# --------------------------------------------------------------------------------------
def main() -> None:
    print("Leyendo Censos Económicos 2024…")
    df = leer_censos()
    po = construir_base(df, leer_scian())
    print(f"Base estatal: {len(po):,} filas")
    po = imputar(po)
    if not comprobar(po):
        raise SystemExit("Las agregaciones no cuadran; no se guarda la base.")
    RUTA_SALIDA.parent.mkdir(parents=True, exist_ok=True)
    po.to_csv(RUTA_SALIDA, index=False, encoding="utf-8")
    print(f"Guardado: {RUTA_SALIDA} ({po['IMPUTADO'].sum():,} valores imputados)")


if __name__ == "__main__":
    main()

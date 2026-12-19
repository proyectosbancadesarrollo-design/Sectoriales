"""
Inversión Extranjera Directa (IED) por actividad económica · Secretaría de Economía (RNIE).

Lee   data/raw/2026_3T_Flujos_EF_OR_11A.xlsx, hoja «EF por Actividad Económica»
Genera data/intermediate/ied.csv (formato largo, nacional):
    codigo, nivel, nombre, anio, trimestre, valor_acum_mdd, valor_mdd, n_confidencial

Estructura del archivo (verificada):
  * Flujos trimestrales ACUMULADOS desde el inicio de cada año, millones de dólares corrientes,
    "cifras originalmente publicadas al cierre de cada trimestre" (cada trimestre es la cifra de su
    publicación original, no se revisa). SCIAN 2023.
  * Columnas: 3T2023 … 3T2026 (la hoja por actividad empieza en 3T2023, cuando se adoptó el SCIAN 2023).
  * Renglones: «Total general» y, por cada entidad federativa, sector (2 díg., con 31-33 y 48-49 agrupados),
    subsector (3), rama (4) y unos pocos de 5 dígitos. NO hay bloque nacional por actividad: el dato
    nacional se obtiene sumando las 32 entidades.
  * «C» = cifra confidencial (art. 31 LIE). Se cuenta como 0, por eso la suma de entidades/componentes
    puede quedar por debajo del total publicado (se reporta la diferencia).

Columnas de salida:
  valor_acum_mdd  acumulado enero–trimestre del año (como viene en el archivo).
  valor_mdd       flujo del trimestre (diferencia de acumulados dentro del año). En 2023 solo existe el
                  4T (4T − 3T); 1T–3T de 2023 no se pueden separar (queda vacío).
  n_confidencial  número de celdas «C» (entidades) en ese código y trimestre.
  codigo «00»     total nacional («Total general»).

Ejecutar desde la raíz del proyecto:  python scripts/ied.py
"""

from __future__ import annotations

import re
from pathlib import Path

import numpy as np
import pandas as pd

RAIZ = Path(__file__).resolve().parents[1]
ENTRADA = RAIZ / "data" / "raw" / "2026_3T_Flujos_EF_OR_11A.xlsx"
HOJA = "EF por Actividad Económica"
SALIDA = RAIZ / "data" / "intermediate" / "ied.csv"
CATALOGO = RAIZ / "data" / "intermediate" / "scian.xlsx"

TOTAL = "00"
NIVELES = {2: "Sector", 3: "Subsector", 4: "Rama", 5: "Subrama", 6: "Clase"}
PATRON = re.compile(r"^\s*(\d{2}-\d{2}|\d{2,6})\s+(.+?)\s*$")
FUENTE = ("Fuente: Secretaría de Economía, Registro Nacional de Inversiones Extranjeras (RNIE). Flujos de IED "
          "por actividad económica (SCIAN 2023), cifras originalmente publicadas al cierre de cada trimestre.")


def nivel_ied(codigo: str) -> str:
    if codigo == TOTAL:
        return "Total"
    return "Sector" if "-" in codigo else NIVELES[len(codigo)]


def leer(ruta: Path = ENTRADA) -> pd.DataFrame:
    crudo = pd.read_excel(ruta, sheet_name=HOJA, header=None)
    anios = pd.to_numeric(crudo.iloc[2, 1:], errors="coerce").ffill().astype(int)
    trims = pd.to_numeric(crudo.iloc[3, 1:], errors="coerce").astype(int)
    columnas = list(zip(anios, trims))

    filas = []
    for i in range(4, len(crudo)):
        etiqueta = crudo.iloc[i, 0]
        if pd.isna(etiqueta):
            break  # fin del cuadro: siguen las notas al pie
        etiqueta = str(etiqueta).strip()
        if etiqueta == "Total general":
            codigo, nombre = TOTAL, "Total nacional"
        else:
            m = PATRON.match(etiqueta)
            if not m:  # renglón de entidad federativa
                continue
            codigo, nombre = m.groups()
        for (a, t), v in zip(columnas, crudo.iloc[i, 1:]):
            conf = isinstance(v, str) and v.strip().upper() == "C"
            filas.append((codigo, nombre, a, t, 0.0 if conf else pd.to_numeric(v, errors="coerce"), int(conf)))
    largo = pd.DataFrame(filas, columns=["codigo", "nombre", "anio", "trimestre", "valor_acum_mdd",
                                         "n_confidencial"])
    nombres = largo.drop_duplicates("codigo").set_index("codigo")["nombre"]
    nac = (largo.groupby(["codigo", "anio", "trimestre"], as_index=False)
           .agg(valor_acum_mdd=("valor_acum_mdd", "sum"), n_confidencial=("n_confidencial", "sum")))
    nac["nombre"] = nac["codigo"].map(nombres)
    nac["nivel"] = nac["codigo"].map(nivel_ied)
    nac = nac.sort_values(["codigo", "anio", "trimestre"]).reset_index(drop=True)
    # Flujo del trimestre = acumulado − acumulado del trimestre previo del mismo año (1T = su acumulado)
    previo = nac.groupby(["codigo", "anio"])["valor_acum_mdd"].shift(1)
    nac["valor_mdd"] = np.where(nac["trimestre"] == 1, nac["valor_acum_mdd"], nac["valor_acum_mdd"] - previo)
    return nac[["codigo", "nivel", "nombre", "anio", "trimestre", "valor_acum_mdd", "valor_mdd", "n_confidencial"]]


# --------------------------------------------------------------------------------------
# Acumulado de un periodo (lo usa también v_prueba.py)
# --------------------------------------------------------------------------------------
def acumulados(df: pd.DataFrame) -> dict[tuple[str, int, int], float]:
    return {(c, a, t): v for c, a, t, v in df[["codigo", "anio", "trimestre", "valor_acum_mdd"]]
            .itertuples(index=False)}


def monto_periodo(acum: dict, codigo: str, ini: tuple[int, int], fin: tuple[int, int]) -> float:
    """IED acumulada de `codigo` desde el trimestre `ini` (año, trim) hasta `fin`, inclusive.
    Para cada año: acumulado al trimestre final − acumulado al trimestre previo al inicial (0 si inicia en 1T).
    Devuelve NaN si falta algún acumulado necesario (p. ej. iniciar en 2T o 3T de 2023)."""
    (a0, t0), (a1, t1) = ini, fin
    total = 0.0
    for a in range(a0, a1 + 1):
        q_ini = t0 if a == a0 else 1
        q_fin = t1 if a == a1 else 4
        hasta = acum.get((codigo, a, q_fin), np.nan)
        desde = 0.0 if q_ini == 1 else acum.get((codigo, a, q_ini - 1), np.nan)
        if pd.isna(hasta) or pd.isna(desde):
            return np.nan
        total += hasta - desde
    return total


def periodo_valido(acum: dict, ini: tuple[int, int], fin: tuple[int, int]) -> bool:
    return pd.notna(monto_periodo(acum, TOTAL, ini, fin))


# --------------------------------------------------------------------------------------
# Verificaciones
# --------------------------------------------------------------------------------------
def padre(codigo: str) -> str:
    if nivel_ied(codigo) == "Sector":
        return TOTAL
    if len(codigo) == 3 and codigo[:2] in ("31", "32", "33", "48", "49"):
        return {"3": "31-33", "4": "48-49"}[codigo[0]]
    return codigo[:-1] if len(codigo) > 3 else (codigo[:2] if len(codigo) == 3 else TOTAL)


def verificar(df: pd.DataFrame) -> None:
    w = df.pivot_table(index="codigo", columns=["anio", "trimestre"], values="valor_acum_mdd")
    cods = [c for c in w.index if c != TOTAL]
    hijos = pd.Series({c: padre(c) for c in cods})
    print("\nDiferencia (padre publicado − suma de hijos), mdd acumulados; se debe a cifras «C»:")
    for niv, lon in (("sectores vs total", None), ("subsectores vs sector", 3), ("ramas vs subsector", 4)):
        sel = hijos[[nivel_ied(c) == "Sector" for c in hijos.index]] if lon is None else \
            hijos[[("-" not in c and len(c) == lon) for c in hijos.index]]
        suma = w.loc[sel.index].groupby(sel.values).sum()
        dif = (w.loc[suma.index] - suma)
        print(f"  {niv:24s} máx |dif| = {dif.abs().max().max():9.1f}   padres con dif > 1 mdd en algún "
              f"trimestre: {(dif.abs() > 1).any(axis=1).sum()} de {len(suma)}")
    tot = w.loc[TOTAL]
    sec = w.loc[[c for c in cods if nivel_ied(c) == "Sector"]].sum()
    print("\nTotal publicado vs suma de sectores por trimestre:")
    print(pd.DataFrame({"total": tot, "suma_sectores": sec, "dif": tot - sec,
                        "pct_cubierto": sec / tot * 100}).round(1).to_string())


def sin_catalogo(df: pd.DataFrame) -> list[str]:
    cat = pd.read_excel(CATALOGO, dtype={"Codigo": str})["Codigo"].astype(str).str.strip()
    return sorted(set(df["codigo"]) - set(cat) - {TOTAL})


def main() -> None:
    df = leer()
    SALIDA.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(SALIDA, index=False, encoding="utf-8-sig")
    print(f"Escrito {SALIDA.relative_to(RAIZ)}: {len(df):,} renglones, {df['codigo'].nunique()} códigos")
    print("Códigos por nivel:", df.drop_duplicates("codigo")["nivel"].value_counts().to_dict())
    per = df.drop_duplicates(["anio", "trimestre"])
    print("Periodos:", ", ".join(f"{t}T{a}" for a, t in zip(per["anio"], per["trimestre"])))
    verificar(df)
    faltan = sin_catalogo(df)
    print(f"\nCódigos que no están en scian.xlsx: {faltan or 'ninguno'}")


if __name__ == "__main__":
    main()

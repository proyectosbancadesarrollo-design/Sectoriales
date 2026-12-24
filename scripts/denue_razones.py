"""
Establecimientos grandes del DENUE por razón social.

Lee los CSV crudos del DENUE (data/raw/denue/**/denue_inegi_*.csv, codificación latin-1), se queda solo con
los establecimientos de 101 y más personas y cuenta cuántos tiene cada razón social por entidad, clase SCIAN
y estrato. Resultado: data/intermediate/denue_razones.csv (lo usa la pestaña «Razones sociales» de v_prueba.py).

Ejecutar desde la raíz del proyecto:
    python scripts/denue_razones.py
"""
import glob
import os
import re
import unicodedata

import pandas as pd

RUTA_RAW = "data/raw/denue"
RUTA_SALIDA = "data/intermediate/denue_razones.csv"
COLUMNAS = ["raz_social", "codigo_act", "nombre_act", "per_ocu", "cve_ent"]
SIN_RAZON = "SIN RAZÓN SOCIAL"


def _sin_acentos(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", t) if not unicodedata.combining(c)).lower()


def estrato_grande(per_ocu: str) -> str | None:
    """'101 a 250 personas' → '101 a 250'; '251 y más personas' → '251 y más'; cualquier otro → None."""
    t = _sin_acentos(str(per_ocu)).strip()
    if t.startswith("101"):
        return "101 a 250"
    if t.startswith("251"):
        return "251 y más"
    return None


def main() -> None:
    archivos = sorted(glob.glob(os.path.join(RUTA_RAW, "**", "denue_inegi_*.csv"), recursive=True))
    if not archivos:
        raise FileNotFoundError(f"No hay archivos denue_inegi_*.csv en {RUTA_RAW}")
    partes = []
    for f in archivos:
        # Desde la edición 11/2026 INEGI publica los encabezados en MAYÚSCULAS: se normalizan a minúsculas
        d = pd.read_csv(f, encoding="latin-1", usecols=lambda c: c.lower() in COLUMNAS, dtype=str,
                        on_bad_lines="skip").rename(columns=str.lower)
        d["estrato"] = d["per_ocu"].map(estrato_grande)
        d = d.dropna(subset=["estrato"])
        partes.append(d)
        print(f"{os.path.basename(f)}: {len(d):,} establecimientos de 101 y más personas")
    d = pd.concat(partes, ignore_index=True)

    rs = d["raz_social"].fillna("").map(lambda s: re.sub(r"\s+", " ", s).strip().upper())
    d["raz_social"] = rs.where(rs != "", SIN_RAZON)
    d["cve_ent"] = d["cve_ent"].str.strip().str.zfill(2)
    d["clase_scian"] = d["codigo_act"].str.strip().str.zfill(6)
    nombre = d["nombre_act"].fillna("").map(_sin_acentos)
    d["sector_publico"] = d["clase_scian"].str.startswith("93") | nombre.str.contains("sector publico")

    out = (d.groupby(["cve_ent", "clase_scian", "raz_social", "estrato", "sector_publico"])
             .size().rename("establecimientos").reset_index())
    out.to_csv(RUTA_SALIDA, index=False, encoding="utf-8")
    print(f"\n{len(d):,} establecimientos → {len(out):,} renglones en {RUTA_SALIDA}")
    print(out.groupby("estrato")["establecimientos"].sum().to_string())


if __name__ == "__main__":
    main()

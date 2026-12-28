"""
EMIM · Índice de personal ocupado total (base 2018 = 100), tal como lo publica el INEGI.

Lee    data/raw/emim_po_indice/*.xlsx  (toma el de «Fecha de consulta» más reciente)
Genera data/intermediate/emim_po_indice.csv con las columnas de las demás fuentes de la EMIM:
       Codigo, Identacion, Indicador, Periodo (AAAA/MM), Valor

Para actualizarlo cada mes:
    1. En inegi.org.mx, EMIM Serie 2018, tabulados interactivos, «Índices de la industria manufacturera por
       sector, subsector, rama y clase»: elige «Índice de personal ocupado total», todas las actividades y todos
       los meses desde enero de 2018, y descarga el Excel.
    2. Guárdalo en data/raw/emim_po_indice/ con el nombre que traiga (los anteriores se pueden dejar).
    3. Desde la raíz del proyecto:  python scripts/emim_po_indice.py

Si el archivo no es el esperado, el script se detiene y no toca la base. La base previa queda en
emim_po_indice_anterior.csv.
"""

from __future__ import annotations

import re
import shutil
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parents[1]
CARPETA = RAIZ / "data" / "raw" / "emim_po_indice"
SALIDA = RAIZ / "data" / "intermediate" / "emim_po_indice.csv"
PERSONAS = RAIZ / "data" / "intermediate" / "emim_po.xlsx"

VARIABLE = "índice de personal ocupado total"
MESES = {m: i for i, m in enumerate(["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
                                     "septiembre", "octubre", "noviembre", "diciembre"], 1)}
ACTIVIDAD = re.compile(r"^\s*(\d{2}-\d{2}|\d{3,6})\s+(.+?)\s*$")


def _texto(v) -> str:
    return "" if v is None else str(v).strip()


def abrir(ruta: Path) -> tuple[datetime, list[tuple]]:
    """(fecha de consulta, renglones) de una descarga de los tabulados interactivos."""
    libro = load_workbook(ruta, data_only=True)
    filas = list(libro.worksheets[0].iter_rows(values_only=True))
    libro.close()
    for fila in filas[:10]:
        m = re.search(r"Fecha de consulta:\s*(\d{1,2}/\d{1,2}/\d{4}(?: \d{1,2}:\d{2}:\d{2})?)", _texto(fila[0]))
        if m:
            t = m.group(1)
            return datetime.strptime(t, "%d/%m/%Y %H:%M:%S" if " " in t else "%d/%m/%Y"), filas
    raise ValueError(f"{ruta.name}: no trae «Fecha de consulta»; no parece una descarga del INEGI.")


def leer(filas: list[tuple]) -> pd.DataFrame:
    ini = next((i for i, f in enumerate(filas) if _texto(f[0]) == "Variable"), None)
    if ini is None:
        raise ValueError("No se encontró el encabezado «Variable».")
    columnas, anio = {}, None
    for j, (a, m) in enumerate(zip(filas[ini], filas[ini + 1])):
        hallado = re.match(r"\d{4}", _texto(a))
        anio = int(hallado.group()) if hallado else anio
        mes = MESES.get(_texto(m).lower())
        if anio and mes:
            columnas[j] = f"{anio}/{mes:02d}"

    registros, variable = [], ""
    for fila in filas[ini + 2:]:
        variable = _texto(fila[0]).lstrip("-").lower() or variable
        act = ACTIVIDAD.match(_texto(fila[2]))
        if act is None or not variable.startswith(VARIABLE):
            continue
        codigo, nombre = act.groups()
        for j, periodo in columnas.items():
            valor = pd.to_numeric(_texto(fila[j]).replace(",", "") or None, errors="coerce")
            if pd.notna(valor) and valor > 0:  # vacío = mes sin publicar
                registros.append((codigo, 2 if "-" in codigo else len(codigo), nombre, periodo, float(valor)))
    return pd.DataFrame(registros, columns=["Codigo", "Identacion", "Indicador", "Periodo", "Valor"])


def validar(df: pd.DataFrame) -> None:
    if df.empty:
        raise ValueError("El archivo no trae el «Índice de personal ocupado total».")
    if "31-33" not in set(df["Codigo"]):
        raise ValueError("Falta el total de manufacturas (31-33): descarga todas las actividades.")
    if df.duplicated(["Codigo", "Periodo"]).any():
        raise ValueError("Hay actividades o meses repetidos.")
    if df["Periodo"].min() > "2018/01":
        raise ValueError(f"La serie empieza en {df['Periodo'].min()}: descárgala desde enero de 2018.")
    base = df[df["Periodo"].str.startswith("2018")].groupby("Codigo")["Valor"].mean()
    fuera = base[(base - 100).abs() > 0.5]
    if len(fuera):
        raise ValueError(f"El promedio de 2018 no es 100 en: {', '.join(fuera.index[:10])}.")
    if SALIDA.exists():
        previo = pd.read_csv(SALIDA, dtype={"Codigo": str})
        if df["Periodo"].max() < previo["Periodo"].max():
            raise ValueError(f"El archivo llega a {df['Periodo'].max()} y la base ya llega a {previo['Periodo'].max()}.")
        perdidos = sorted(set(previo["Codigo"]) - set(df["Codigo"]))
        if perdidos:
            raise ValueError(f"El archivo ya no trae estas actividades: {', '.join(perdidos[:15])}.")


def main() -> None:
    archivos = [a for a in CARPETA.glob("*.xlsx") if not a.name.startswith("~$")]
    if not archivos:
        raise SystemExit(f"No hay archivos .xlsx en {CARPETA.relative_to(RAIZ)}")
    try:
        (consulta, filas), ruta = max(((abrir(a), a) for a in archivos), key=lambda x: x[0][0])
        df = leer(filas)
        validar(df)
    except ValueError as e:
        raise SystemExit(f"No se actualizó la base. {e}") from e

    if SALIDA.exists():
        shutil.copy2(SALIDA, SALIDA.with_name("emim_po_indice_anterior.csv"))
    df.to_csv(SALIDA, index=False, encoding="utf-8-sig")
    print(f"Leído {ruta.name} (consulta del {consulta:%d/%m/%Y})")
    print(f"Escrito {SALIDA.relative_to(RAIZ)}: {df['Codigo'].nunique()} actividades, "
          f"{df['Periodo'].min()} a {df['Periodo'].max()}")
    if PERSONAS.exists():
        otras = set(pd.read_excel(PERSONAS, dtype={"Codigo": str})["Codigo"].dropna().str.strip())
        faltan = sorted(otras - set(df["Codigo"]))
        print(f"Actividades con número de personas pero sin índice: {', '.join(faltan) or 'ninguna'}")


if __name__ == "__main__":
    main()

"""
EMS · Gastos por consumo de bienes y servicios y Remuneraciones totales (índices reales mensuales, 2018 = 100).

    python scripts/ems_gastos_remuneraciones.py     →  data/intermediate/ems_gastos.xlsx y ems_remuneraciones.xlsx

En el BIE cada variable de la EMS ocupa un bloque de 11 claves para el total y los sectores, y de 72 para las ramas,
en este orden: ingresos, personal ocupado, dependiente, no dependiente, gastos y remuneraciones, cada una seguida de
su variación anual. Por eso las claves se obtienen sumando bloques a las de ingresos (ems_ipsbs.py). Antes de guardar
se comprueba que el nombre que da el INEGI a cada clave sea el de esa actividad.
"""
import concurrent.futures
import os
import random
import re
import time

import pandas as pd
import requests

from config import TOKENS_INEGI
from ems_ipsbs import indicadores as INGRESOS

API = "https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml"
VARIABLES = {"ems_gastos.xlsx": 8, "ems_remuneraciones.xlsx": 10}  # archivo → bloques después de ingresos


def clave(base: str, bloques: int) -> str:
    return str(int(base) + bloques * (11 if int(base) < 716000 else 72))


def pedir(ruta: str) -> dict:
    for intento in range(7):
        try:
            r = requests.get(f"{API}/{ruta}/BIE-BISE/2.0/{random.choice(TOKENS_INEGI)}?type=json", timeout=20)
            if r.status_code == 200:
                return r.json()
        except (requests.exceptions.RequestException, ValueError):
            pass
        time.sleep(1 + intento)
    raise RuntimeError(f"El INEGI no respondió a {ruta}")  # sin la URL: contiene el token


def nombre(ind: str) -> str:
    return " ".join(pedir(f"CL_INDICATOR/{ind}/es")["CODE"][0]["Description"].split())


def descargar(tarea: tuple[str, str, int]) -> list[dict]:
    base, etiqueta, bloques = tarea
    ind = clave(base, bloques)
    if nombre(ind) != " ".join(etiqueta.split()):
        raise ValueError(f"La clave {ind} no corresponde a «{etiqueta}»")
    m = re.match(r"^(\d+-\d+|\d+)\s+(.*)", etiqueta.strip())
    codigo, titulo = m.groups() if m else ("", etiqueta.strip())
    obs = pedir(f"INDICATOR/{ind}/es/00/false")["Series"][0]["OBSERVATIONS"]
    return [{"Codigo": codigo, "Identacion": 2 if "-" in codigo else len(codigo), "Indicador": titulo,
             "Clave_Indicador": ind, "Periodo": o["TIME_PERIOD"], "Valor": pd.to_numeric(o["OBS_VALUE"], errors="coerce")}
            for o in sorted(obs, key=lambda o: o["TIME_PERIOD"])]


def main() -> None:
    for archivo, bloques in VARIABLES.items():
        with concurrent.futures.ThreadPoolExecutor(max_workers=4) as ex:
            filas = [f for r in ex.map(descargar, [(b, n, bloques) for b, n in INGRESOS.items()]) for f in r]
        df = pd.DataFrame(filas)
        df.to_excel(os.path.join("data", "intermediate", archivo), index=False)
        print(f"{archivo}: {df['Clave_Indicador'].nunique()} actividades, {df['Periodo'].min()} a "
              f"{df['Periodo'].max()}, {len(df)} registros, {df['Valor'].isna().sum()} sin dato")


if __name__ == "__main__":
    main()

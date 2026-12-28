"""
Calendario de publicación de las fuentes del tablero (tabla «Fuentes de información» al inicio de la página).

Cada fuente tiene su lista de publicaciones: (periodo del dato, fecha en que se publica). El tablero busca ahí el
último periodo que tiene cargado: esa fecha es la última actualización y la siguiente de la lista es la próxima.

Qué mantener:
    * Encuestas, PIB e IED: nada al cargar datos nuevos, el periodo se lee de los archivos. Una vez al año, agregar
      las fechas del calendario del INEGI: https://www.inegi.org.mx/contenidos/saladeprensa/doc/cal_2027.pdf
    * Fuentes con `cargada`: al reemplazar los datos, cambiar también esa edición (y la fecha, si es de consulta).
"""

from __future__ import annotations

from datetime import date


def _meses(primero: tuple[int, int], fechas: list[date]) -> list[tuple[str, date]]:
    """Asigna meses de referencia consecutivos (AAAA/MM) a las fechas, desde `primero` = (año, mes)."""
    n = primero[0] * 12 + primero[1] - 1
    return [(f"{(n + i) // 12}/{(n + i) % 12 + 1:02d}", f) for i, f in enumerate(fechas)]


def _anio(*dias: tuple[int, int]) -> list[date]:
    return [date(2027, mes, dia) for mes, dia in dias]


_COMERCIO_SERVICIOS = _meses((2026, 10), [date(2026, 12, 17)] + _anio(
    (1, 21), (2, 19), (3, 23), (4, 22), (5, 21), (6, 22), (7, 22), (8, 20), (9, 22), (10, 21), (11, 22), (12, 20)))

# `series`: nombres en FUENTES de v_prueba.py de donde se lee el último periodo cargado.
# `cargada`: edición cargada, para las fuentes cuyo archivo no la trae.
# `limite`: la próxima fecha es un plazo máximo, no un día anunciado.
# `consulta`: la fuente no anuncia fechas; se muestra el día en que se descargó.
CALENDARIO: list[dict] = [
    dict(fuente="Producto Interno Bruto trimestral", institucion="INEGI",
         series=["PIB trimestral (precios constantes)"],
         publicaciones=[("2026/T3", date(2026, 11, 23)), ("2026/T4", date(2027, 2, 24)), ("2027/T1", date(2027, 5, 24)),
                        ("2027/T2", date(2027, 8, 24)), ("2027/T3", date(2027, 11, 24))]),
    dict(fuente="Puestos de trabajo remunerados", institucion="INEGI",
         cargada="2025 (preliminar)",
         publicaciones=[("2025 (preliminar)", date(2026, 10, 2)), ("2025 (revisada)", date(2027, 5, 7)),
                        ("2026 (preliminar)", date(2027, 10, 1))]),
    dict(fuente="EMIM · Industria manufacturera", institucion="INEGI",
         series=["EMIM · Valor de producción", "EMIM · Índice de volumen físico", "EMIM · Índice de personal ocupado",
                 "EMIM · Personal ocupado"],
         publicaciones=_meses((2026, 10), [date(2026, 12, 16)] + _anio(
             (1, 18), (2, 16), (3, 17), (4, 16), (5, 17), (6, 16), (7, 16), (8, 16), (9, 17), (10, 18), (11, 17),
             (12, 16)))),
    dict(fuente="EMEC · Empresas comerciales", institucion="INEGI",
         series=["EMEC · Ingresos por suministro de bienes y servicios", "EMEC · Gastos por consumo de bienes y servicios",
                 "EMEC · Personal ocupado",
                 "EMEC · Remuneraciones totales"],
         publicaciones=_COMERCIO_SERVICIOS),
    dict(fuente="EMS · Servicios", institucion="INEGI",
         series=["EMS · Ingresos por suministro de bienes y servicios", "EMS · Gastos por consumo de bienes y servicios",
                 "EMS · Personal ocupado", "EMS · Remuneraciones totales"],
         publicaciones=_COMERCIO_SERVICIOS),
    dict(fuente="ENEC · Empresas constructoras", institucion="INEGI",
         series=["ENEC · Valor de la producción de obras"],
         publicaciones=_meses((2026, 10), [date(2026, 12, 18)] + _anio(
             (1, 22), (2, 23), (3, 24), (4, 23), (5, 25), (6, 24), (7, 23), (8, 25), (9, 24), (10, 22), (11, 25),
             (12, 17)))),
    dict(fuente="Inversión Extranjera Directa", institucion="Secretaría de Economía",
         series=["IED"], limite=True,
         # Plazo legal: día 25 de febrero, mayo, agosto y noviembre, con el trimestre inmediato anterior
         publicaciones=[("2026/T3", date(2026, 11, 24)), ("2026/T4", date(2027, 2, 25)), ("2027/T1", date(2027, 5, 25)),
                        ("2027/T2", date(2027, 8, 25)), ("2027/T3", date(2027, 11, 25))]),
    dict(fuente="Comercio exterior", institucion="Banco de México",
         cargada="Ene–Sep 2026", consulta=True, publicaciones=[("Ene–Sep 2026", date(2026, 12, 22))]),
    dict(fuente="Trade Map", institucion="ITC",
         cargada="2025", consulta=True, publicaciones=[("2025", date(2026, 12, 23))]),
    dict(fuente="Correlación TIGIE–SCIAN", institucion="INEGI",
         cargada="Edición 2026", consulta=True, publicaciones=[("Edición 2026", date(2026, 12, 22))]),
    dict(fuente="Censos Económicos 2024", institucion="INEGI", cargada="2023",
         publicaciones=[("2023", date(2025, 7, 24))]),
    dict(fuente="DENUE · Establecimientos", institucion="INEGI",
         cargada="Edición 11/2026",
         publicaciones=[("Edición 11/2026", date(2026, 11, 25)), ("Edición 05/2027", date(2027, 5, 20)),
                        ("Edición 11/2027", date(2027, 11, 25))]),
]


def fechas_de(fila: dict, periodo: str) -> tuple[date | None, date | None]:
    """(última, próxima) publicación según el periodo cargado; None si no está en el calendario."""
    pubs = fila["publicaciones"]
    i = next((i for i, (p, _) in enumerate(pubs) if p == periodo), None)
    if i is None:
        return None, None
    return pubs[i][1], pubs[i + 1][1] if i + 1 < len(pubs) else None

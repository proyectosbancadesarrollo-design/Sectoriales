"""
Láminas armadas en la pestaña «Diseñador de presentación» de sectoriales_v2.py.

leer_figura() pasa una figura de Plotly de la ficha a un diccionario ligero, y laminas_graficas() lo dibuja en
cualquiera de los lienzos de descargas_lamina.py. En PowerPoint las barras, líneas y donas son gráficas nativas
(se pueden editar); en el PDF y en la vista previa se dibujan con trazos.
Tipos: "barras" (una serie), "xy" (barras apiladas —o una junto a otra, con "agrupadas"— y/o líneas), "balanza" (exportaciones, importaciones y saldo de
«Comercio internacional»), "dona", "mapa", "ied" (medias donas) y "tabla".
"""

from __future__ import annotations

import copy
import html
import math
import re

import pandas as pd
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import (XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION,
                             XL_TICK_MARK)
from pptx.enum.dml import MSO_LINE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Pt

from scripts.descargas_lamina import (ALTO, ANCHO, FUENTE, INTERLINEA, MARGEN, RESTO, TEXTO, LienzoPdf, LienzoPptx,
                                      _ancho, _letra, _marco, _renglones, _rgb, _sangria, _seccion, ajustar, alto_texto,
                                      arco, dibujar_svg, lamina_1, par)
from scripts.lamina import COLORES

GUIONES = {"dash", "dot"}
TAM = 9  # letra de las gráficas
FONDO_ROTULO = "#FBF6F0"


# --------------------------------------------------------------------------------------
# Figura de Plotly → diccionario
# --------------------------------------------------------------------------------------
def _num(v) -> float | None:
    return None if v is None or pd.isna(v) or math.isinf(v) else float(v)


def _limpio(t) -> str:
    return html.unescape(re.sub(r"<[^>]+>", " ", str(t or ""))).strip()


def leer_figura(fig, etq_x=None, nombres: dict | None = None) -> dict:
    """etq_x: función fecha → texto para el eje horizontal. nombres: {clave del mapa: entidad}."""
    trazas, lay = list(fig.data), fig.layout
    t0 = trazas[0]
    if t0.type == "pie":
        return {"tipo": "dona", "etiquetas": [str(e) for e in t0.labels], "valores": [_num(v) or 0 for v in t0.values],
                "colores": list(t0.marker.colors), "centro": [_limpio(t) for t in lay.annotations[0].text.split("<br>")]}
    if t0.type == "choropleth":
        return {"tipo": "mapa", "valores": {str(k): _num(v) for k, v in zip(t0.locations, t0.z)},
                "nombres": dict(nombres or {}), "escala": [[float(p), c] for p, c in t0.colorscale],
                "unidad": _limpio(t0.colorbar.title.text), "dec": 1 if ".1f" in (t0.colorbar.tickformat or "") else 0}
    if t0.type == "bar" and len(trazas) == 1 and t0.text is not None and lay.barmode not in ("relative", "overlay"):
        h = t0.orientation == "h"
        etiquetas, valores = (t0.y, t0.x) if h else (t0.x, t0.y)
        col = t0.marker.color
        eje = lay.xaxis if h else lay.yaxis
        n = len(etiquetas)
        return {"tipo": "barras", "horizontal": h, "etiquetas": [str(e) for e in etiquetas],
                "valores": [_num(v) for v in valores], "textos": [str(t) for t in t0.text],
                "colores": [col] * n if isinstance(col, str) else [str(c) for c in col],
                "titulo_eje": _limpio(eje.title.text)}
    # Series de tiempo: barras apiladas y/o líneas sobre las mismas categorías
    x = list(dict.fromkeys(v for t in trazas for v in t.x))
    if etq_x is not None:
        x = sorted(x)
    pos = {v: i for i, v in enumerate(x)}
    series = []
    for t in trazas:
        vals = [None] * len(x)
        for a, v in zip(t.x, t.y):
            vals[pos[a]] = _num(v)
        barra = t.type == "bar"
        textos = None
        if t.text is not None:  # valores rotulados (balanza comercial)
            textos = [""] * len(x)
            for a, r in zip(t.x, t.text):
                textos[pos[a]] = str(r)
        series.append({"nombre": _limpio(t.name), "valores": vals, "barra": barra, "textos": textos,
                       "color": t.marker.color if barra else t.line.color,
                       "ancho": None if barra else float(t.line.width or 2),
                       "guiones": not barra and t.line.dash in GUIONES,
                       "marcas": not barra and "markers" in (t.mode or "")})
    ref = next((s.y0 for s in lay.shapes if s.type == "line" and s.y0 == s.y1), None)
    return {"tipo": "xy", "x": [etq_x(pd.Timestamp(v)) if etq_x else str(v) for v in x], "series": series,
            "referencia": _num(ref), "cero": lay.yaxis.rangemode == "tozero", "titulo_eje": _limpio(lay.yaxis.title.text),
            "final": bool(lay.annotations) and not any(s["textos"] for s in series)}  # la gráfica de índices rotula el último valor de cada línea


# --------------------------------------------------------------------------------------
# Escalas y piezas comunes
# --------------------------------------------------------------------------------------
def escala(vmin: float, vmax: float, cortes: int = 6) -> tuple[float, float, float]:
    """(mínimo, máximo, paso) con números redondos."""
    amp = (vmax - vmin) or abs(vmax) or 1
    base = 10 ** math.floor(math.log10(amp / cortes))
    paso = next(m * base for m in (1, 2, 2.5, 5, 10) if amp / (m * base) <= cortes)
    v0, v1 = math.floor(vmin / paso + 1e-9) * paso, math.ceil(vmax / paso - 1e-9) * paso
    return (v0, v1 if v1 > v0 else v0 + paso, paso)


def _decimales(paso: float) -> int:
    return next((d for d in range(4) if abs(paso * 10 ** d - round(paso * 10 ** d)) < 1e-6), 4)


def _escala_xy(g: dict) -> tuple[float, float, float]:
    vals = [v for s in g["series"] if not s["barra"] for v in s["valores"] if v is not None]
    barras = [s["valores"] for s in g["series"] if s["barra"]]
    for i in range(len(g["x"]) if barras else 0):
        col = [b[i] or 0 for b in barras]
        if g.get("agrupadas"):
            vals += [0, *col]
            continue
        vals += [sum(v for v in col if v > 0), sum(v for v in col if v < 0)]
    if g["referencia"] is not None:
        vals.append(g["referencia"])
    if g.get("cero"):  # .get: las gráficas elegidas antes de este cambio no traen la clave
        vals.append(0)
    if vals and any(s.get("textos") for s in g["series"]):  # espacio para los rótulos fuera de las barras
        aire = (max(vals) - min(vals)) * 0.07
        vals += [max(vals) + aire * (max(vals) > 0), min(vals) - aire * (min(vals) < 0)]
    return escala(min(vals), max(vals)) if vals else (0, 1, 1)


def _rotulos_agrupadas(g: dict, w: float) -> tuple[dict, float]:
    """(gráfica, letra de los rótulos) para barras agrupadas: baja la letra y, si aun así se encimarían, quita los rótulos."""
    if not g.get("agrupadas"):
        return g, TAM
    ancho = w / len(g["x"]) * 0.8 / len(g["series"])
    largo = max(_ancho(t, False, False, 1) for s in g["series"] for t in s["textos"])
    tam = min(TAM, ancho * 1.05 / largo)
    return (g, tam) if tam >= 6 else (g | {"series": [s | {"textos": None} for s in g["series"]]}, TAM)


def _salto(g: dict, w: float) -> int:
    """Cada cuántas categorías se rotula el eje horizontal para que los textos no se encimen."""
    n = len(g["x"])
    largo = max((_ancho(t, False, False, TAM) for t in g["x"]), default=1) + 8
    minimo = max(1, math.ceil(n * largo / max(w, 1)))
    ciclo = {"T": (1, 2, 4), " ": (1, 2, 3, 6, 12)}.get("T" if "/T" in g["x"][0] else " " if " " in g["x"][0] else "", (1, 2, 5))
    return next((c for c in ciclo if c >= minimo), math.ceil(minimo / ciclo[-1]) * ciclo[-1])


def _interpolar(esc: list, p: float) -> str:
    p = min(max(p, 0), 1)
    for (p0, c0), (p1, c1) in zip(esc[:-1], esc[1:]):
        if p <= p1:
            f = (p - p0) / ((p1 - p0) or 1)
            a, b = ([int(c.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)] for c in (c0, c1))
            return "#" + "".join(f"{round(u + (v - u) * f):02X}" for u, v in zip(a, b))
    return esc[-1][1]


def _recorta(t: str, ancho: float, tam: float) -> str:
    if _ancho(t, False, False, tam) <= ancho:
        return t
    while t and _ancho(t + "…", False, False, tam) > ancho:
        t = t[:-1]
    return t.rstrip() + "…"


def _aviso(L, x, y, w, texto: str) -> None:
    L.texto(x, y, w, [par(texto)], 10.2)


# --------------------------------------------------------------------------------------
# Gráficas con trazos (PDF y vista previa)
# --------------------------------------------------------------------------------------
def _linea(L, x0, y0, x1, y1, color=TEXTO, grosor=0.8, guiones=False):
    L.trazo([[(x0, y0), (x1, y1)]], linea=color, grosor=grosor, guiones=guiones, cerrado=False)


def _texto1(L, x, y, w, t, tam, color=TEXTO, alinear="izq", negrita=False):
    """Un renglón centrado verticalmente en y; `w` se amplía para que nunca se parta."""
    real = max(w, _ancho(t, negrita, False, tam) + 6)
    x -= {"izq": 0, "centro": (real - w) / 2, "der": real - w}[alinear]
    L.texto(x, y - tam * 0.62, real, [par(html.escape(t), negrita)], tam, color, alinear)


def _barras_trazos(L, x, y, w, h, g):
    n = len(g["etiquetas"])
    vals = [v or 0 for v in g["valores"]]
    v0, v1, paso = escala(min(vals + [0]), max(vals + [0]))
    h -= 14
    _texto1(L, x, y + h + 8, w, g["titulo_eje"], TAM, alinear="centro") if g["horizontal"] else \
        _texto1(L, x, y + 4, w, g["titulo_eje"], TAM)
    dec = _decimales(paso)
    if g["horizontal"]:
        tam = max(5, min(TAM, h / (n + 1) * 0.78))
        wl = min(w * 0.42, max(_ancho(e, False, False, tam) for e in g["etiquetas"]) + 6)
        wt = max(_ancho(t, False, False, tam) for t in g["textos"]) + 6
        neg = wt if min(vals) < 0 else 0
        xa, xb, yb = x + wl + neg + 4, x + w - wt, y + h - 14
        px = lambda v: xa + (xb - xa) * (v - v0) / (v1 - v0)  # noqa: E731
        paso_y = (yb - y) / n
        for i, (e, v, t, c) in enumerate(zip(g["etiquetas"], vals, g["textos"], g["colores"])):
            cy = yb - paso_y * (i + 0.5)  # la primera categoría va abajo, como en Plotly
            _texto1(L, x, cy, wl - 2, _recorta(e, wl - 2, tam), tam, alinear="der")
            a, b = sorted((px(0), px(v)))
            if b - a > 0.05:
                g_b = min(paso_y * 0.74, 40)
                L.rect(a, cy - g_b / 2, b - a, g_b, c)
            if v < 0:
                _texto1(L, a - wt - 2, cy, wt, t, tam, alinear="der")
            else:
                _texto1(L, b + 3, cy, wt, t, tam)
        _linea(L, xa, yb, xb, yb)
        _linea(L, px(0), y, px(0), yb)
        for i in range(round((v1 - v0) / paso) + 1):
            v = v0 + i * paso
            _linea(L, px(v), yb, px(v), yb + 3)
            _texto1(L, px(v) - 20, yb + 9, 40, f"{v:,.{dec}f}", 8, alinear="centro")
        return
    y, h = y + 14, h - 14
    wl = _ancho(f"{v1:,.{dec}f}", False, False, 8) + 8
    xa, yb = x + wl, y + h - 12
    esp = (x + w - xa) / n
    py = lambda v: yb - (yb - y - 14) * (v - v0) / (v1 - v0)  # noqa: E731
    tam = min(TAM, TAM * esp / (max(_ancho(e, False, False, TAM) for e in g["etiquetas"]) + 4))
    for i, (e, v, t, c) in enumerate(zip(g["etiquetas"], vals, g["textos"], g["colores"])):
        cx = xa + esp * (i + 0.5)
        if v:
            L.rect(cx - esp * 0.38, py(v), esp * 0.76, py(0) - py(v), c)
        _texto1(L, cx - esp / 2, py(v) - 7, esp, t, TAM, alinear="centro")
        _texto1(L, cx - esp / 2, yb + 9, esp, e, tam, alinear="centro")
    _linea(L, xa, y, xa, yb), _linea(L, xa, yb, x + w, yb)
    for i in range(round((v1 - v0) / paso) + 1):
        v = v0 + i * paso
        _linea(L, xa - 3, py(v), xa, py(v))
        _texto1(L, x, py(v), wl - 5, f"{v:,.{dec}f}", 8, alinear="der")


def _leyenda(series, w) -> tuple[list, float]:
    """[(x, renglón, serie, texto)] y alto total."""
    sal, xi, fila = [], 0.0, 0
    for s in series:
        t = _recorta(s["nombre"], w - 24, 8.5)
        a = 16 + _ancho(t, False, False, 8.5) + 12
        if xi and xi + a > w:
            xi, fila = 0.0, fila + 1
        sal.append((xi, fila, s, t))
        xi += a
    return sal, (fila + 1) * 12


def _alto_leyenda(series, w: float, nativa: bool) -> float:
    """PowerPoint no acomoda la leyenda como aquí: si no cabe en un renglón, puede usar uno por serie."""
    alto = _leyenda(series, w * (0.85 if nativa else 1))[1]
    return 13 * len(series) + 4 if nativa and alto > 14 else alto


def _leyenda_corta(g: dict, w: float, h: float, nativa: bool = False) -> dict:
    """Si la leyenda ocuparía casi un tercio del panel, deja solo el código SCIAN de cada serie."""
    if all(s.get("corto") for s in g["series"]) and _alto_leyenda(g["series"], w, nativa) > h * 0.3:
        return g | {"series": [s | {"nombre": s["corto"]} for s in g["series"]]}
    return g


def _final(g: dict, v: float) -> str:
    return f"{v:,.{g.get('dec_final', 0)}f}"


def _separa(fines: list[list], abajo: float) -> None:
    """Separa las etiquetas finales encimadas; el primer dato de cada una es su altura."""
    fines.sort()
    for a, b in zip(fines[:-1], fines[1:]):
        b[0] = max(b[0], a[0] + 11)
    if fines and fines[-1][0] > abajo:  # al separarlas se salieron por abajo: se recorren hacia arriba
        fines[-1][0] = abajo
        for a, b in zip(fines[-2::-1], fines[::-1]):
            a[0] = min(a[0], b[0] - 11)


def _aire_final(g: dict) -> float:
    """Espacio a la derecha para las etiquetas finales."""
    ultimos = [next((v for v in reversed(s["valores"]) if v is not None), None) for s in g["series"] if not s["barra"]]
    return max([18, *(_ancho(_final(g, v), True, False, 10) for v in ultimos if v is not None)]) + 8 if g["final"] else 6


def _xy_trazos(L, x, y, w, h, g):
    g, tam = _rotulos_agrupadas(_leyenda_corta(g, w, h), w - 60)
    ley, hl = _leyenda(g["series"], w)
    for xi, f, s, t in ley:
        cy = y + h - hl + 12 * f + 6
        if s["barra"]:
            L.rect(x + xi, cy - 4, 8, 8, s["color"])
        else:
            _linea(L, x + xi, cy, x + xi + 12, cy, s["color"], 2, s["guiones"])
        _texto1(L, x + xi + 16, cy, w, t, 8.5)
    _texto1(L, x, y + 5, w, g["titulo_eje"], TAM)
    y, h = y + 15, h - hl - 19
    v0, v1, paso = _escala_xy(g)
    dec = _decimales(paso)
    wl = max(_ancho(f"{v:,.{dec}f}", False, False, TAM) for v in (v0, v1)) + 9
    xa, xb, yb, n = x + wl, x + w - _aire_final(g), y + h - 15, len(g["x"])
    esp = (xb - xa) / n
    px = lambda i: xa + esp * (i + 0.5)  # noqa: E731
    py = lambda v: yb - (yb - y) * (v - v0) / (v1 - v0)  # noqa: E731
    acum = [[0.0, 0.0] for _ in range(n)]
    for j, s in enumerate(s for s in g["series"] if s["barra"]):
        for i, v in enumerate(s["valores"]):
            if v is not None and g.get("agrupadas"):
                a = esp * 0.8 / len(g["series"])
                xi = px(i) - esp * 0.4 + a * j
                L.rect(xi, py(max(v, 0)), a * 0.94, abs(py(0) - py(v)), s["color"])
                if s.get("textos"):
                    _texto1(L, xi - 15, py(v) + (7 if v < 0 else -7), a * 0.94 + 30, s["textos"][i], tam, alinear="centro")
            elif v:
                k = int(v < 0)
                a, b = acum[i][k], acum[i][k] + v
                acum[i][k] = b
                L.rect(px(i) - esp * 0.36, py(max(a, b)), esp * 0.72, abs(py(a) - py(b)), s["color"])
                if s.get("textos"):
                    _texto1(L, px(i) - esp / 2, py(b) + (7 if k else -7), esp, s["textos"][i], TAM, alinear="centro")
    if g.get("cero"):
        _linea(L, xa, py(0), xb, py(0))
    if g["referencia"] is not None:
        _linea(L, xa, py(g["referencia"]), xb, py(g["referencia"]), COLORES["tenue"], 0.6)
    fines = []
    for s in (s for s in g["series"] if not s["barra"]):
        tramo = []
        for i, v in enumerate(s["valores"] + [None]):
            if v is not None:
                tramo.append((px(i), py(v)))
                continue
            if len(tramo) > 1:
                L.trazo([tramo], linea=s["color"], grosor=s["ancho"] * 0.8, guiones=s["guiones"], cerrado=False)
            if s["marcas"] or len(tramo) == 1:
                for q in tramo:
                    L.circulo(*q, 2.4, s["color"])
            tramo = []
        ult = [(i, v) for i, v in enumerate(s["valores"]) if v is not None]
        if g["final"] and ult:
            fines.append([py(ult[-1][1]), px(ult[-1][0]), ult[-1][1], s["color"]])
    for s in (s for s in g["series"] if not s["barra"] and s.get("textos")):
        for i, v in enumerate(s["valores"]):
            if v is not None:  # el rótulo de la línea va hacia el cero, para no encimarse con el de la barra
                t, cy = s["textos"][i], py(v) + (11 if v >= 0 else -11)
                an = _ancho(t, False, False, TAM) + 6
                L.rect(px(i) - an / 2, cy - 6, an, 12, FONDO_ROTULO)
                _texto1(L, px(i) - an / 2, cy, an, t, TAM, alinear="centro")
    _separa(fines, yb - 5)
    for yy, xx, v, c in fines:
        _texto1(L, xx + 5, yy, 20, _final(g, v), 10, c, negrita=True)
    _linea(L, xa, y, xa, yb), _linea(L, xa, yb, xb, yb)
    for i in range(round((v1 - v0) / paso) + 1):
        v = v0 + i * paso
        _linea(L, xa - 3, py(v), xa, py(v))
        _texto1(L, x, py(v), wl - 6, f"{v:,.{dec}f}", TAM, alinear="der")
    for i in range(0, n, _salto(g, xb - xa)):
        _linea(L, px(i), yb, px(i), yb + 3)
        _texto1(L, px(i) - 20, yb + 9, 40, g["x"][i], TAM, alinear="centro")


def _acomoda_balanza(g: dict, h: float) -> dict:
    """En un panel bajo (3 o 4 gráficas por lámina) los rótulos que no chocaban a tamaño completo se enciman: en esos
    años se prueba otra posición de los tres valores hasta que queden separados."""
    if h > 190:
        return g
    e, m = g["exportaciones"], g["importaciones"]
    amplitud = (max(e) + max(m)) or 1
    aire = amplitud * 0.2
    g = g | {"cabe": {f: list(v) for f, v in g["cabe"].items()}, "lado": list(g["lado"]), "claro": list(g["claro"]),
             "limites": (-max(m) - aire, max(e) + aire)}
    px = (h - 38) / (amplitud + 2 * aire)  # puntos por unidad
    for i, s in enumerate(g["saldo"]):
        def separacion(op):
            ce, cm, lado = op
            y = sorted([e[i] * px + (-9 if ce else 8), -m[i] * px + (9 if cm else -8), s * px + lado * 10])
            dentro = (not ce or e[i] * px > 14) and (not cm or m[i] * px > 14)
            return min(y[1] - y[0], y[2] - y[1], 11) - (0 if dentro else 6)
        actual = (g["cabe"]["exportaciones"][i], g["cabe"]["importaciones"][i], g["lado"][i])
        opciones = [actual] + [(a, b, l) for a in (True, False) for b in (True, False) for l in (1, -1)]
        ce, cm, lado = max(opciones, key=separacion)  # si empatan, gana la posición original
        g["cabe"]["exportaciones"][i], g["cabe"]["importaciones"][i], g["lado"][i] = ce, cm, lado
        g["claro"][i] = bool(4 < s * px + lado * 10 < e[i] * px - 2)
    return g


def _limites_balanza(g) -> tuple[float, float]:
    if "limites" in g:
        return g["limites"]
    amplitud = (max(g["exportaciones"]) + max(g["importaciones"])) or 1
    return -max(g["importaciones"]) - amplitud * 0.08, max(g["exportaciones"]) + amplitud * 0.08


def _balanza_trazos(L, x, y, w, h, g):
    """Mismo dibujo que fig_internacional() de v_prueba.py."""
    g = _acomoda_balanza(g, h)
    col, n = g["colores"], len(g["x"])
    v0, v1 = _limites_balanza(g)
    yb, esp = y + h - 38, w / n
    px = lambda i: x + esp * (i + 0.5)  # noqa: E731
    py = lambda v: yb - (yb - y) * (v - v0) / (v1 - v0)  # noqa: E731
    for f, signo, tinta in (("exportaciones", 1, "#FFFFFF"), ("importaciones", -1, TEXTO)):
        for i, (v, t, cabe) in enumerate(zip(g[f], g["textos"][f], g["cabe"][f])):
            if v:
                L.rect(px(i) - esp * 0.31, py(max(signo * v, 0)), esp * 0.62, abs(py(v) - py(0)), col[f])
            _texto1(L, px(i) - esp / 2, py(signo * v) + signo * (9 if cabe else -8), esp, t, 8 if "limites" in g else 10, tinta if cabe else TEXTO, "centro")
    _linea(L, x, py(0), x + w, py(0))
    for i in range(n + 1):
        _linea(L, x + esp * i, py(0) - 3, x + esp * i, py(0) + 3)
    if n > 1:
        L.trazo([[(px(i), py(v)) for i, v in enumerate(g["saldo"])]], linea=col["saldo"], grosor=1.6, cerrado=False)
    for i, (v, t, lado, claro) in enumerate(zip(g["saldo"], g["textos"]["saldo"], g["lado"], g["claro"])):
        L.circulo(px(i), py(v), 3, col["saldo"])
        _texto1(L, px(i) - esp / 2, py(v) - lado * 10, esp, t, 8 if "limites" in g else 10, "#FFFFFF" if claro else TEXTO, "centro")
    for i, a in enumerate(g["x"]):
        _texto1(L, px(i) - esp / 2, yb + 9, esp, a, 10, alinear="centro")
    nombres = [("exportaciones", "Exportaciones"), ("importaciones", "Importaciones"), ("saldo", "Saldo comercial")]
    anchos = [18 + _ancho(t, False, False, TAM) + 16 for _, t in nombres]
    xi, cy = x + (w - sum(anchos)) / 2, y + h - 8
    for (f, t), a in zip(nombres, anchos):
        if f == "saldo":
            _linea(L, xi, cy, xi + 14, cy, col[f], 1.6)
            L.circulo(xi + 7, cy, 2.6, col[f])
        else:
            L.rect(xi, cy - 4, 14, 8, col[f])
        _texto1(L, xi + 18, cy, a, t, TAM)
        xi += a


def _dona_trazos(L, x, y, d, g):
    total, a0 = sum(g["valores"]), -90.0
    for v, c in zip(g["valores"], g["colores"]):
        if v > 0 and total:
            a1 = a0 + v / total * 360
            L.trazo([arco(x + d / 2, y + d / 2, d / 2, d * 0.31, a0, a1)], c, "#FFFFFF" if v < total else None, 0.8)
            a0 = a1


# --------------------------------------------------------------------------------------
# Gráficas nativas de PowerPoint
# --------------------------------------------------------------------------------------
def _ejes_pptx(ch, v0, v1, paso, titulo, salto=1):
    e, c = ch.value_axis, ch.category_axis
    e.minimum_scale, e.maximum_scale, e.major_unit = v0, v1, paso
    e.has_major_gridlines = c.has_major_gridlines = False
    d = _decimales(paso)
    e.tick_labels.number_format, e.tick_labels.number_format_is_linked = "#,##0" + ("." + "0" * d if d else ""), False
    c.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    for eje in (e, c):
        eje.format.line.color.rgb = _rgb(TEXTO)
        _letra(eje.tick_labels.font, TAM)
    if titulo:
        e.has_title = True
        r = e.axis_title.text_frame.paragraphs[0].add_run()
        r.text = titulo
        _letra(r.font, TAM)
        r.font.bold = False
    if salto > 1:
        cat = c._element
        ref = cat.find(qn("c:noMultiLvlLbl"))
        for tag in ("tickLblSkip", "tickMarkSkip"):
            el = parse_xml(f'<c:{tag} xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="{salto}"/>')
            ref.addprevious(el) if ref is not None else cat.append(el)


def _barras_pptx(L, x, y, w, h, g):
    datos = CategoryChartData(number_format="#,##0.00")
    datos.categories = g["etiquetas"]
    datos.add_series(g["titulo_eje"] or "Valor", g["valores"])
    tipo = XL_CHART_TYPE.BAR_CLUSTERED if g["horizontal"] else XL_CHART_TYPE.COLUMN_CLUSTERED
    ch = L.s.add_chart(tipo, Pt(x), Pt(y), Pt(w), Pt(h), datos).chart
    _letra(ch.font, TAM)
    ch.has_legend = ch.has_title = False
    vals = [v or 0 for v in g["valores"]]
    v0, v1, paso = escala(min(vals + [0]), max(vals + [0]))
    holgura = max(vals) > v1 - 0.12 * (v1 - v0), min(vals) < v0 + 0.12 * (v1 - v0) and min(vals) < 0
    v0, v1 = v0 - paso * holgura[1], v1 + paso * holgura[0]  # espacio para las etiquetas
    _ejes_pptx(ch, v0, v1, paso, g["titulo_eje"])
    tam = max(5, min(TAM, h / (len(vals) + 3) * 0.7)) if g["horizontal"] else TAM
    _letra(ch.category_axis.tick_labels.font, round(tam, 1))
    # Con pocas categorías las barras se adelgazan (máx. ~40 pt)
    grosor = (h if g["horizontal"] else w) * 0.8 / len(vals)
    ch.plots[0].gap_width = min(500, max(35, round((grosor / 40 - 1) * 100))) if len(vals) < 7 else 35
    s = ch.plots[0].series[0]
    s.invert_if_negative = False
    for i, (t, c) in enumerate(zip(g["textos"], g["colores"])):
        p = s.points[i]
        p.format.fill.solid()
        p.format.fill.fore_color.rgb = _rgb(c)
        dpt = next(d for d in s._element.findall(qn("c:dPt")) if d.find(qn("c:idx")).get("val") == str(i))
        if dpt.find(qn("c:invertIfNegative")) is None:  # sin esto PowerPoint pinta de blanco las barras negativas
            dpt.find(qn("c:idx")).addnext(parse_xml(
                '<c:invertIfNegative xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="0"/>'))
        p.data_label.position = XL_LABEL_POSITION.OUTSIDE_END
        r = p.data_label.text_frame.paragraphs[0].add_run()
        r.text = t
        _letra(r.font, round(tam, 1))


def _rotulo_arriba(dlbls, i: int, fondo) -> None:
    """Rótulo del punto i arriba (saldo negativo), con el mismo formato que el resto de su serie."""
    ns = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    d = parse_xml(f'<c:dLbl {ns}><c:idx val="{i}"/></c:dLbl>')
    d.append(copy.deepcopy(dlbls.find(qn("c:numFmt"))))
    d.append(copy.deepcopy(fondo))
    d.append(copy.deepcopy(dlbls.find(qn("c:txPr"))))
    for tag, val in (("dLblPos", "t"), ("showLegendKey", 0), ("showVal", 1), ("showCatName", 0), ("showSerName", 0),
                     ("showPercent", 0), ("showBubbleSize", 0)):
        d.append(parse_xml(f'<c:{tag} {ns} val="{val}"/>'))
    dlbls.insert(len(dlbls.findall(qn("c:dLbl"))), d)


def _area_fija(ch, x: float, y: float, w: float, h: float) -> None:
    """Coloca el área de trazado (sin ejes ni leyenda); las medidas son fracciones del tamaño de la gráfica."""
    ns = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    area = ch._chartSpace.find(qn("c:chart")).find(qn("c:plotArea"))
    for el in area.findall(qn("c:layout")):
        area.remove(el)
    area.insert(0, parse_xml(
        f'<c:layout {ns}><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/>'
        f'<c:x val="{x:.4f}"/><c:y val="{y:.4f}"/><c:w val="{w:.4f}"/><c:h val="{h:.4f}"/></c:manualLayout></c:layout>'))


def _finales_pptx(ch, w: float, h: float, g: dict, finales: list[tuple]) -> None:
    """Fija el área de trazado para saber dónde cae cada etiqueta final y separa las que se enciman.
    finales: [(valor, elemento c:dLbl)]"""
    v0, v1, paso = _escala_xy(g)
    izq = max(_ancho(f"{v:,.{_decimales(paso)}f}", False, False, TAM) for v in (v0, v1)) + (24 if g["titulo_eje"] else 10)
    arriba, alto = 8, h - _alto_leyenda(g["series"], w, True) - 32
    _area_fija(ch, izq / w, arriba / h, (w - izq - _aire_final(g)) / w, alto / h)
    fines = [[arriba + alto * (v1 - v) / (v1 - v0), i] for i, (v, _) in enumerate(finales)]
    antes = {i: yy for yy, i in fines}
    _separa(fines, arriba + alto - 5)
    for yy, i in fines:
        if abs(yy - antes[i]) > 0.5:
            finales[i][1].find(qn("c:idx")).addnext(parse_xml(
                '<c:layout xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:manualLayout>'
                f'<c:x val="0"/><c:y val="{(yy - antes[i]) / h:.4f}"/></c:manualLayout></c:layout>'))


def _xy_pptx(L, x, y, w, h, g):
    g, tam = _rotulos_agrupadas(_leyenda_corta(g, w, h, True), w - 60)
    finales = []
    # Primero las barras: las líneas se pasan después a su propio grupo dentro de la misma gráfica
    series = [s for s in g["series"] if s["barra"]] + [s for s in g["series"] if not s["barra"]]
    n_b = sum(s["barra"] for s in series)
    datos = CategoryChartData(number_format="#,##0.00")
    datos.categories = g["x"]
    for s in series:
        datos.add_series(s["nombre"], s["valores"])
    # Con rótulos (balanza) las barras no van apiladas: tienen signo contrario y así el valor puede ir afuera
    rotulos = g.get("agrupadas") or any(s.get("textos") for s in series)
    ch = L.s.add_chart((XL_CHART_TYPE.COLUMN_CLUSTERED if rotulos else XL_CHART_TYPE.COLUMN_STACKED) if n_b else XL_CHART_TYPE.LINE_MARKERS,
                       Pt(x), Pt(y), Pt(w), Pt(h), datos).chart
    _letra(ch.font, TAM)
    ch.has_title, ch.has_legend = False, True
    ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.BOTTOM, False
    _letra(ch.legend.font, 8.5)
    _ejes_pptx(ch, *_escala_xy(g), g["titulo_eje"], _salto(g, w - 50))
    if n_b:
        ch.plots[0].gap_width, ch.plots[0].overlap = (max(10, round(25 * n_b)), 0) if g.get("agrupadas") else (40, 100)
        ch.plots[0].vary_by_categories = False  # con una sola serie, la leyenda listaría las categorías
        barra = ch.plots[0]._element
        if n_b < len(series):
            ns = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
            linea = parse_xml(f'<c:lineChart {ns}><c:grouping val="standard"/><c:varyColors val="0"/>'
                              '<c:marker val="1"/></c:lineChart>')
            for ser in barra.findall(qn("c:ser"))[n_b:]:
                for tag in ("c:invertIfNegative",):
                    for el in ser.findall(qn(tag)):
                        ser.remove(el)
                linea.find(qn("c:marker")).addprevious(ser)
            for eje in barra.findall(qn("c:axId")):
                linea.append(copy.deepcopy(eje))
            barra.addnext(linea)
    nativas = [s for p in ch.plots for s in p.series]
    for s, serie in zip(series, nativas):
        color = _rgb(s["color"])
        if s.get("textos"):
            et = serie.data_labels if hasattr(serie, "data_labels") else None
            et.show_value, et.number_format_is_linked = True, False
            dec = "0.0" if any("." in t for t in s["textos"]) else "0"
            et.number_format = f"#,##{dec};#,##{dec}" if s["barra"] and not g.get("agrupadas") else f"#,##{dec}"  # importaciones sin signo
            _letra(et.font, tam)
            if s["barra"]:
                et.position = XL_LABEL_POSITION.OUTSIDE_END
            else:
                et.position = XL_LABEL_POSITION.BELOW
                fondo = parse_xml('<c:spPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                                  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:solidFill>'
                                  f'<a:srgbClr val="{FONDO_ROTULO[1:]}"/></a:solidFill></c:spPr>')
                et._element.find(qn("c:txPr")).addprevious(fondo)
                for i, v in enumerate(s["valores"]):
                    if v is not None and v < 0:
                        _rotulo_arriba(et._element, i, fondo)
        if s["barra"]:
            serie.invert_if_negative = False
            serie.format.fill.solid()
            serie.format.fill.fore_color.rgb = color
            continue
        serie.smooth = False
        serie.format.line.color.rgb, serie.format.line.width = color, Pt(s["ancho"] * 0.8)
        if s["guiones"]:
            serie.format.line.dash_style = MSO_LINE.DASH
        serie.marker.style = XL_MARKER_STYLE.CIRCLE if s["marcas"] else XL_MARKER_STYLE.NONE
        if s["marcas"]:
            serie.marker.size = 5
            serie.marker.format.fill.solid()
            serie.marker.format.fill.fore_color.rgb = color
            serie.marker.format.line.color.rgb = color
        ult = [i for i, v in enumerate(s["valores"]) if v is not None]
        if g["final"] and ult:
            et = serie.points[ult[-1]].data_label
            et.position = XL_LABEL_POSITION.RIGHT
            r = et.text_frame.paragraphs[0].add_run()
            r.text = _final(g, s["valores"][ult[-1]])
            _letra(r.font, 10)
            r.font.bold, r.font.color.rgb = True, color
            finales.append((s["valores"][ult[-1]], et._dLbl))
    if finales:
        _finales_pptx(ch, w, h, g, finales)
    return ch


def _rotulo_punto(dlbls, i: int, pos: str, color: str) -> None:
    """Posición y color propios para el rótulo del punto i; el valor sigue ligado a los datos de la gráfica."""
    ns = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    d = parse_xml(f'<c:dLbl {ns}><c:idx val="{i}"/></c:dLbl>')
    d.append(copy.deepcopy(dlbls.find(qn("c:numFmt"))))
    letra = copy.deepcopy(dlbls.find(qn("c:txPr")))
    for tinta in letra.iter(qn("a:srgbClr")):
        tinta.set("val", color.lstrip("#"))
    d.append(letra)
    for tag, val in (("dLblPos", pos), ("showLegendKey", 0), ("showVal", 1), ("showCatName", 0), ("showSerName", 0),
                     ("showPercent", 0), ("showBubbleSize", 0)):
        d.append(parse_xml(f'<c:{tag} {ns} val="{val}"/>'))
    dlbls.insert(len(dlbls.findall(qn("c:dLbl"))), d)


def _balanza_pptx(L, x, y, w, h, g):
    g = _acomoda_balanza(g, h)
    serie = lambda f, nombre, signo, barra: {  # noqa: E731
        "nombre": nombre, "valores": [signo * v for v in g[f]], "barra": barra, "textos": g["textos"][f],
        "color": g["colores"][f], "ancho": None if barra else 2.5, "guiones": False, "marcas": not barra}
    ch = _xy_pptx(L, x, y, w, h, {
        "x": g["x"], "referencia": None, "cero": True, "titulo_eje": "", "final": False,
        "series": [serie("exportaciones", "Exportaciones", 1, True), serie("importaciones", "Importaciones", -1, True),
                   serie("saldo", "Saldo comercial", 1, False)]})
    ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = _limites_balanza(g)
    ch.value_axis.visible = False
    if "limites" in g:
        _area_fija(ch, 0.01, 0, 0.98, (h - 38) / h)  # misma altura con la que se acomodaron los rótulos
    ch.category_axis.major_tick_mark = XL_TICK_MARK.CROSS
    ch.plots[0].gap_width = 60
    decimales = "0" + ("." + "0" * g["dec"] if g["dec"] else "")
    nativas = [s for p in ch.plots for s in p.series]
    for f, s in zip(("exportaciones", "importaciones", "saldo"), nativas):
        et = s.data_labels
        et.number_format = f"#,##{decimales}" + (f";#,##{decimales}" if f != "saldo" else "")
        _letra(et.font, 8 if "limites" in g else 10)
        for el in et._element.findall(qn("c:dLbl")) + et._element.findall(qn("c:spPr")):
            et._element.remove(el)
        if f == "saldo":
            s.marker.size = 7
            for i, (lado, claro) in enumerate(zip(g["lado"], g["claro"])):
                _rotulo_punto(et._element, i, "t" if lado > 0 else "b", "#FFFFFF" if claro else TEXTO)
            continue
        for i, cabe in enumerate(g["cabe"][f]):
            _rotulo_punto(et._element, i, "inEnd" if cabe else "outEnd", "#FFFFFF" if cabe and f == "exportaciones" else TEXTO)


def _dona_pptx(L, x, y, d, g):
    datos = CategoryChartData(number_format="#,##0")
    datos.categories = g["etiquetas"]
    datos.add_series("Unidades económicas", g["valores"])
    m = d * 0.06
    ch = L.s.add_chart(XL_CHART_TYPE.DOUGHNUT, Pt(x - m), Pt(y - m), Pt(d + 2 * m), Pt(d + 2 * m), datos).chart
    ch.has_legend = ch.has_title = False
    ch.plots[0]._element.find(qn("c:holeSize")).set("val", "62")
    for i, c in enumerate(g["colores"]):
        f = ch.plots[0].series[0].points[i].format
        f.fill.solid()
        f.fill.fore_color.rgb = _rgb(c)
        f.line.color.rgb = _rgb("#FFFFFF")


# --------------------------------------------------------------------------------------
# Figuras que se dibujan igual en todos los lienzos
# --------------------------------------------------------------------------------------
def _dona(L, x, y, w, h, g):
    n, total = len(g["valores"]), sum(g["valores"])
    ley = 18 * n
    d = min(w * 0.7, h - ley - 22, 270)
    xd, y = x + (w - d) / 2, y + max(0, (h - d - ley - 18) / 2)
    (_dona_pptx if isinstance(L, LienzoPptx) else _dona_trazos)(L, xd, y, d, g)
    _texto1(L, xd, y + d / 2 - 9, d, g["centro"][0], 18, alinear="centro", negrita=True)
    _texto1(L, xd, y + d / 2 + 11, d, g["centro"][1] if len(g["centro"]) > 1 else "", 11, alinear="centro")
    wl = min(w, 280)
    xl, y = x + (w - wl) / 2, y + d + 18
    for i, (e, v, c) in enumerate(zip(g["etiquetas"], g["valores"], g["colores"])):
        L.rect(xl, y + 18 * i, 9, 9, c)
        _texto1(L, xl + 15, y + 18 * i + 4.5, 150, e, 10.2)
        _texto1(L, xl + 130, y + 18 * i + 4.5, wl - 130, f"{v:,.0f} · {v / total * 100 if total else 0:.1f}%", 10.2,
                alinear="der", negrita=True)


def _mapa(L, x, y, w, h, g, estados):
    vals = {k: v for k, v in g["valores"].items() if v is not None}
    maximo = max(vals.values(), default=0) or 1
    top = sorted(vals.items(), key=lambda kv: -kv[1])
    total = sum(vals.values())
    ancho = w > 600  # a lámina completa la lista va a la derecha; en media lámina, abajo
    n_top = 10
    wm = w - 260 if ancho else w
    alto_lista = 0 if ancho else 5 * 14 + 24
    if estados:
        # El lienzo de proyectar_estados mide 600 × 285, con el país entre x = 112 y 488
        k = min(wm / 384, (h - alto_lista - 34) / 262)
        ox, oy = x + (wm - 376 * k) / 2 - 112 * k, y + 4 - 20 * k
        svg = "".join(f"<path d='{estados[c]['d']}' stroke='#B9A58E' stroke-width='0.5' fill='"
                      f"{_interpolar(g['escala'], v / maximo) if v is not None else COLORES['mapa_cero']}'>"
                      f"<title>{html.escape(g['nombres'].get(c, c))}</title></path>"
                      for c, v in g["valores"].items() if c in estados)
        dibujar_svg(L, f"<svg viewBox='0 0 600 285'>{svg}</svg>", ox, oy, 600 * k)
        yb = y + 4 + 262 * k + 6
        xe, we, pasos = x + wm / 2 - 90, 180, 30
        for i in range(pasos):
            L.rect(xe + we * i / pasos, yb, we / pasos + 0.3, 7, _interpolar(g["escala"], (i + 0.5) / pasos))
        _texto1(L, xe - 60, yb + 3.5, 55, "0", 8.5, alinear="der")
        _texto1(L, xe + we + 5, yb + 3.5, 90, f"{maximo:,.{g['dec']}f}", 8.5)
        _texto1(L, xe, yb + 15, we, g["unidad"], 8.5, alinear="centro")
    else:
        _aviso(L, x, y + 20, wm, "No se pudo cargar el mapa de estados.")
    rotulo = f"Entidades con más {g['unidad'][:1].lower()}{g['unidad'][1:]}"
    medio = "por UE" in g["unidad"]  # un promedio no se puede sumar ni expresar como % del total

    def fila(xx, yy, ww, i):
        c, v = top[i]
        t = f"{v:,.{g['dec']}f}" + ("" if medio or not total else f" ({v / total * 100:.1f}%)")
        _texto1(L, xx, yy, ww, f"{i + 1}. {g['nombres'].get(c, c)}", 10 if ancho else 9)
        _texto1(L, xx, yy, ww, t, 10 if ancho else 9, alinear="der", negrita=True)

    if ancho:
        xl = x + wm + 20
        _texto1(L, xl, y + 20, 230, rotulo, 10.2, negrita=True)
        for i in range(min(n_top, len(top))):
            fila(xl, y + 42 + 19 * i, 230, i)
        return
    yl, wc = y + h - 5 * 14 - 16, (w - 24) / 2
    _texto1(L, x, yl, w, rotulo, 9.5, negrita=True)
    for i in range(min(n_top, len(top))):
        fila(x + (wc + 24) * (i // 5), yl + 16 + 14 * (i % 5), wc, i)


def _ied(L, x, y, w, h, g):
    """Medias donas en cuadrícula, con el nombre arriba; hasta tres en media lámina van en lista, con el nombre a la izquierda."""
    n = len(g["niveles"])
    ancho = w > 600 or n == 1 or n > 3
    radio = lambda c: min(112, w / c * 0.42, h / math.ceil(n / c) - 86)  # noqa: E731
    col = max(range(1, n + 1), key=lambda c: (radio(c), c))  # columnas que dejan las donas más grandes
    fil = math.ceil(n / col)
    for i, v in enumerate(g["niveles"]):
        nombre = [par(html.escape(f"{v['codigo']} {v['nombre']}"), True)]
        if ancho:
            wc, hc = w / col, h / fil
            resto = col - n % col if n % col and i >= n - n % col else 0  # el último renglón incompleto va centrado
            xc, wt, r1 = x + wc * (i % col + resto / 2) + 10, wc - 20, radio(col)
            cx, cy = xc + wt / 2, y + hc * (i // col) + hc / 2 + r1 / 2 + (14 if fil > 1 else -6)
            tam = ajustar(nombre, wt, 42, 12, 8)
            L.texto(xc, cy - r1 - 14 - alto_texto(nombre, wt, tam), wt, nombre, tam, alinear="centro")
        else:
            hc = h / n
            r1 = min(80, (hc - 44) * 0.95)
            cx, cy, wt = x + w - 100, y + hc * i + (hc + r1) / 2 - 12, w - 200
            tam = ajustar(nombre, wt, hc - 16, 11, 8)
            L.texto(x, y + hc * i + (hc - alto_texto(nombre, wt, tam)) / 2, wt, nombre, tam)
            if i:
                _linea(L, x, y + hc * i, x + w, y + hc * i, RESTO, 0.8)
        if v["part"] is None:
            L.texto(cx - 95, cy - r1 / 2 - 12, 190, [par(v["monto"], True), par(html.escape(v["aviso"]), antes=6)], 10.2,
                    alinear="centro")
            continue
        k, corte = r1 / 84, -180 + 180 * v["part"]
        if v["part"] < 1:
            L.trazo([arco(cx, cy, r1, r1 * 0.643, corte, 0)], RESTO)
        if v["part"] > 0:
            L.trazo([arco(cx, cy, r1, r1 * 0.643, -180, corte)], COLORES["titulo"])
        _texto1(L, cx - 60, cy - 21 * k, 120, f"{v['part'] * 100:.1f}%", 19 * k, COLORES["titulo"], "centro", True)
        _texto1(L, cx - 60, cy - 2 * k, 120, v["de"], max(7.5, 10 * k), alinear="centro")
        _texto1(L, cx - 90, cy + 20 * k, 180, v["monto"], 15.5 * k, alinear="centro", negrita=True)


def _dos_renglones(texto: str, ancho: float, tam: float, negrita: bool) -> list[str]:
    """Parte el texto en uno o dos renglones; lo que no quepa en el segundo se recorta."""
    if _ancho(texto, negrita, False, tam) <= ancho:
        return [texto]
    palabras, n = texto.split(" "), 1
    while n < len(palabras) and _ancho(" ".join(palabras[:n + 1]), negrita, False, tam) <= ancho:
        n += 1
    return [" ".join(palabras[:n]), _recorta(" ".join(palabras[n:]), ancho, tam)] if n < len(palabras) else [_recorta(texto, ancho, tam)]


def _tabla(L, x, y, w, h, g):
    """Primera columna de texto y las demás de cifras; con "total", el último renglón va resaltado."""
    filas, n_c = g["filas"], len(g["columnas"])
    alto = min(32, h / (len(filas) + 1))
    tam = max(6, min(11, alto * 0.48))
    wc = min(120, max(_ancho(f[j], True, False, tam) for f in [g["columnas"], *filas] for j in range(1, n_c)) + 18)
    anchos = [w - wc * (n_c - 1)] + [wc] * (n_c - 1)
    todas = [g["columnas"], *filas]
    es_total = lambda i: g.get("total") and i == len(filas)  # noqa: E731
    nombre = lambda i, v: (_dos_renglones(v, anchos[0] - 18, tam, i == 0 or bool(es_total(i)))  # noqa: E731
                           if alto >= tam * 2.4 else [_recorta(v, anchos[0] - 18, tam)])
    fondo = lambda i: COLORES["titulo"] if i == 0 else "#EBDDCB" if es_total(i) else "#FFFFFF" if i % 2 else COLORES["panel"]  # noqa: E731
    if isinstance(L, LienzoPptx):
        t = L.s.add_table(len(todas), n_c, Pt(x), Pt(y), Pt(w), Pt(alto * len(todas))).table
        for j, a in enumerate(anchos):
            t.columns[j].width = Pt(a)
        for i, fila in enumerate(todas):
            t.rows[i].height = Pt(alto)
            for j, v in enumerate(fila):
                c = t.cell(i, j)
                c.fill.solid()
                c.fill.fore_color.rgb = _rgb(fondo(i))
                c.margin_top = c.margin_bottom = Pt(1)
                c.margin_left = c.margin_right = Pt(5)
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = c.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.RIGHT if j else PP_ALIGN.LEFT
                r = p.add_run()
                r.text = v if j else " ".join(nombre(i, v))
                _letra(r.font, round(tam, 1))
                r.font.bold = i == 0 or bool(es_total(i))
                r.font.color.rgb = _rgb("#FFFFFF" if i == 0 else TEXTO)
        return
    for i, fila in enumerate(todas):
        yy, xx = y + alto * i, x
        L.rect(x, yy, w, alto, fondo(i))
        for j, v in enumerate(fila):
            renglones = [v] if j else nombre(i, v)
            for k, t in enumerate(renglones):
                _texto1(L, xx + 6, yy + alto / 2 + (k - (len(renglones) - 1) / 2) * tam * 1.15, anchos[j] - 12, t, tam,
                        "#FFFFFF" if i == 0 else TEXTO, "der" if j else "izq", i == 0 or bool(es_total(i)))
            xx += anchos[j]


def _grafica(L, x, y, w, h, g, estados):
    nativo = isinstance(L, LienzoPptx)
    if g["tipo"] == "barras":
        (_barras_pptx if nativo else _barras_trazos)(L, x, y, w, h, g)
    elif g["tipo"] == "xy":
        (_xy_pptx if nativo else _xy_trazos)(L, x, y, w, h, g)
    elif g["tipo"] == "balanza":
        (_balanza_pptx if nativo else _balanza_trazos)(L, x, y, w, h, g)
    elif g["tipo"] == "dona":
        _dona(L, x, y, w, h, g)
    elif g["tipo"] == "mapa":
        _mapa(L, x, y, w, h, g, estados)
    elif g["tipo"] == "ied":
        _ied(L, x, y, w, h, g)
    elif g["tipo"] == "tabla":
        _tabla(L, x, y, w, h, g)


# --------------------------------------------------------------------------------------
# Láminas
# --------------------------------------------------------------------------------------
MAX_GRAFICAS = 4
NECESITAN_ALTO = {"mapa", "dona", "ied"}  # no se leen en un cuarto de lámina


def cupo(graficas: list[dict]) -> int:
    """Cuántas gráficas admite una lámina que lleva `graficas`."""
    return 2 if any(g["spec"]["tipo"] in NECESITAN_ALTO for g in graficas) else MAX_GRAFICAS


def laminas_graficas(L, laminas: list[dict], estados: dict | None) -> None:
    """laminas: [{"titulo", "graficas": [{"titulo", "fuente", "spec"}]}], con 1 a 4 gráficas cada una.

    Una ocupa toda la lámina, dos van lado a lado, y con tres o cuatro hay dos renglones."""
    for lam in laminas:
        graficas = lam["graficas"]
        if not graficas:
            continue
        L.hoja()
        # Las gráficas de una lámina suelen compartir fuente y notas: cada frase se escribe una sola vez
        fuentes = list(dict.fromkeys(f for g in graficas for f in re.split(r"(?<=\.)\s+(?=[A-ZÁÉÍÓÚ*])", g["fuente"])))
        y0, fin = _marco(L, {"titulo": lam["titulo"], "notas": "Fuente: " + html.escape(" ".join(fuentes))})
        renglones = [graficas[i:i + 2] for i in range(0, len(graficas), 2)]
        alto = (fin - y0 - 10 * (len(renglones) - 1)) / len(renglones)
        for k, renglon in enumerate(renglones):
            yr = y0 + (alto + 10) * k
            w = (ANCHO - 2 * MARGEN - 18 * (len(renglon) - 1)) / len(renglon)
            # Los títulos pueden ocupar uno o dos renglones: los paneles empiezan a la misma altura
            y = max(_seccion(L, MARGEN + (w + 18) * i, yr, w, html.escape(g["titulo"])) for i, g in enumerate(renglon))
            for i, g in enumerate(renglon):
                x = MARGEN + (w + 18) * i
                L.rect(x, y, w, yr + alto - y, COLORES["panel"])
                _grafica(L, x + 10, y + 8, w - 20, yr + alto - y - 14, g["spec"], estados)


class LienzoSvg(LienzoPdf):
    """Vista previa: una <svg> por lámina con el mismo acomodo que la descarga."""
    def __init__(self):  # noqa: D107 - no usa el Canvas de reportlab
        self.hojas: list[list[str]] = []

    def hoja(self) -> None:
        self.hojas.append([])

    @staticmethod
    def _est(relleno, linea, grosor, guiones=False) -> str:
        return (f"fill='{relleno or 'none'}'" + (f" stroke='{linea}' stroke-width='{grosor:.2f}'" if linea else "")
                + (" stroke-dasharray='3 2'" if guiones else ""))

    def rect(self, x, y, w, h, relleno=None, linea=None, grosor=0.75, nombre=""):
        self.hojas[-1].append(f"<rect x='{x:.1f}' y='{y:.1f}' width='{w:.2f}' height='{h:.2f}' "
                              f"{self._est(relleno, linea, grosor)}/>")

    def circulo(self, x, y, r, relleno=None, linea=None, grosor=0.6):
        self.hojas[-1].append(f"<circle cx='{x:.1f}' cy='{y:.1f}' r='{r:.1f}' {self._est(relleno, linea, grosor)}/>")

    def trazo(self, contornos, relleno=None, linea=None, grosor=0.75, guiones=False, cerrado=True, nombre=""):
        d = "".join("M" + "L".join(f"{x:.1f} {y:.1f}" for x, y in xy) + ("Z" if cerrado else "") for xy in contornos)
        t = f"<title>{html.escape(nombre)}</title>" if nombre else ""
        self.hojas[-1].append(f"<path d='{d}' {self._est(relleno, linea, grosor, guiones)}>{t}</path>")

    def texto(self, x, y, w, parrafos, tam, color=TEXTO, alinear="izq", nombre=""):
        for p in parrafos:
            y += p["antes"]
            for i, fila in enumerate(_renglones(p, w, tam)):
                base, s = y + tam * 0.97, _sangria(p, tam)
                if p["nivel"] and i == 0:
                    self.circulo(x + s - tam * 0.62, base - tam * 0.3, tam * 0.16, color)
                xi = x + s + {"izq": 0, "centro": (w - s) / 2, "der": w - s}[alinear]
                ancla = {"izq": "start", "centro": "middle", "der": "end"}[alinear]
                tr = "".join(f"<tspan font-weight='{700 if n else 400}'"
                             + (f" font-size='{tam * 0.66:.1f}' dy='{-tam * 0.34:.1f}'" if e else "")
                             + f">{html.escape(t)}</tspan>" + (f"<tspan dy='{tam * 0.34:.1f}'>\u200b</tspan>" if e else "")
                             for t, n, e, _ in fila)
                self.hojas[-1].append(f"<text x='{xi:.1f}' y='{base:.1f}' font-size='{tam:.1f}' fill='{color}' "
                                      f"text-anchor='{ancla}' xml:space='preserve'>{tr}</text>")
                y += tam * INTERLINEA

    def html(self) -> str:
        return "".join(
            f"<div class='lam-marco'><div class='lam'><svg viewBox='0 0 {ANCHO} {ALTO}' role='img' "
            f"aria-label='Lámina de gráficas {i}' style='width:100%;height:auto;display:block' "
            f"font-family='{FUENTE}, Helvetica, sans-serif'>{''.join(h)}</svg></div></div>"
            for i, h in enumerate(self.hojas, 1))


def html_graficas(laminas: list[dict], estados: dict | None) -> str:
    L = LienzoSvg()
    laminas_graficas(L, laminas, estados)
    return L.html()


def _generar(lienzo, titulo, resumenes, laminas, estados) -> bytes:
    L = lienzo(titulo)
    for resumen in resumenes:
        lamina_1(L, resumen)
    laminas_graficas(L, laminas, estados)
    return L.bytes()


def presentacion_pptx(titulo: str, resumenes: list[dict], laminas: list[dict], estados: dict | None) -> bytes:
    """resumenes: datos de las láminas de resumen, una por actividad; siempre van al principio."""
    return _generar(LienzoPptx, titulo, resumenes, laminas, estados)


def presentacion_pdf(titulo: str, resumenes: list[dict], laminas: list[dict], estados: dict | None) -> bytes:
    return _generar(LienzoPdf, titulo, resumenes, laminas, estados)

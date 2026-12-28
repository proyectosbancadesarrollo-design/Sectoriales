"""
Dibujo de la lámina de la pestaña «Presentación» de v_prueba.py.

Aquí solo hay formato: recibe los datos ya calculados y devuelve el HTML de dos láminas 16:9 (mapa, donas y
líneas en SVG). Los tamaños están en `cqw`, así que toda la lámina escala con su ancho, como una diapositiva.
Para cambiar los colores, edita COLORES.
"""

from __future__ import annotations

import html
import math

COLORES = {
    "titulo": "#761B37",       # título y líneas de sección
    "acento": "#977547",       # línea bajo el título
    "texto": "#1F1A17",
    "tenue": "#5F5650",        # notas al pie
    "panel": "#FAF5EF",        # fondo de los paneles
    "escalones": ["#F3E9DD", "#F7F0E7", "#FBF7F2"],  # sector, subsector, rama
    "mapa_cero": "#E4DACD",
    "mapa": ["#EBCBD3", "#D08A9D", "#A9455F", "#761B37", "#4A0E21"],  # de menos a más UE
    "tamano": {"Micro": "#D9C3A3", "PyME": "#977547", "Grande": "#761B37"},
}

NOMBRE_CORTO = {"Ciudad de México": "CDMX", "Estado de México": "México", "Baja California Sur": "B. C. Sur",
                "Baja California": "B. California"}

# Lienzo del mapa (unidades SVG)
ANCHO, ALTO = 600, 285
MAPA_X0, MAPA_X1, MAPA_Y0 = 112, 488, 22
MAX_ENTIDADES = 8


def _e(t) -> str:
    return html.escape(str(t))


# --------------------------------------------------------------------------------------
# Mapa
# --------------------------------------------------------------------------------------
def proyectar_estados(geojson: dict) -> dict[str, dict]:
    """GeoJSON → {nombre: {"d": trazo SVG, "c": (x, y) centro del polígono mayor}} en el lienzo del mapa."""
    def poligonos(g):
        return [g["coordinates"]] if g["type"] == "Polygon" else g["coordinates"]

    puntos = [p for f in geojson["features"] for pol in poligonos(f["geometry"]) for p in pol[0]]
    lon0, lon1 = min(p[0] for p in puntos), max(p[0] for p in puntos)
    lat1 = max(p[1] for p in puntos)
    k = math.cos(math.radians(24))
    esc = (MAPA_X1 - MAPA_X0) / ((lon1 - lon0) * k)

    salida = {}
    for f in geojson["features"]:
        trazos, mayor = [], (-1.0, (0.0, 0.0))
        for pol in poligonos(f["geometry"]):
            for i, anillo in enumerate(pol):
                xy = []
                for p in anillo:
                    q = (round(MAPA_X0 + (p[0] - lon0) * k * esc, 1), round(MAPA_Y0 + (lat1 - p[1]) * esc, 1))
                    if not xy or q != xy[-1]:
                        xy.append(q)
                if len(xy) < 3:
                    continue
                trazos.append("M" + "L".join(f"{x} {y}" for x, y in xy) + "Z")
                if i == 0:
                    a = cx = cy = 0.0
                    for (xa, ya), (xb, yb) in zip(xy, xy[1:] + xy[:1]):
                        c = xa * yb - xb * ya
                        a, cx, cy = a + c, cx + (xa + xb) * c, cy + (ya + yb) * c
                    if abs(a) > mayor[0] and a:
                        mayor = (abs(a), (cx / (3 * a), cy / (3 * a)))
        salida[f["properties"]["name"]] = {"d": "".join(trazos), "c": mayor[1]}
    return salida


def separar_entidades(conteo: list[dict]) -> tuple[list[dict], int, int]:
    """(entidades que se rotulan, UE de las demás, número de las demás). Una sola restante se rotula."""
    con = sorted((c for c in conteo if c["n"] > 0), key=lambda c: (-c["n"], c["entidad"]))
    corte = len(con) if len(con) <= MAX_ENTIDADES + 1 else MAX_ENTIDADES
    return con[:corte], int(sum(c["n"] for c in con[corte:])), len(con) - corte


def svg_mapa(conteo: list[dict], estados: dict[str, dict]) -> str:
    """conteo: [{"entidad", "geo", "n"}] de las 32 entidades."""
    total = sum(c["n"] for c in conteo)
    maximo = max((c["n"] for c in conteo), default=0)
    escala = COLORES["mapa"]
    p = [f"<svg viewBox='0 0 {ANCHO} {ALTO}' role='img' aria-label='Mapa de unidades económicas grandes "
         f"por entidad federativa' style='width:100%;height:auto;display:block'>"]
    for c in conteo:
        e = estados.get(c["geo"])
        if e is None:
            continue
        color = (COLORES["mapa_cero"] if c["n"] == 0
                 else escala[min(len(escala) - 1, math.ceil(c["n"] / maximo * len(escala)) - 1)])
        p.append(f"<path d='{e['d']}' fill='{color}' stroke='#FFFFFF' stroke-width='0.7'>"
                 f"<title>{_e(c['entidad'])}: {c['n']:,.0f} UE</title></path>")

    rotuladas, n_otras, num_otras = separar_entidades(conteo)
    rotuladas = [c for c in rotuladas if c["geo"] in estados]
    por_x = sorted(rotuladas, key=lambda c: estados[c["geo"]]["c"][0])
    mitad = len(por_x) // 2 if num_otras else math.ceil(len(por_x) / 2)
    texto = COLORES["texto"]
    for lado, grupo in (("izq", por_x[:mitad]), ("der", por_x[mitad:])):
        grupo = sorted(grupo, key=lambda c: estados[c["geo"]]["c"][1])
        y_fin = ALTO - (62 if lado == "izq" and num_otras else 22)
        y_ini = 40
        for i, c in enumerate(grupo):
            y = (y_ini + y_fin) / 2 if len(grupo) == 1 else y_ini + (y_fin - y_ini) * i / (len(grupo) - 1)
            cx, cy = estados[c["geo"]]["c"]
            xt, ancla, xq, xl = (0, "start", 112, 98) if lado == "izq" else (ANCHO, "end", 488, 502)
            p.append(f"<polyline points='{xl},{y - 4:.1f} {xq},{y - 4:.1f} {cx:.1f},{cy:.1f}' fill='none' "
                     f"stroke='{texto}' stroke-width='0.8' stroke-dasharray='3 2'/>"
                     f"<circle cx='{cx:.1f}' cy='{cy:.1f}' r='2.2' fill='{texto}' stroke='#FFFFFF' stroke-width='0.8'/>"
                     f"<text x='{xt}' y='{y - 7:.1f}' text-anchor='{ancla}' font-size='12.5' font-weight='600' "
                     f"fill='{texto}'>{_e(NOMBRE_CORTO.get(c['entidad'], c['entidad']))}</text>"
                     f"<text x='{xt}' y='{y + 8:.1f}' text-anchor='{ancla}' font-size='12.5' fill='{texto}'>"
                     f"{c['n']:,.0f} UE ({c['n'] / total * 100:.1f}%)</text>")
    if num_otras:
        p.append(f"<text x='0' y='{ALTO - 21}' font-size='12.5' font-weight='600' fill='{texto}'>"
                 f"Otras {num_otras} entidades</text><text x='0' y='{ALTO - 6}' font-size='12.5' fill='{texto}'>"
                 f"{n_otras:,.0f} UE ({n_otras / total * 100:.1f}%)</text>")
    p.append("</svg>")
    return "".join(p)


# --------------------------------------------------------------------------------------
# Dona
# --------------------------------------------------------------------------------------
def svg_dona(tamanos: list[tuple[str, float]]) -> str:
    """Dona con el total al centro; tamanos = [(Micro | PyME | Grande, UE)]."""
    total = sum(v for _, v in tamanos)
    r, circ = 40, 2 * math.pi * 40
    p = ["<svg viewBox='0 0 110 110' role='img' aria-label='Unidades económicas por tamaño' "
         "style='width:100%;height:auto;display:block'>"]
    avance = 0.0
    for nombre, v in tamanos:
        if v <= 0:
            continue
        largo = v / total * circ
        hueco = 0.8 if v < total else 0
        p.append(f"<circle cx='55' cy='55' r='{r}' fill='none' stroke='{COLORES['tamano'][nombre]}' "
                 f"stroke-width='19' stroke-dasharray='{max(largo - hueco, 0.4):.2f} {circ:.2f}' "
                 f"stroke-dashoffset='{-avance:.2f}' transform='rotate(-90 55 55)'>"
                 f"<title>{nombre}: {v:,.0f} UE ({v / total * 100:.1f}%)</title></circle>")
        avance += largo
    tam = 13 if total < 1e6 else 10.5
    p.append(f"<text x='55' y='56' text-anchor='middle' font-size='{tam}' font-weight='700' "
             f"fill='{COLORES['texto']}'>{total:,.0f}</text><text x='55' y='68' text-anchor='middle' font-size='9' "
             f"fill='{COLORES['texto']}'>UE</text></svg>")
    return "".join(p)


# --------------------------------------------------------------------------------------
# Lámina
# --------------------------------------------------------------------------------------
CSS = f"""
<style>
html {{ overflow-y:hidden; }}  /* el iframe toma la altura de la lámina; sin barra propia */
body {{ margin:0; font-family:'Source Sans', 'Source Sans Pro', 'Segoe UI', Arial, sans-serif; }}
.lam-marco {{ overflow-x:auto; }}
.lam {{ container-type:inline-size; min-width:860px; background:#fff; border:1px solid #E3D9CC;
        color:{COLORES['texto']}; }}
.lam-hoja {{ font-size:1.06cqw; line-height:1.32; min-height:56.25cqw; box-sizing:border-box;
             padding:1.5em 1.8em 1em; display:flex; flex-direction:column; gap:.9em; }}
.lam-hoja * {{ box-sizing:border-box; }}
.lam-titulo {{ font-size:2em; line-height:1.15; font-weight:700; color:{COLORES['titulo']};
               border-bottom:.12em solid {COLORES['acento']}; padding-bottom:.3em; }}
.lam-cuerpo {{ flex:1; display:grid; grid-template-columns:31fr 69fr; gap:1.6em; }}
.lam-col {{ display:flex; flex-direction:column; gap:.7em; min-width:0; }}
.lam-sec {{ font-weight:700; font-size:1.12em; border-bottom:.16em solid {COLORES['titulo']}; padding-bottom:.25em; }}
.lam-bloque {{ padding:.55em .8em .6em; }}
.lam-bloque ul, .lam-vin {{ list-style:disc; margin:.15em 0 0; padding-left:1.2em; }}
.lam-bloque ul ul {{ list-style:circle; margin:0; }}
.lam-bloque li, .lam-vin li {{ font-size:1em; margin:0; padding:0; }}
.lam-vin li + li {{ margin-top:.7em; }}
.lam-caja {{ border:1px solid {COLORES['acento']}; padding:.55em .8em; margin-left:2.6em; }}
.lam-caja u {{ font-weight:700; }}
.lam-panel {{ background:{COLORES['panel']}; padding:.8em 1em; display:grid; gap:1.4em; align-items:center; }}
.lam-mapa {{ grid-template-columns:72fr 28fr; }}
.lam-dona {{ grid-template-columns:21fr 33fr 46fr; flex:1; }}
.lam-sub {{ font-weight:700; margin-bottom:.4em; }}
.lam-rs {{ align-self:start; }}
.lam-ley {{ display:grid; grid-template-columns:auto 1fr auto; gap:.35em .6em; align-items:center; }}
.lam-ley span, .lam-ley b {{ white-space:nowrap; }}
.lam-ley i {{ width:.9em; height:.9em; display:block; }}
.lam-ley b {{ text-align:right; font-variant-numeric:tabular-nums; }}
.lam-nota {{ font-size:.78em; line-height:1.35; color:{COLORES['tenue']}; }}
.lam-marco + .lam-marco {{ margin-top:18px; }}
.lam-dos {{ grid-template-columns:1fr 1fr; align-content:start; }}
.lam-ancho {{ grid-column:1 / -1; }}
.lam-ied {{ background:{COLORES['panel']}; padding:.8em 1em; display:grid; grid-template-columns:repeat(3, 1fr);
            gap:.4em 2em; text-align:center; }}
.lam-ied svg {{ max-width:19em; margin:0 auto; }}
.lam-ied > b {{ align-self:end; }}
.lam-ied p {{ margin:.8em 0 0; }}
.lam-graf {{ background:{COLORES['panel']}; padding:.6em 1em; }}
.lam sup {{ font-size:.68em; line-height:0; }}
</style>
"""


def _bloque(b: dict, i: int) -> str:
    i = b.get("escalon", i)  # varios códigos del mismo nivel comparten sangría y color
    items = []
    for ind in b["indicadores"]:
        sub = "".join(f"<li>{s}</li>" for s in ind["detalle"])
        items.append(f"<li>{ind['titulo']}" + (f"<ul>{sub}</ul>" if sub else "") + "</li>")
    cuerpo = f"<ul>{''.join(items)}</ul>" if items else "<div>Sin PIB ni encuesta publicados a este nivel.</div>"
    return (f"<div class='lam-bloque' style='margin-left:{1.3 * i}em;background:{COLORES['escalones'][i]}'>"
            f"<b>{_e(b['codigo'])} / {_e(b['nombre'])}&nbsp;/</b>{cuerpo}</div>")


def _caja(c: dict | None) -> str:
    if not c:
        return ""
    lista = ", ".join((f"<u>{_e(n)} ({_e(k)})</u>" if k in c["elegidos"] else f"{_e(n)} ({_e(k)})")
                      for k, n in c["hijos"])
    return f"<div class='lam-caja'>{_e(c['intro'])} {lista}.</div>"


def html_lamina(L: dict) -> str:
    """L: titulo, codigo, bloques, caja, denue (codigo, nombre, mapa, razones, tamanos, vinetas), notas.
    Los textos de `indicadores` y `notas` ya vienen en HTML; todo lo demás se escapa aquí."""
    izq = ("<div class='lam-sec'>Composición del PIB, ingresos y ocupación</div>"
           + "".join(_bloque(b, i) for i, b in enumerate(L["bloques"])) + _caja(L["caja"]))
    D = L["denue"]
    if D is None:
        der = "<div class='lam-panel'>El DENUE no tiene establecimientos registrados para esta actividad.</div>"
    else:
        if D["mapa"] is None:
            mapa = "<div>No se pudo cargar el mapa de estados.</div>"
        elif D["mapa"] == "":
            mapa = "<div>No hay establecimientos de más de 100 personas ocupadas en esta actividad.</div>"
        else:
            mapa = D["mapa"]
        razones = ("<ul class='lam-vin' style='margin:0'>"
                   + "".join(f"<li style='margin:0'>{_e(r)}</li>" for r in D["razones"]) + "</ul>"
                   if D["razones"] else "Sin razones sociales registradas.")
        total = sum(v for _, v in D["tamanos"])
        rangos = {"Micro": "0 a 10", "PyME": "11 a 100", "Grande": "101 y más"}
        ley = "".join(f"<i style='background:{COLORES['tamano'][n]}'></i><span>{n} ({rangos[n]})</span>"
                      f"<b>{v:,.0f} · {v / total * 100:.1f}%</b>" for n, v in D["tamanos"])
        vin = "".join(f"<li>{_e(v)}</li>" for v in D["vinetas"])
        der = (f"<div class='lam-sec'>Unidades Económicas grandes<sup>5</sup> por entidad federativa y principales "
               f"empresas – {_e(D['codigo'])} –</div>"
               f"<div class='lam-panel lam-mapa'><div>{mapa}</div><div class='lam-rs'><div class='lam-sub'>"
               f"Razones sociales con establecimientos más grandes</div>{razones}</div></div>"
               f"<div class='lam-sec'>Tamaño de las Unidades Económicas<sup>6</sup>: {_e(D['nombre'])} "
               f"– {_e(D['codigo'])} –</div>"
               f"<div class='lam-panel lam-dona'><div>{svg_dona(D['tamanos'])}</div>"
               f"<div><div class='lam-sub'>Total de unidades y porcentaje</div><div class='lam-ley'>{ley}</div></div>"
               f"<ul class='lam-vin'>{vin}</ul></div>")
    return ("<div class='lam-marco'><div class='lam'><div class='lam-hoja'>"
            f"<div class='lam-titulo'>{_e(L['titulo'])} – {_e(L['codigo'])} –</div>"
            f"<div class='lam-cuerpo'><div class='lam-col'>{izq}</div><div class='lam-col'>{der}</div></div>"
            f"<div class='lam-nota'>{L['notas']}</div></div></div></div>")


# --------------------------------------------------------------------------------------
# Segunda lámina: IED e índices anuales
# --------------------------------------------------------------------------------------
def svg_media_dona(part: float, monto: str, de: str) -> str:
    """Media dona: la participación (0 a 1) en guinda desde la izquierda y el resto en dorado claro."""
    r, largo = 40, math.pi * 40
    arco = f"M15 52 A{r} {r} 0 0 1 95 52"
    t = COLORES["texto"]
    return (f"<svg viewBox='0 0 110 78' role='img' aria-label='{part * 100:.1f}% {_e(de)}, {_e(monto)}' "
            f"style='width:100%;height:auto;display:block'>"
            f"<path d='{arco}' fill='none' stroke='#E4D3BC' stroke-width='17'/>"
            f"<path d='{arco}' fill='none' stroke='{COLORES['titulo']}' stroke-width='17' "
            f"stroke-dasharray='{part * largo:.2f} {largo + 1:.2f}'/>"
            f"<text x='55' y='44' text-anchor='middle' font-size='12' font-weight='700' fill='{COLORES['titulo']}'>"
            f"{part * 100:.1f}%</text><text x='55' y='53' text-anchor='middle' font-size='6.5' fill='{t}'>{_e(de)}</text>"
            f"<text x='55' y='71' text-anchor='middle' font-size='10' font-weight='700' fill='{t}'>{_e(monto)}</text></svg>")


def escala_eje(series: list[dict]) -> tuple[float, float, float]:
    """(mínimo, máximo, paso) del eje vertical; siempre incluye el 100."""
    vals = [v for s in series for v in s["valores"].values()] + [100]
    amplitud = max(vals) - min(vals) or 1
    base = 10 ** math.floor(math.log10(amplitud / 5))
    paso = next(m * base for m in (1, 2, 5, 10) if amplitud / (m * base) <= 6)
    v0, v1 = math.floor(min(vals) / paso) * paso, math.ceil(max(vals) / paso) * paso
    if v0 == v1:
        v1 += paso
    return v0, v1, paso


def svg_lineas(series: list[dict]) -> str:
    """Líneas anuales; series = [{"nombre", "valores": {año: índice}}], como máximo dos."""
    ancho, alto, x0, x1, y0, y1 = 560, 235, 34, 520, 12, 188
    colores, texto = [COLORES["titulo"], COLORES["acento"]], COLORES["texto"]
    anios = sorted({a for s in series for a in s["valores"]})
    v0, v1, paso = escala_eje(series)

    def px(a):
        return x0 + 12 + (x1 - x0 - 24) * (a - anios[0]) / max(anios[-1] - anios[0], 1)

    def py(v):
        return y1 - (y1 - y0) * (v - v0) / (v1 - v0)

    dec = 0 if paso >= 1 else 1
    p = [f"<svg viewBox='0 0 {ancho} {alto}' role='img' aria-label='{_e(' y '.join(s['nombre'] for s in series))}' "
         f"style='width:100%;height:auto;display:block'>",
         f"<path d='M{x0} {y0}V{y1}H{x1}' fill='none' stroke='{texto}' stroke-width='0.8'/>"]
    for i in range(round((v1 - v0) / paso) + 1):
        y = py(v0 + i * paso)
        p.append(f"<path d='M{x0 - 4} {y:.1f}H{x0}' stroke='{texto}' stroke-width='0.8'/><text x='{x0 - 7}' "
                 f"y='{y + 4:.1f}' text-anchor='end' font-size='11.5' fill='{texto}'>{v0 + i * paso:.{dec}f}</text>")
    p.append(f"<path d='M{x0} {py(100):.1f}H{x1}' stroke='{COLORES['tenue']}' stroke-width='0.6' stroke-dasharray='3 3'/>")
    for a in anios:
        p.append(f"<text x='{px(a):.1f}' y='{y1 + 16}' text-anchor='middle' font-size='11.5' fill='{texto}'>{a}</text>")
    fines = [py(s["valores"][max(s["valores"])]) + 4 for s in series]
    if len(fines) == 2 and abs(fines[0] - fines[1]) < 13:  # etiquetas finales encimadas: se separan
        medio, signo = sum(fines) / 2, 1 if fines[0] >= fines[1] else -1
        fines = [medio + signo * 6.5, medio - signo * 6.5]
    x_ley = 6
    for i, s in enumerate(series):
        pts, c = sorted(s["valores"].items()), colores[i]
        p.append(f"<polyline points='{' '.join(f'{px(a):.1f},{py(v):.1f}' for a, v in pts)}' fill='none' "
                 f"stroke='{c}' stroke-width='2'/>")
        for a, v in pts:
            forma = (f"<circle cx='{px(a):.1f}' cy='{py(v):.1f}' r='3.6' fill='{c}'>" if i == 0 else
                     f"<rect x='{px(a) - 3.3:.1f}' y='{py(v) - 3.3:.1f}' width='6.6' height='6.6' fill='{c}'>")
            p.append(f"{forma}<title>{_e(s['nombre'])}, {a}: {v:.1f}</title></{'circle' if i == 0 else 'rect'}>")
        p.append(f"<text x='{px(pts[-1][0]) + 9:.1f}' y='{fines[i]:.1f}' font-size='12.5' font-weight='700' "
                 f"fill='{c}'>{pts[-1][1]:.0f}</text>")
        if len(series) > 1:
            p.append(f"<rect x='{x_ley}' y='{alto - 14}' width='9' height='9' fill='{c}'/><text x='{x_ley + 14}' "
                     f"y='{alto - 5.5}' font-size='11.5' fill='{texto}'>{_e(s['nombre'])}</text>")
            x_ley += 28 + 5.4 * len(s["nombre"])
    p.append("</svg>")
    return "".join(p)


def _grafica(g: dict | None, sup: str, vacio: str) -> str:
    if g is None:
        return f"<div class='lam-sec'>{vacio}</div><div class='lam-panel'>Sin serie anual para esta actividad.</div>"
    return (f"<div class='lam-sec'>{_e(g['titulo'])}: {_e(g['nombre'])} – {_e(g['codigo'])} –<sup>{sup}</sup></div>"
            f"<div class='lam-graf'><div>{_e(g['unidad'])}</div>{svg_lineas(g['series'])}</div>")


def html_lamina_2(L: dict) -> str:
    """L: titulo, codigo, ied (rotulo, niveles), produccion, ocupacion, notas (HTML)."""
    if L["ied"]:
        niveles = L["ied"]["niveles"]
        ied = ("".join(f"<b>{_e(n['codigo'])} {_e(n['nombre'])}</b>" for n in niveles)
               + "<i></i>" * (3 - len(niveles))
               + "".join(f"<div>{svg_media_dona(n['part'], n['monto'], n['de'])}</div>" if n["part"] is not None
                         else f"<div><p><b>{_e(n['monto'])}</b></p><p>{_e(n['aviso'])}</p></div>" for n in niveles))
        ied = f"<div class='lam-sec'>IED<sup>1</sup>, {_e(L['ied']['rotulo'])}</div><div class='lam-ied'>{ied}</div>"
    else:
        ied = "<div class='lam-sec'>IED<sup>1</sup></div><div class='lam-panel'>Sin IED publicada para este sector.</div>"
    return ("<div class='lam-marco'><div class='lam'><div class='lam-hoja'>"
            f"<div class='lam-titulo'>{_e(L['titulo'])} – {_e(L['codigo'])} –</div>"
            f"<div class='lam-cuerpo lam-dos'><div class='lam-col lam-ancho'>{ied}</div>"
            f"<div class='lam-col'>{_grafica(L['produccion'], '2', 'Ingresos y gastos totales')}</div>"
            f"<div class='lam-col'>{_grafica(L['ocupacion'], '3', 'Personal ocupado total')}</div></div>"
            f"<div class='lam-nota'>{L['notas']}</div></div></div></div>")


def html_presentacion(lamina_1: dict, lamina_2: dict) -> str:
    return CSS + html_lamina(lamina_1) + html_lamina_2(lamina_2)

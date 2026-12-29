"""
Descarga de la pestaña «Presentación»: las mismas dos láminas en PowerPoint (.pptx) y en PDF.

Recibe los diccionarios de html_lamina y html_lamina_2 (scripts/lamina.py). El acomodo se calcula una sola vez, en
puntos sobre una hoja 16:9 de 960 × 540, y se dibuja con uno de dos lienzos:
    LienzoPptx  textos, mapa y gráficas nativos de PowerPoint, así que se pueden editar
    LienzoPdf   PDF vectorial
Todo es Python puro (python-pptx y reportlab): no necesita Office ni navegador, y funciona en Streamlit Cloud.
Las líneas se miden con Helvetica, que tiene los mismos anchos que Arial, la fuente del PowerPoint.
"""

from __future__ import annotations

import html
import io
import math
import re
import xml.etree.ElementTree as ET

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt
from reportlab.lib.colors import HexColor
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen.canvas import Canvas

from scripts.lamina import COLORES, escala_eje, svg_lineas

ANCHO, ALTO = 960, 540
MARGEN = 26
FUENTE = "Arial"
INTERLINEA = 1.24
TEXTO = COLORES["texto"]
RESTO = "#E4D3BC"  # parte clara de las medias donas


# --------------------------------------------------------------------------------------
# Texto: un párrafo es {"runs": [(texto, negrita, superíndice, subrayado)], "nivel": 0 | 1 | 2, "antes": pt}
# (nivel 1 y 2 = viñetas)
# --------------------------------------------------------------------------------------
def par(texto: str, negrita: bool = False, nivel: int = 0, antes: float = 0) -> dict:
    """Párrafo a partir de texto con <sup> y entidades HTML."""
    texto = re.sub(r" ([–/])(?=$|<sup>)", "\u00a0\\1", texto)  # el guion o la diagonal final no se quedan solos en un renglón
    trozos = re.split(r"<sup>(.*?)</sup>", texto)
    return {"runs": [(html.unescape(t), negrita, i % 2 == 1, False) for i, t in enumerate(trozos) if t],
            "nivel": nivel, "antes": antes}


def _fuente_pdf(negrita: bool) -> str:
    return "Helvetica-Bold" if negrita else "Helvetica"


def _ancho(t: str, negrita: bool, sup: bool, tam: float) -> float:
    return stringWidth(t, _fuente_pdf(negrita), tam * (0.66 if sup else 1))


def _sangria(p: dict, tam: float) -> float:
    return p["nivel"] * tam * 1.15


def _renglones(p: dict, ancho: float, tam: float) -> list[list[tuple]]:
    """Parte el párrafo en renglones; cada uno es una lista de runs."""
    util = ancho - _sangria(p, tam) - max(1.5, ancho * 0.008)  # holgura por si PowerPoint mide apenas distinto
    # Palabras sin espacio entre sí (p. ej. texto + superíndice) forman una sola unidad
    unidades, abierta = [], False
    for t, *f in p["runs"]:
        for x in re.findall(r" +|[^ ]+", t):
            if x.isspace():
                unidades.append(("esp", [(x, *f)]))
                abierta = False
            elif abierta:
                unidades[-1][1].append((x, *f))
            else:
                unidades.append(("pal", [(x, *f)]))
                abierta = True
    filas, fila, usado = [], [], 0.0
    for tipo, runs in unidades:
        w = sum(_ancho(t, n, s, tam) for t, n, s, _ in runs)
        if tipo == "pal" and fila and usado + w > util:
            filas.append(fila)
            fila, usado = [], 0.0
        if tipo == "esp" and not fila:
            continue
        fila += runs
        usado += w
    return filas + [fila] if fila or not filas else filas


def alto_texto(parrafos: list[dict], ancho: float, tam: float) -> float:
    return sum(p["antes"] + len(_renglones(p, ancho, tam)) * tam * INTERLINEA for p in parrafos)


def ajustar(parrafos: list[dict], ancho: float, alto: float, tam: float, minimo: float = 6) -> float:
    """Tamaño de letra más grande (hasta `tam`) con el que el texto cabe en la caja."""
    while tam > minimo and alto_texto(parrafos, ancho, tam) > alto:
        tam -= 0.2
    return tam


# --------------------------------------------------------------------------------------
# Lienzos
# --------------------------------------------------------------------------------------
class LienzoPdf:
    def __init__(self, titulo: str):
        self.buf = io.BytesIO()
        self.c = Canvas(self.buf, pagesize=(ANCHO, ALTO))
        self.c.setTitle(titulo)
        self.vacio = True

    def hoja(self) -> None:
        if not self.vacio:
            self.c.showPage()
        self.vacio = False

    def _trazo(self, relleno, linea, grosor, guiones) -> dict:
        if relleno:
            self.c.setFillColor(HexColor(relleno))
        if linea:
            self.c.setStrokeColor(HexColor(linea))
            self.c.setLineWidth(grosor)
            self.c.setDash([3, 2] if guiones else [])
        return {"fill": int(bool(relleno)), "stroke": int(bool(linea))}

    def rect(self, x, y, w, h, relleno=None, linea=None, grosor=0.75, nombre=""):
        self.c.rect(x, ALTO - y - h, w, h, **self._trazo(relleno, linea, grosor, False))

    def circulo(self, x, y, r, relleno=None, linea=None, grosor=0.6):
        self.c.circle(x, ALTO - y, r, **self._trazo(relleno, linea, grosor, False))

    def trazo(self, contornos, relleno=None, linea=None, grosor=0.75, guiones=False, cerrado=True, nombre=""):
        p = self.c.beginPath()
        for xy in contornos:
            p.moveTo(xy[0][0], ALTO - xy[0][1])
            for x, y in xy[1:]:
                p.lineTo(x, ALTO - y)
            if cerrado:
                p.close()
        self.c.drawPath(p, **self._trazo(relleno, linea, grosor, guiones))

    def texto(self, x, y, w, parrafos, tam, color=TEXTO, alinear="izq", nombre=""):
        c = self.c
        for p in parrafos:
            y += p["antes"]
            for i, fila in enumerate(_renglones(p, w, tam)):
                base, s = ALTO - y - tam * 0.97, _sangria(p, tam)
                c.setFillColor(HexColor(color))
                if p["nivel"] and i == 0:
                    c.setStrokeColor(HexColor(color)), c.setLineWidth(0.6), c.setDash([])
                    c.circle(x + s - tam * 0.62, base + tam * 0.3, tam * 0.16, fill=int(p["nivel"] == 1), stroke=1)
                largo = sum(_ancho(t, n, e, tam) for t, n, e, _ in fila)
                xi = x + s + {"izq": 0, "centro": (w - s - largo) / 2, "der": w - s - largo}[alinear]
                for t, n, e, u in fila:
                    c.setFont(_fuente_pdf(n), tam * (0.66 if e else 1))
                    c.drawString(xi, base + (tam * 0.34 if e else 0), t)
                    a = _ancho(t, n, e, tam)
                    if u:
                        c.setStrokeColor(HexColor(color)), c.setLineWidth(tam * 0.06), c.setDash([])
                        c.line(xi, base - tam * 0.12, xi + a, base - tam * 0.12)
                    xi += a
                y += tam * INTERLINEA

    def lineas(self, x, y, w, h, series):
        dibujar_svg(self, svg_lineas(series), x, y, w)

    def dona(self, x, y, d, tamanos):
        total, a0 = sum(v for _, v in tamanos), -90.0
        for n, v in tamanos:
            if v > 0:
                a1 = a0 + v / total * 360
                self.trazo([arco(x + d / 2, y + d / 2, d / 2, d * 0.31, a0, a1)], COLORES["tamano"][n],
                           "#FFFFFF" if v < total else None, 0.8)
                a0 = a1

    def bytes(self) -> bytes:
        self.c.save()
        return self.buf.getvalue()


class LienzoPptx:
    def __init__(self, titulo: str):
        self.p = Presentation()
        self.p.slide_width, self.p.slide_height = Pt(ANCHO), Pt(ALTO)
        self.p.core_properties.title = titulo
        self.p.core_properties.author = ""
        self.s = None

    def hoja(self) -> None:
        self.s = self.p.slides.add_slide(self.p.slide_layouts[6]).shapes

    @staticmethod
    def _estilo(f, relleno, linea, grosor, guiones=False, nombre=""):
        if relleno:
            f.fill.solid()
            f.fill.fore_color.rgb = _rgb(relleno)
        else:
            f.fill.background()
        if linea:
            f.line.color.rgb = _rgb(linea)
            f.line.width = Pt(grosor)
            if guiones:
                f.line.dash_style = MSO_LINE.DASH
        else:
            f.line.fill.background()
        f.shadow.inherit = False
        if nombre:
            f.name = nombre

    def rect(self, x, y, w, h, relleno=None, linea=None, grosor=0.75, nombre=""):
        self._estilo(self.s.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h)), relleno, linea, grosor, nombre=nombre)

    def circulo(self, x, y, r, relleno=None, linea=None, grosor=0.6):
        self._estilo(self.s.add_shape(MSO_SHAPE.OVAL, Pt(x - r), Pt(y - r), Pt(2 * r), Pt(2 * r)), relleno, linea, grosor)

    def trazo(self, contornos, relleno=None, linea=None, grosor=0.75, guiones=False, cerrado=True, nombre=""):
        if not cerrado and len(contornos[0]) == 2:
            (xa, ya), (xb, yb) = contornos[0]
            f = self.s.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(xa), Pt(ya), Pt(xb), Pt(yb))
            f.line.color.rgb, f.line.width = _rgb(linea), Pt(grosor)
            if guiones:
                f.line.dash_style = MSO_LINE.DASH
            return
        esc = 100  # centésimas de punto: el trazo libre solo admite enteros
        pts = [[(round(x * esc), round(y * esc)) for x, y in xy] for xy in contornos]
        b = self.s.build_freeform(*pts[0][0], scale=12700 / esc)
        for i, xy in enumerate(pts):
            if i:
                b.move_to(*xy[0])
            b.add_line_segments(xy[1:], close=cerrado)
        self._estilo(b.convert_to_shape(), relleno, linea, grosor, guiones, nombre)

    def texto(self, x, y, w, parrafos, tam, color=TEXTO, alinear="izq", nombre=""):
        f = self.s.add_textbox(Pt(x), Pt(y), Pt(w), Pt(alto_texto(parrafos, w, tam)))
        if nombre:
            f.name = nombre
        t = f.text_frame
        t.word_wrap, t.vertical_anchor = True, MSO_ANCHOR.TOP
        t.margin_left = t.margin_right = t.margin_top = t.margin_bottom = 0
        for i, p in enumerate(parrafos):
            q = t.paragraphs[0] if i == 0 else t.add_paragraph()
            q.alignment = {"izq": PP_ALIGN.LEFT, "centro": PP_ALIGN.CENTER, "der": PP_ALIGN.RIGHT}[alinear]
            q.line_spacing, q.space_before, q.space_after = Pt(tam * INTERLINEA), Pt(p["antes"]), Pt(0)
            if p["nivel"]:
                pr = q._p.get_or_add_pPr()
                pr.set("marL", str(int(Pt(_sangria(p, tam)))))
                pr.set("indent", str(-int(Pt(tam * 0.95))))
                pr.append(pr.makeelement(qn("a:buFont"), {"typeface": FUENTE if p["nivel"] == 1 else "Courier New"}))
                pr.append(pr.makeelement(qn("a:buChar"), {"char": "•" if p["nivel"] == 1 else "o"}))
            for txt, n, e, u in p["runs"]:
                r = q.add_run()
                r.text = txt
                r.font.name, r.font.size, r.font.bold = FUENTE, Pt(round(tam, 1)), n
                r.font.color.rgb = _rgb(color)
                if u:
                    r.font.underline = True
                if e:
                    r._r.get_or_add_rPr().set("baseline", "30000")

    def lineas(self, x, y, w, h, series):
        anios = sorted({a for s in series for a in s["valores"]})
        datos = CategoryChartData(number_format="0.0")
        datos.categories = [str(a) for a in anios]
        for s in series:
            datos.add_series(s["nombre"], [s["valores"].get(a) for a in anios])
        g = self.s.add_chart(XL_CHART_TYPE.LINE_MARKERS, Pt(x), Pt(y), Pt(w), Pt(h), datos).chart
        _letra(g.font, 9)
        g.has_title, g.has_legend = False, len(series) > 1
        if g.has_legend:
            g.legend.position, g.legend.include_in_layout = XL_LEGEND_POSITION.BOTTOM, False
            _letra(g.legend.font, 8.5)
        v0, v1, paso = escala_eje(series)
        e = g.value_axis
        e.minimum_scale, e.maximum_scale, e.major_unit, e.has_major_gridlines = v0, v1, paso, False
        e.tick_labels.number_format, e.tick_labels.number_format_is_linked = "0" if paso >= 1 else "0.0", False
        g.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        for eje in (e, g.category_axis):
            eje.format.line.color.rgb = _rgb(TEXTO)
        fines = [s["valores"][max(s["valores"])] for s in series]
        for i, (s, serie) in enumerate(zip(series, g.plots[0].series)):
            color = _rgb((COLORES["titulo"], COLORES["acento"])[i])
            serie.smooth = False
            serie.format.line.color.rgb, serie.format.line.width = color, Pt(1.75)
            serie.marker.style = (XL_MARKER_STYLE.CIRCLE, XL_MARKER_STYLE.SQUARE)[i]
            serie.marker.size = 6
            serie.marker.format.fill.solid()
            serie.marker.format.fill.fore_color.rgb = color
            serie.marker.format.line.color.rgb = color
            # Valor final: arriba en la serie más alta y abajo en la otra, para que no se encimen
            et = serie.points[anios.index(max(s["valores"]))].data_label
            et.position = XL_LABEL_POSITION.ABOVE if fines[i] == max(fines) else XL_LABEL_POSITION.BELOW
            r = et.text_frame.paragraphs[0].add_run()
            r.text = f"{fines[i]:.0f}"
            _letra(r.font, 10)
            r.font.bold, r.font.color.rgb = True, color

    def dona(self, x, y, d, tamanos):
        datos = CategoryChartData(number_format="#,##0")
        datos.categories = [n for n, _ in tamanos]
        datos.add_series("Unidades económicas", [v for _, v in tamanos])
        m = d * 0.06  # PowerPoint deja un margen alrededor de la dona
        g = self.s.add_chart(XL_CHART_TYPE.DOUGHNUT, Pt(x - m), Pt(y - m), Pt(d + 2 * m), Pt(d + 2 * m), datos).chart
        g.has_legend = g.has_title = False
        g.plots[0]._element.find(qn("c:holeSize")).set("val", "62")
        for i, (n, _) in enumerate(tamanos):
            f = g.plots[0].series[0].points[i].format
            f.fill.solid()
            f.fill.fore_color.rgb = _rgb(COLORES["tamano"][n])
            f.line.color.rgb = _rgb("#FFFFFF")

    def bytes(self) -> bytes:
        b = io.BytesIO()
        self.p.save(b)
        return b.getvalue()


def _rgb(c: str) -> RGBColor:
    return RGBColor.from_string(c.lstrip("#").upper())


def _letra(f, tam: float) -> None:
    f.name, f.size, f.color.rgb = FUENTE, Pt(tam), _rgb(TEXTO)


# --------------------------------------------------------------------------------------
# Figuras
# --------------------------------------------------------------------------------------
def arco(cx, cy, r1, r0, a0, a1) -> list[tuple[float, float]]:
    """Contorno de un sector de anillo entre dos ángulos (grados, en el sentido del reloj)."""
    n = max(2, math.ceil(abs(a1 - a0) / 3))
    ang = [math.radians(a0 + (a1 - a0) * i / n) for i in range(n + 1)]
    return ([(cx + r1 * math.cos(a), cy + r1 * math.sin(a)) for a in ang]
            + [(cx + r0 * math.cos(a), cy + r0 * math.sin(a)) for a in reversed(ang)])


def dibujar_svg(L, svg: str, x0: float, y0: float, ancho: float) -> None:
    """Pasa al lienzo los SVG de lamina.py (solo los elementos y comandos que ahí se usan)."""
    raiz = ET.fromstring(svg)
    k = ancho / float(raiz.get("viewBox").split()[2])

    def pt(x, y):
        return x0 + float(x) * k, y0 + float(y) * k

    for e in raiz:
        a = e.attrib
        relleno = None if a.get("fill") in (None, "none") else a["fill"]
        est = {"relleno": relleno, "linea": a.get("stroke"), "grosor": float(a.get("stroke-width", 1)) * k}
        guiones = "stroke-dasharray" in a
        if e.tag == "path":
            contornos, x, y = [], 0.0, 0.0
            for com, args in re.findall(r"([MLHV])([^MLHVZ]*)", a["d"]):
                n = [float(v) for v in args.split()]
                x, y = (n if com in "ML" else (n[0], y) if com == "H" else (x, n[0]))
                if com == "M":
                    contornos.append([])
                contornos[-1].append(pt(x, y))
            L.trazo(contornos, guiones=guiones, cerrado="Z" in a["d"], nombre=e.findtext("title") or "", **est)
        elif e.tag == "polyline":
            L.trazo([[pt(*q.split(",")) for q in a["points"].split()]], guiones=guiones, cerrado=False, **est)
        elif e.tag == "circle":
            L.circulo(*pt(a["cx"], a["cy"]), float(a["r"]) * k, **est)
        elif e.tag == "rect":
            L.rect(*pt(a["x"], a["y"]), float(a["width"]) * k, float(a["height"]) * k, **est)
        elif e.tag == "text":
            tam, w = float(a["font-size"]) * k, 260
            x, y = pt(a["x"], a["y"])
            alinear = {"middle": "centro", "end": "der"}.get(a.get("text-anchor"), "izq")
            x -= {"izq": 0, "centro": w / 2, "der": w}[alinear]
            L.texto(x, y - tam * 0.97, w, [par(html.escape(e.text), int(a.get("font-weight", 400)) >= 600)], tam,
                    relleno, alinear)


# --------------------------------------------------------------------------------------
# Láminas
# --------------------------------------------------------------------------------------
def _marco(L, lam: dict) -> tuple[float, float]:
    """Título y notas; devuelve el espacio vertical (inicio, fin) que queda para el cuerpo."""
    w = ANCHO - 2 * MARGEN
    t = [par(html.escape(f"{lam['titulo']} – {lam['codigo']} –" if lam.get("codigo") else lam["titulo"]), True)]
    tam = ajustar(t, w, 27, 20, 14)
    L.texto(MARGEN, 18, w, t, tam, COLORES["titulo"], nombre="Título")
    y = 18 + alto_texto(t, w, tam) + 4
    L.rect(MARGEN, y, w, 2.2, COLORES["acento"])
    n = [par(lam["notas"])]
    h = alto_texto(n, w, 7.6)
    L.texto(MARGEN, ALTO - 12 - h, w, n, 7.6, COLORES["tenue"], nombre="Notas")
    return y + 12, ALTO - 12 - h - 8


def _seccion(L, x, y, w, titulo: str) -> float:
    """Encabezado subrayado; devuelve dónde empieza su contenido."""
    t = [par(titulo, True)]
    tam = ajustar(t, w, 15, 11.4, 10)  # en un renglón si basta con reducir un poco la letra; si no, en dos
    if alto_texto(t, w, tam) > 15:
        tam = ajustar(t, w, 29, 11.4, 9)
    L.texto(x, y, w, t, tam)
    y += alto_texto(t, w, tam) + 2.5
    L.rect(x, y, w, 1.5, COLORES["titulo"])
    return y + 7


def _composicion(L, x, y, w, fin, lam: dict) -> None:
    """Columna izquierda: un recuadro por nivel SCIAN y la lista de subramas; la letra baja hasta que todo quepa."""
    cajas = []
    for i, b in enumerate(lam["bloques"]):
        i = b.get("escalon", i)  # varios códigos del mismo nivel comparten sangría y color
        t = [par(f"{html.escape(b['codigo'])} / {html.escape(b['nombre'])} /", True)]
        for ind in b["indicadores"]:
            t += [par(ind["titulo"], nivel=1)] + [par(s, nivel=2) for s in ind["detalle"]]
        if not b["indicadores"]:
            t.append(par("Sin PIB ni encuesta publicados a este nivel."))
        cajas.append((13 * i, t, {"relleno": COLORES["escalones"][i]}))
    c = lam["caja"]
    if c:
        runs = [(f"{c['intro']} ", False, False, False)]
        for i, (k, n) in enumerate(c["hijos"]):
            e = k in c["elegidos"]
            runs += [(f"{n} ({k})", e, False, e), (", " if i < len(c["hijos"]) - 1 else ".", False, False, False)]
        cajas.append((26, [{"runs": runs, "nivel": 0, "antes": 0}], {"linea": COLORES["acento"]}))
    pad, tam = 7, 10.2

    def total(tam):
        return sum(alto_texto(t, w - s - 2 * pad, tam) + 2 * 5 for s, t, _ in cajas) + 6 * (len(cajas) - 1)

    while tam > 5.5 and total(tam) > fin - y:
        tam -= 0.2
    for s, t, estilo in cajas:
        h = alto_texto(t, w - s - 2 * pad, tam) + 2 * 5
        L.rect(x + s, y, w - s, h, **estilo)
        L.texto(x + s + pad, y + 5, w - s - 2 * pad, t, tam)
        y += h + 6


def lamina_1(L, lam: dict) -> None:
    L.hoja()
    y0, fin = _marco(L, lam)
    wi = 284
    _composicion(L, MARGEN, _seccion(L, MARGEN, y0, wi, "Composición del PIB, ingresos y ocupación"), wi, fin, lam)

    x, D = MARGEN + wi + 16, lam["denue"]
    w = ANCHO - MARGEN - x
    if D is None:
        L.rect(x, y0, w, 40, COLORES["panel"])
        L.texto(x + 10, y0 + 13, w - 20, [par("El DENUE no tiene establecimientos registrados para esta actividad.")], 10.2)
        return
    y = _seccion(L, x, y0, w, "Unidades Económicas grandes<sup>5</sup> por entidad federativa y principales empresas "
                              f"– {html.escape(D['codigo'])} –")
    wm, hp = 420, 214
    L.rect(x, y, w, hp, COLORES["panel"])
    if D["mapa"]:
        dibujar_svg(L, D["mapa"], x + 10, y + (hp - wm * 285 / 600) / 2, wm)
    else:
        aviso = ("No se pudo cargar el mapa de estados." if D["mapa"] is None else
                 "No hay establecimientos de más de 100 personas ocupadas en esta actividad.")
        L.texto(x + 10, y + hp / 2 - 12, wm, [par(aviso)], 10.2)
    xr, wr = x + wm + 26, w - wm - 34
    t = [par("Razones sociales con establecimientos más grandes", True)]
    if D["razones"]:
        t += [par(html.escape(r), nivel=1, antes=4 if i == 0 else 0) for i, r in enumerate(D["razones"])]
    else:
        t.append(par("Sin razones sociales registradas.", antes=4))
    L.texto(xr, y + 8, wr, t, ajustar(t, wr, hp - 16, 10.2), nombre="Razones sociales")

    y = _seccion(L, x, y + hp + 9, w, f"Tamaño de las Unidades Económicas<sup>6</sup>: {html.escape(D['nombre'])} "
                                      f"– {html.escape(D['codigo'])} –")
    hp = fin - y
    L.rect(x, y, w, hp, COLORES["panel"])
    d, medio = min(118, hp - 14), y + hp / 2
    total = sum(v for _, v in D["tamanos"])
    L.dona(x + 12, medio - d / 2, d, D["tamanos"])
    L.texto(x + 12, medio - 14, d, [par(f"{total:,.0f}", True)], 13 if total < 1e6 else 11, alinear="centro")
    L.texto(x + 12, medio + 2, d, [par("UE")], 9.5, alinear="centro")

    xl, wl, yl = x + d + 32, 196, medio - 36
    L.texto(xl, yl, wl, [par("Total de unidades y porcentaje", True)], 10.2)
    for i, (n, v) in enumerate(D["tamanos"]):
        yi = yl + 20 + 18 * i
        rango = {"Micro": "0 a 10", "PyME": "11 a 100", "Grande": "101 y más"}[n]
        L.rect(xl, yi + 1.5, 9, 9, COLORES["tamano"][n])
        L.texto(xl + 15, yi, 110, [par(f"{n} ({rango})")], 10.2)
        L.texto(xl + 95, yi, wl - 95, [par(f"{v:,.0f} · {v / total * 100:.1f}%", True)], 10.2, alinear="der")
    xv = xl + wl + 18
    wv = x + w - 12 - xv
    t = [par(html.escape(v), nivel=1, antes=6 if i else 0) for i, v in enumerate(D["vinetas"])]
    if t:
        tam = ajustar(t, wv, hp - 10, 10.2)
        L.texto(xv, medio - alto_texto(t, wv, tam) / 2, wv, t, tam)


def _ied(L, x, y, w, ied: dict | None) -> float:
    if not ied:
        y = _seccion(L, x, y, w, "IED<sup>1</sup>")
        L.rect(x, y, w, 34, COLORES["panel"])
        L.texto(x + 10, y + 10, w - 20, [par("Sin IED publicada para este sector.")], 10.2)
        return y + 34
    y = _seccion(L, x, y, w, f"IED<sup>1</sup>, {html.escape(ied['rotulo'])}")
    h, wc = 172, w / 3
    L.rect(x, y, w, h, COLORES["panel"])
    for i, n in enumerate(ied["niveles"]):
        xc, wt = x + wc * i + 10, wc - 20
        t = [par(html.escape(f"{n['codigo']} {n['nombre']}"), True)]
        tam = ajustar(t, wt, 27, 10.2, 7)
        L.texto(xc, y + 8 + (27 - min(27, alto_texto(t, wt, tam))), wt, t, tam, alinear="centro")
        if n["part"] is None:
            L.texto(xc, y + 58, wt, [par(n["monto"], True), par(html.escape(n["aviso"]), antes=8)], 10.2, alinear="centro")
            continue
        cx, cy, r1, r0, corte = xc + wt / 2, y + 128, 84, 54, -180 + 180 * n["part"]
        if n["part"] < 1:
            L.trazo([arco(cx, cy, r1, r0, corte, 0)], RESTO)
        if n["part"] > 0:
            L.trazo([arco(cx, cy, r1, r0, -180, corte)], COLORES["titulo"])
        L.texto(cx - 60, cy - 31, 120, [par(f"{n['part'] * 100:.1f}%", True)], 19, COLORES["titulo"], "centro")
        L.texto(cx - 54, cy - 7, 108, [par(html.escape(n["de"]))], 10, alinear="centro")
        L.texto(cx - 90, cy + 14, 180, [par(n["monto"], True)], 15.5, alinear="centro")
    return y + h


def lamina_2(L, lam: dict) -> None:
    L.hoja()
    y0, fin = _marco(L, lam)
    y0 = _ied(L, MARGEN, y0, ANCHO - 2 * MARGEN, lam["ied"]) + 11
    w = (ANCHO - 2 * MARGEN - 18) / 2
    for i, (g, vacio) in enumerate(((lam["produccion"], "Ingresos y gastos totales"),
                                    (lam["ocupacion"], "Personal ocupado total"))):
        x = MARGEN + (w + 18) * i
        if g is None:
            y = _seccion(L, x, y0, w, vacio)
            L.rect(x, y, w, 34, COLORES["panel"])
            L.texto(x + 10, y + 10, w - 20, [par("Sin serie anual para esta actividad.")], 10.2)
            continue
        y = _seccion(L, x, y0, w, html.escape(f"{g['titulo']}: {g['nombre']} – {g['codigo']} –") + f"<sup>{i + 2}</sup>")
        h = min(fin - y, 206)
        L.rect(x, y, w, h, COLORES["panel"])
        L.texto(x + 10, y + 5, w - 20, [par(html.escape(g["unidad"]))], 9.5)
        wg = min(w - 20, (h - 23) * 560 / 235)
        L.lineas(x + (w - wg) / 2, y + 19, wg, h - 21, g["series"])


def _generar(lienzo, uno: dict, dos: dict) -> bytes:
    L = lienzo(f"{uno['titulo']} – {uno['codigo']}")
    lamina_1(L, uno)
    lamina_2(L, dos)
    return L.bytes()


def presentacion_pptx(uno: dict, dos: dict) -> bytes:
    return _generar(LienzoPptx, uno, dos)


def presentacion_pdf(uno: dict, dos: dict) -> bytes:
    return _generar(LienzoPdf, uno, dos)

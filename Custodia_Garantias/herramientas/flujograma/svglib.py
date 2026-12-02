"""Mini biblioteca para dibujar flujogramas en SVG (sin dependencias): cajas, decisiones, flechas y carriles.
Las coordenadas son absolutas (px de una página de 1600 x 1130, proporción A3 horizontal)."""
import textwrap
from xml.sax.saxutils import escape

FUENTE = "Carlito, Calibri, 'Segoe UI', Arial, sans-serif"
AZUL, AZUL_CLARO, AZUL_MEDIO = "#1F3864", "#EEF3FB", "#2F5597"
AMARILLO, AMARILLO_BORDE = "#FFF9D6", "#D6B656"
VERDE, VERDE_TXT, VERDE_BORDE = "#E2EFDA", "#375623", "#70AD47"
ROJO, ROJO_TXT, ROJO_BORDE = "#FFC7CE", "#9C0006", "#C00000"
AMBAR, AMBAR_TXT, AMBAR_BORDE = "#FFF2CC", "#7F6000", "#BF9000"
GRIS, GRIS_TXT, GRIS_BORDE = "#F2F2F2", "#595959", "#A6A6A6"

ESTILOS = {
    "accion": dict(fill="#FFFFFF", stroke=AZUL_MEDIO, txt="#1F2A44"),
    "planilla": dict(fill=AZUL_CLARO, stroke=AZUL, txt="#1F2A44"),
    "usuario": dict(fill=AMARILLO, stroke=AMARILLO_BORDE, txt="#3B3200"),
    "ok": dict(fill=VERDE, stroke=VERDE_BORDE, txt=VERDE_TXT),
    "error": dict(fill=ROJO, stroke=ROJO_BORDE, txt=ROJO_TXT),
    "espera": dict(fill=AMBAR, stroke=AMBAR_BORDE, txt=AMBAR_TXT),
    "dato": dict(fill=GRIS, stroke=GRIS_BORDE, txt="#333333"),
    "inicio": dict(fill=AZUL, stroke=AZUL, txt="#FFFFFF"),
    "externo": dict(fill="#FCE4D6", stroke="#C55A11", txt="#5B2A05"),
}


class Pagina:
    def __init__(self, titulo, subtitulo="", ancho=1600, alto=1130):
        self.w, self.h = ancho, alto
        self.el = []
        self.anchor = {}
        self.el.append('<rect x="0" y="0" width="%d" height="%d" fill="#FFFFFF"/>' % (ancho, alto))
        self.el.append('<rect x="0" y="0" width="%d" height="64" fill="%s"/>' % (ancho, AZUL))
        self.texto(24, 30, titulo, 24, "#FFFFFF", bold=True)
        if subtitulo:
            self.texto(24, 52, subtitulo, 13, "#D9E2F3")
        self.texto(ancho - 24, 40, "Control de Custodia de Garantías · Tesorería SERVIU Metropolitano · v4.1", 12, "#D9E2F3", anchor="end")

    # -------- primitivas
    def texto(self, x, y, s, size=12, color="#1F2A44", bold=False, anchor="start", italic=False):
        self.el.append('<text x="%s" y="%s" font-size="%s" fill="%s" text-anchor="%s"%s%s>%s</text>' % (
            x, y, size, color, anchor, ' font-weight="700"' if bold else "", ' font-style="italic"' if italic else "", escape(s)))

    def lineas(self, x, y, lineas, size=12, color="#1F2A44", anchor="middle", interlineado=None, bold_primera=False):
        il = interlineado or size * 1.25
        for i, l in enumerate(lineas):
            self.texto(x, y + i * il, l, size, color, bold=(bold_primera and i == 0), anchor=anchor)

    @staticmethod
    def ajustar(texto, ancho_px, size=12):
        """Parte el texto en líneas (respeta \\n) según el ancho disponible."""
        max_car = max(8, int(ancho_px / (size * 0.52)))
        out = []
        for parrafo in texto.split("\n"):
            out += textwrap.wrap(parrafo, max_car) or [""]
        return out

    def caja(self, nombre, x, y, w, texto, tipo="accion", size=12, titulo=None, alto=None, esquinas=8):
        st = ESTILOS[tipo]
        cuerpo = self.ajustar(texto, w - 16, size)
        n = len(cuerpo) + (1 if titulo else 0)
        h = alto or int(n * size * 1.28 + 14)
        self.el.append('<rect x="%s" y="%s" width="%s" height="%s" rx="%s" fill="%s" stroke="%s" stroke-width="1.6"/>' % (x, y, w, h, esquinas, st["fill"], st["stroke"]))
        ty = y + 8 + size
        if titulo:
            self.texto(x + w / 2, ty, titulo, size, st["txt"], bold=True, anchor="middle")
            ty += size * 1.28
        for l in cuerpo:
            self.texto(x + w / 2, ty, l, size, st["txt"], anchor="middle")
            ty += size * 1.28
        self.anchor[nombre] = (x, y, w, h)
        return h

    def decision(self, nombre, cx, y, ancho, texto, size=12, tipo="espera"):
        st = ESTILOS[tipo]
        cuerpo = self.ajustar(texto, ancho * 0.62, size)
        h = int(len(cuerpo) * size * 1.28 + 30)
        h = max(h, 54)
        x = cx - ancho / 2
        pts = "%s,%s %s,%s %s,%s %s,%s" % (cx, y, x + ancho, y + h / 2, cx, y + h, x, y + h / 2)
        self.el.append('<polygon points="%s" fill="%s" stroke="%s" stroke-width="1.6"/>' % (pts, st["fill"], st["stroke"]))
        ty = y + h / 2 - (len(cuerpo) - 1) * size * 0.64 + size * 0.35
        for l in cuerpo:
            self.texto(cx, ty, l, size, st["txt"], anchor="middle")
            ty += size * 1.28
        self.anchor[nombre] = (x, y, ancho, h)
        return h

    def carril(self, x, y, w, h, titulo, color="#F7F9FC", borde="#C9D3E6"):
        self.el.append('<rect x="%s" y="%s" width="%s" height="%s" fill="%s" stroke="%s" stroke-width="1.2" rx="6"/>' % (x, y, w, h, color, borde))
        self.el.append('<rect x="%s" y="%s" width="30" height="%s" fill="%s" rx="6"/>' % (x, y, h, AZUL_MEDIO))
        self.el.append('<text transform="translate(%s,%s) rotate(-90)" font-size="13" fill="#FFFFFF" font-weight="700" text-anchor="middle">%s</text>' % (x + 20, y + h / 2, escape(titulo)))

    def banda(self, x, y, w, texto, color=AZUL, size=14):
        self.el.append('<rect x="%s" y="%s" width="%s" height="26" fill="%s" rx="4"/>' % (x, y, w, color))
        self.texto(x + 10, y + 18, texto, size, "#FFFFFF", bold=True)

    def nota(self, x, y, w, texto, size=11.5, tipo="dato"):
        return self.caja("n%d" % len(self.el), x, y, w, texto, tipo, size, esquinas=4)

    # -------- flechas (puntos absolutos)
    def flecha(self, puntos, etiqueta=None, color="#44546A", punteada=False, lx=None, ly=None, tam=11):
        pts = " ".join("%s,%s" % p for p in puntos)
        self.el.append('<polyline points="%s" fill="none" stroke="%s" stroke-width="1.8"%s marker-end="url(#fl)"/>' % (pts, color, ' stroke-dasharray="6,4"' if punteada else ""))
        if etiqueta:
            (x1, y1), (x2, y2) = puntos[-2], puntos[-1]
            mx = lx if lx is not None else (x1 + x2) / 2 + 4
            my = ly if ly is not None else (y1 + y2) / 2 - 4
            ancho = len(etiqueta) * tam * 0.5 + 8
            self.el.append('<rect x="%s" y="%s" width="%s" height="%s" fill="#FFFFFF" fill-opacity="0.9"/>' % (mx - 3, my - tam, ancho, tam + 5))
            self.texto(mx, my, etiqueta, tam, color, bold=True)

    def abajo(self, a, b, etiqueta=None, **kw):
        """Flecha vertical del borde inferior de a al borde superior de b (centros alineados en x de a)."""
        xa, ya, wa, ha = self.anchor[a]
        xb, yb, wb, hb = self.anchor[b]
        cx = xa + wa / 2
        if abs((xb + wb / 2) - cx) < 2:
            self.flecha([(cx, ya + ha), (cx, yb)], etiqueta, **kw)
        else:
            my = (ya + ha + yb) / 2
            self.flecha([(cx, ya + ha), (cx, my), (xb + wb / 2, my), (xb + wb / 2, yb)], etiqueta, **kw)

    def der(self, a, b, etiqueta=None, **kw):
        xa, ya, wa, ha = self.anchor[a]
        xb, yb, wb, hb = self.anchor[b]
        if abs((ya + ha / 2) - (yb + hb / 2)) < 2:
            self.flecha([(xa + wa, ya + ha / 2), (xb, yb + hb / 2)], etiqueta, **kw)
        else:
            mx = (xa + wa + xb) / 2
            self.flecha([(xa + wa, ya + ha / 2), (mx, ya + ha / 2), (mx, yb + hb / 2), (xb, yb + hb / 2)], etiqueta, **kw)

    def svg(self):
        defs = ('<defs><marker id="fl" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="8" markerHeight="8" orient="auto-start-reverse">'
                '<path d="M 0 0 L 10 5 L 0 10 z" fill="#44546A"/></marker></defs>')
        return ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 %d %d" width="%d" height="%d" font-family="%s">%s%s</svg>'
                % (self.w, self.h, self.w, self.h, FUENTE, defs, "".join(self.el)))

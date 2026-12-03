"""Diseño de la portada INICIO (v6.1): hoja armada desde cero, con estilos propios y botones como FORMAS con macro.

Por qué formas y no controles de formulario: los controles de formulario son siempre grises, de tamaño fijo y no se pueden estilizar; las formas
(rectángulos redondeados con una macro asignada) permiten color, tipografía grande y texto en dos líneas, y se leen bien.

Este módulo es la ÚNICA fuente de las direcciones de celda de la portada (DIRECCIONES). Las constantes K_* de modCustodia.bas deben coincidir con ellas
(lo comprueba verificar_xlsm.py). La hoja no tiene celdas editables: todo se opera con los botones.
"""
import re

FUENTE = "Segoe UI"

# ---------------------------------------------------------------- paleta
NAVY, AZUL, AZUL_OSC, TEAL, VERDE = "1E2F4F", "2563EB", "1D4ED8", "0F766E", "15803D"
AMBAR, AMBAR_OSC, ROJO, ROJO_OSC, VIOLETA, VIOLETA_OSC = "D97706", "B45309", "DC2626", "B91C1C", "7C3AED", "6D28D9"
PIZARRA, TEXTO, GRIS_CLARO, FONDO_TARJETA, BLANCO = "64748B", "334155", "94A3B8", "F5F7FB", "FFFFFF"

# ---------------------------------------------------------------- grilla (px) alineada a 7 tarjetas
PX_COL, PX_GAP, PX_MARGEN = 78, 16, 20
LETRAS = "ABCDEFGHIJKLMNOPQRSTUV"                     # A margen · 7 x (2 columnas + hueco) · V margen
COLS_PX = [PX_MARGEN]
for _k in range(7):
    COLS_PX += [PX_COL, PX_COL]
    if _k < 6:
        COLS_PX.append(PX_GAP)
COLS_PX.append(PX_GAP)
assert len(COLS_PX) == len(LETRAS)
TARJ_COLS = [(LETRAS[1 + 3 * k], LETRAS[2 + 3 * k]) for k in range(7)]          # (B,C) (E,F) (H,I) (K,L) (N,O) (Q,R) (T,U)
HUECOS = [LETRAS[3 + 3 * k] for k in range(6)]                                  # D G J M P S
X_TARJ = [PX_MARGEN + k * (2 * PX_COL + PX_GAP) for k in range(7)]
ANCHO_TARJ = 2 * PX_COL
ANCHO_UTIL = 7 * ANCHO_TARJ + 6 * PX_GAP                                         # 1188 px

# ---------------------------------------------------------------- filas (alto en px; en el XML se guardan en puntos = px * 0.75)
FILAS = [("top", 8), ("tit", 40), ("sub", 26), ("esp1", 12), ("tl", 20), ("tn", 50), ("ts", 22), ("esp2", 10), ("cuad", 34), ("sig", 34), ("esp3", 16),
         ("bdia", 38), ("esp4", 10), ("bt1", 40), ("bt2", 40), ("esp5", 10), ("mov", 34), ("esp6", 12), ("lcons", 22), ("chips", 42), ("esp7", 18),
         ("barq", 38), ("esp8", 10)]
for _i in range(1, 6):
    FILAS += [("s%da" % _i, 28), ("s%db" % _i, 28), ("s%dg" % _i, 8)]
FILAS += [("pie1", 24), ("pie2", 24)]
FILA = {nombre: i + 1 for i, (nombre, _) in enumerate(FILAS)}
ALTO_PX = {nombre: px for nombre, px in FILAS}

# ---------------------------------------------------------------- direcciones que usa la macro (deben coincidir con las constantes K_* de modCustodia.bas)
TARJETAS = [  # (clave, rótulo, color de acento, color del número): GLOBAL = EN CUSTODIA + PARA DEVOLUCIÓN + SALIDAS + POR ARQUEAR + INCIDENCIAS (la línea de abajo lo comprueba)
    ("GLOBAL", "BASE GLOBAL", NAVY, NAVY),
    ("CUST", "EN CUSTODIA", AZUL, AZUL_OSC),
    ("PDEV", "PARA DEVOLUCIÓN", AMBAR, AMBAR_OSC),
    ("SAL", "SALIDAS REGISTRADAS", "475569", "475569"),
    ("ARQ", "POR ARQUEAR", TEAL, TEAL),
    ("INC", "INCIDENCIAS VIGENTES", ROJO, ROJO_OSC),
    ("BAJ", "ALERTAS DE BAJA", VIOLETA, VIOLETA_OSC),
]
DIRECCIONES = {}
for _k, (_clave, _r, _a, _c) in enumerate(TARJETAS):                              # las tarjetas siguen el orden de TARJ_COLS
    DIRECCIONES["K_" + _clave] = "%s%d" % (TARJ_COLS[_k][0], FILA["tn"])
    DIRECCIONES["K_" + _clave + "_SUB"] = "%s%d" % (TARJ_COLS[_k][0], FILA["ts"])
DIRECCIONES.update({
    "K_PERIODO": "Q%d" % FILA["tit"], "K_PERIODO_SUB": "Q%d" % FILA["sub"],                    # el período de la GLOBAL va en la cabecera
    "K_CUADRA": "B%d" % FILA["cuad"], "K_CUADRA_OK": "%s%d" % (TARJ_COLS[6][0], FILA["cuad"]), "K_SIG": "B%d" % FILA["sig"], "K_MOV": "B%d" % FILA["mov"],
})
for _i in range(1, 6):
    DIRECCIONES["K_PASO%d" % _i] = "H%d" % FILA["s%db" % _i]


# ---------------------------------------------------------------- registro de estilos (se agregan a styles.xml sin tocar los existentes)
class Estilos:
    def __init__(self, st):
        self.st = st
        self.n_fonts = int(re.search(r'<fonts count="(\d+)"', st).group(1))
        self.n_fills = int(re.search(r'<fills count="(\d+)"', st).group(1))
        self.n_borders = int(re.search(r'<borders count="(\d+)"', st).group(1))
        self.n_xfs = int(re.search(r'<cellXfs count="(\d+)"', st).group(1))
        self.fonts, self.fills, self.borders, self.xfs = [], [], [], []
        self.cache = {}

    def _id(self, clave, lista, base, xml):
        if clave not in self.cache:
            self.cache[clave] = base + len(lista)
            lista.append(xml)
        return self.cache[clave]

    def font(self, size, bold=False, color="000000", italic=False):
        xml = "<font>%s%s<sz val=\"%s\"/><color rgb=\"FF%s\"/><name val=\"%s\"/><family val=\"2\"/></font>" % (
            "<b/>" if bold else "", "<i/>" if italic else "", size, color, FUENTE)
        return self._id(("f", xml), self.fonts, self.n_fonts, xml)

    def fill(self, rgb):
        if rgb is None:
            return 0
        xml = '<fill><patternFill patternType="solid"><fgColor rgb="FF%s"/><bgColor indexed="64"/></patternFill></fill>' % rgb
        return self._id(("fi", xml), self.fills, self.n_fills, xml)

    def borde(self, top=None, bottom=None, left=None, right=None):
        if not any((top, bottom, left, right)):
            return 0

        def lado(nombre, v):
            return "<%s/>" % nombre if not v else '<%s style="%s"><color rgb="FF%s"/></%s>' % (nombre, v[0], v[1], nombre)
        xml = "<border>%s%s%s%s<diagonal/></border>" % (lado("left", left), lado("right", right), lado("top", top), lado("bottom", bottom))
        return self._id(("b", xml), self.borders, self.n_borders, xml)

    def xf(self, size=10, bold=False, color=TEXTO, fondo=None, h="left", v="center", wrap=False, indent=0, numfmt=0, top=None, bottom=None, left=None, italic=False):
        fid, fl, bd = self.font(size, bold, color, italic), self.fill(fondo), self.borde(top=top, bottom=bottom, left=left)
        al = '<alignment horizontal="%s" vertical="%s"%s%s/>' % (h, v, ' wrapText="1"' if wrap else "", ' indent="%d"' % indent if indent else "")
        xml = ('<xf numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">%s</xf>'
               % (numfmt, fid, fl, bd, al))
        return self._id(("x", xml), self.xfs, self.n_xfs, xml)

    def aplicar(self):
        st = self.st
        for tag, lista, n0 in (("fonts", self.fonts, self.n_fonts), ("fills", self.fills, self.n_fills), ("borders", self.borders, self.n_borders), ("cellXfs", self.xfs, self.n_xfs)):
            if not lista:
                continue
            st = re.sub(r'<%s count="%d"' % (tag, n0), '<%s count="%d"' % (tag, n0 + len(lista)), st, count=1)
            st = st.replace("</%s>" % tag, "".join(lista) + "</%s>" % tag, 1)
        return st


def construir_estilos(st):
    """Devuelve (styles.xml con los estilos de la portada, {nombre: índice de cellXfs})."""
    e = Estilos(st)
    S = {}
    S["fondo_navy"] = e.xf(10, fondo=NAVY)
    S["titulo"] = e.xf(22, True, BLANCO, NAVY, indent=1)
    S["subtitulo"] = e.xf(10, False, "B8C4DA", NAVY, indent=1)
    S["periodo"] = e.xf(15, True, BLANCO, NAVY, h="right", indent=1)
    S["periodo_sub"] = e.xf(9, False, "B8C4DA", NAVY, h="right", indent=1)
    for clave, rotulo, acento, color_num in TARJETAS:
        S["lbl_" + clave] = e.xf(8.5, True, PIZARRA, FONDO_TARJETA, indent=1, top=("thick", acento))
        S["num_" + clave] = e.xf(26, True, color_num, FONDO_TARJETA, indent=1, numfmt=3)
        S["sub_" + clave] = e.xf(9, False, PIZARRA, FONDO_TARJETA, indent=1)
    S["cuadra_txt"] = e.xf(10, False, TEXTO, "F1F5F9", indent=1)
    S["badge"] = e.xf(12, True, BLANCO, "16A34A", h="center")
    S["sig"] = e.xf(10.5, True, "92400E", "FEF3C7", indent=1, wrap=True)
    S["sig_ok"] = e.xf(10.5, True, "166534", "DCFCE7", indent=1, wrap=True)
    S["banda_dia"] = e.xf(13, True, BLANCO, AZUL, indent=1)
    S["banda_arq"] = e.xf(13, True, BLANCO, TEAL, indent=1)
    S["mov"] = e.xf(9.5, False, TEXTO, "F1F5F9", indent=1, wrap=True)
    S["rotulo"] = e.xf(8.5, True, GRIS_CLARO, None)
    S["paso_exp"] = e.xf(9.5, False, "475569", "F8FAFC", indent=1, left=("thick", TEAL))
    for nivel, color in (("ok", "15803D"), ("pend", "B45309"), ("espera", "64748B")):      # estado del paso: LISTO · PENDIENTE · EN ESPERA
        S["paso_" + nivel] = e.xf(10, True, color, "F8FAFC", indent=1, wrap=True, left=("thick", TEAL), bottom=("thin", "E2E8F0"))
    S["pie"] = e.xf(9, False, GRIS_CLARO, None)
    return e.aplicar(), S


# ---------------------------------------------------------------- hoja
def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


PASOS = [  # (n, texto del botón, subtítulo, macro, explicación)
    (1, "1 · CARGAR GLOBAL DEL MES", "", "CargarGlobal", "Elige el Excel de Contabilidad e indica el período. Se cruza por folio y arma las listas POR ARQUEAR y BAJAS."),
    (2, "2 · ARQUEAR", "ir a POR ARQUEAR", "IrPorArquear", "Busca cada documento en las cajas y marca ENCONTRADO o NO ENCONTRADO (IMPRIMIR LISTA sirve para llevarla)."),
    (3, "3 · CONSOLIDAR ARQUEO", "", "ConsolidarArqueo", "Los ENCONTRADOS pasan a CUSTODIA y los NO ENCONTRADOS quedan en INCIDENCIAS. Antes se guarda un respaldo."),
    (4, "4 · REVISAR BAJAS", "ir a BAJAS", "IrBajas", "Lo que Contabilidad ya no informa y ningún correo explica: elige el motivo y presiona PROCESAR BAJAS."),
    (5, "5 · CERRAR MES", "", "CerrarMes", "Entran a CUSTODIA los ingresos y prórrogas nuevas, se resuelven incidencias y se guarda la foto del mes en INFORMES."),
]
GRANDES = [  # (texto, subtítulo, macro)
    ("REGISTRAR", "Llegó un correo de Garantías", "IrRegistrar"),
    ("ENTREGAR", "Entregar boletas PARA DEVOLUCIÓN", "IrEntregar"),
    ("BITÁCORA", "Ver lo registrado en el mes", "IrMovimientos"),
]
CHIPS = [("PARA DEVOLUCIÓN", "IrParaDevolucion"), ("CUSTODIA", "IrCustodia"), ("HISTORIAL BAJAS", "IrHistorial"), ("INCIDENCIAS", "IrIncidencias"),
         ("GLOBAL", "IrGlobal"), ("INFORMES", "IrInformes"), ("BUSCAR FOLIO", "BuscarFolio")]
MACROS_BOTONES = [m for _, _, m in GRANDES] + [m for _, m in CHIPS] + [p[3] for p in PASOS]


def hoja_inicio(S, v, cab_hoja):
    """v: valores de partida de la portada (estado inicial ya cargado). cab_hoja: cabecera <worksheet ...> del libro."""
    celdas, merges = {}, []                                  # (fila, col_idx 0-based) -> (estilo, valor)

    def poner(ref_col, fila, estilo, valor=None):
        celdas[(fila, LETRAS.index(ref_col))] = (estilo, valor)

    def unir(c1, c2, fila, estilo, valor=None):
        i1, i2 = LETRAS.index(c1), LETRAS.index(c2)
        for i in range(i1, i2 + 1):
            celdas[(fila, i)] = (estilo, None)
        celdas[(fila, i1)] = (estilo, valor)
        if i2 > i1:
            merges.append("%s%d:%s%d" % (c1, fila, c2, fila))

    # cabecera (banda de lado a lado)
    for f in (FILA["tit"], FILA["sub"]):
        for i in range(len(LETRAS)):
            celdas[(f, i)] = (S["fondo_navy"], None)
    unir("B", "O", FILA["tit"], S["titulo"], "CONTROL DE CUSTODIA DE GARANTÍAS")
    unir("Q", "U", FILA["tit"], S["periodo"], v["periodo"])
    unir("B", "O", FILA["sub"], S["subtitulo"], "Tesorería SERVIU Metropolitano  ·  cruce mensual por folio de la base GLOBAL de Contabilidad contra los documentos en custodia")
    unir("Q", "U", FILA["sub"], S["periodo_sub"], v["periodo_sub"])

    # tarjetas
    valores = {"GLOBAL": (v["n_global"], v["m_global"]), "CUST": (v["n_cust"], v["m_cust"]), "PDEV": (v["n_pdev"], v["m_pdev"]), "SAL": (v["n_sal"], v["sal_sub"]),
               "ARQ": (v["n_arq"], v["arq_sub"]), "INC": (v["n_inc"], v["inc_sub"]), "BAJ": (v["n_baj"], v["baj_sub"])}
    for k, (clave, rotulo, acento, color_num) in enumerate(TARJETAS):
        c1, c2 = TARJ_COLS[k]
        unir(c1, c2, FILA["tl"], S["lbl_" + clave], rotulo)
        unir(c1, c2, FILA["tn"], S["num_" + clave], valores[clave][0])
        unir(c1, c2, FILA["ts"], S["sub_" + clave], valores[clave][1])

    # cuadratura y siguiente paso
    unir("B", "S", FILA["cuad"], S["cuadra_txt"], v["cuadratura"])
    unir(TARJ_COLS[6][0], TARJ_COLS[6][1], FILA["cuad"], S["badge"], "\u2713  CUADRA")
    unir("B", "U", FILA["sig"], S["sig_ok" if v["sig_ok"] else "sig"], v["siguiente"])

    # zona DÍA A DÍA
    unir("B", "U", FILA["bdia"], S["banda_dia"], "DÍA A DÍA   ·   registrar correos y entregar boletas")
    unir("B", "U", FILA["mov"], S["mov"], v["mov"])
    poner("B", FILA["lcons"], S["rotulo"], "CONSULTAR")

    # zona ARQUEO Y CIERRE DE MES
    unir("B", "U", FILA["barq"], S["banda_arq"], "ARQUEO Y CIERRE DE MES   ·   cuando llega la GLOBAL de Contabilidad, sigue los 5 pasos en orden")
    for n, _, _, _, expl in PASOS:
        unir("H", "U", FILA["s%da" % n], S["paso_exp"], expl)
        nivel, texto = v["estados"][n - 1]
        unir("H", "U", FILA["s%db" % n], S["paso_" + nivel], texto)

    unir("B", "U", FILA["pie1"], S["pie"], "Todo se opera con los botones · las hojas están protegidas · antes de cada cambio importante se guarda un respaldo en la carpeta «Respaldos».   "
         "VERDE = listo · ÁMBAR = pendiente · ROJO = revisar.")
    unir("B", "U", FILA["pie2"], S["pie"], "Versión %s · diciembre 2026 · Tesorería SERVIU RM" % v["version"])

    # ---- XML
    s = cab_hoja
    s += '<sheetPr codeName="Hoja1"><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:V%d"/>' % len(FILAS)
    s += '<sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>'
    s += '<sheetFormatPr baseColWidth="10" defaultColWidth="9.140625" defaultRowHeight="15"/><cols>'
    for i, px in enumerate(COLS_PX, start=1):
        s += '<col min="%d" max="%d" width="%s" customWidth="1"/>' % (i, i, repr(round(px / 7.0, 7)))
    s += "</cols><sheetData>"
    for nombre, px in FILAS:
        r = FILA[nombre]
        fila = sorted((i, c) for (f, i), c in celdas.items() if f == r)
        cuerpo = ""
        for i, (est, val) in fila:
            ref = "%s%d" % (LETRAS[i], r)
            if val is None:
                cuerpo += '<c r="%s" s="%d"/>' % (ref, est)
            elif isinstance(val, (int, float)):
                cuerpo += '<c r="%s" s="%d"><v>%s</v></c>' % (ref, est, val)
            else:
                cuerpo += '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, est, esc(val))
        s += '<row r="%d" ht="%s" customHeight="1">%s</row>' % (r, repr(px * 0.75), cuerpo)
    s += "</sheetData>"
    s += '<sheetProtection password="CF57" sheet="1" objects="1" scenarios="1"/>'
    s += '<mergeCells count="%d">%s</mergeCells>' % (len(merges), "".join('<mergeCell ref="%s"/>' % m for m in merges))
    s += '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
    s += '<pageSetup paperSize="1" orientation="portrait" fitToWidth="1" fitToHeight="1"/>'
    s += '<drawing r:id="rId1"/></worksheet>'
    return s


# ---------------------------------------------------------------- botones (formas con macro)
def _pos_celda(px_lista, x):
    acc = 0
    for i, w in enumerate(px_lista):
        if x < acc + w:
            return i, x - acc
        acc += w
    return len(px_lista) - 1, px_lista[-1]


def _y_fila(nombre):
    """Posición vertical (px) del borde superior de una fila."""
    return sum(px for n, px in FILAS if FILA[n] < FILA[nombre])


def _forma(id_, nombre, descr, x, y, w, h, parrafos, macro, relleno, borde=None, sombra=True):
    from xml.sax.saxutils import quoteattr
    emu = lambda p: int(round(p * 9525))  # noqa: E731
    filas_px = [px for _, px in FILAS]
    c1, o1 = _pos_celda(COLS_PX, x)
    c2, o2 = _pos_celda(COLS_PX, x + w)
    r1, ro1 = _pos_celda(filas_px, y)
    r2, ro2 = _pos_celda(filas_px, y + h)
    ps = ""
    for texto, size, bold, color in parrafos:
        ps += ('<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="es-CL" sz="%d" b="%d" i="0" u="none" strike="noStrike" baseline="0"><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
               '<a:latin typeface="%s"/><a:cs typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>' % (int(size * 100), 1 if bold else 0, color, FUENTE, FUENTE, esc(texto)))
    linea = ('<a:ln w="19050"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>' % borde) if borde else "<a:ln><a:noFill/></a:ln>"
    sombra_xml = ('<a:effectLst><a:outerShdw blurRad="50800" dist="25400" dir="5400000" algn="t" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="25000"/></a:srgbClr>'
                  '</a:outerShdw></a:effectLst>') if sombra else ""
    return ('<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>%d</xdr:col><xdr:colOff>%d</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>%d</xdr:rowOff></xdr:from>'
            '<xdr:to><xdr:col>%d</xdr:col><xdr:colOff>%d</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>%d</xdr:rowOff></xdr:to>'
            '<xdr:sp macro="[0]!%s" textlink=""><xdr:nvSpPr><xdr:cNvPr id="%d" name=%s descr=%s/><xdr:cNvSpPr/></xdr:nvSpPr>'
            '<xdr:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 14000"/></a:avLst></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>%s%s</xdr:spPr>'
            '<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" lIns="72000" tIns="36000" rIns="72000" bIns="36000" rtlCol="0" anchor="ctr"/><a:lstStyle/>%s</xdr:txBody>'
            '</xdr:sp><xdr:clientData/></xdr:twoCellAnchor>'
            % (c1, emu(o1), r1, emu(ro1), c2, emu(o2), r2, emu(ro2), macro, id_, quoteattr(nombre), quoteattr(descr),
               emu(x), emu(y), emu(w), emu(h), relleno, linea, sombra_xml, ps))


def dibujo_inicio():
    """drawing1.xml de INICIO: 3 botones grandes (DÍA A DÍA), 7 chips de consulta y 5 pasos del cierre."""
    formas, n = "", 2
    ancho_g = int((ANCHO_UTIL - 2 * PX_GAP) / 3)
    y0 = _y_fila("bt1") + 2
    for k, (texto, sub, macro) in enumerate(GRANDES):
        formas += _forma(n, "Botón " + texto, "Abre la hoja " + texto if macro.startswith("Ir") else texto, PX_MARGEN + k * (ancho_g + PX_GAP), y0, ancho_g, 76,
                         [(texto, 16, True, BLANCO), (sub, 9.5, False, "DBEAFE")], macro, AZUL)
        n += 1
    y0 = _y_fila("chips") + 4
    for k, (texto, macro) in enumerate(CHIPS):
        formas += _forma(n, "Consulta " + texto, "Ir a " + texto if macro.startswith("Ir") else texto, X_TARJ[k], y0, ANCHO_TARJ, 34, [(texto, 10, True, AZUL_OSC)], macro, BLANCO, borde=AZUL, sombra=False)
        n += 1
    for num, texto, sub, macro, _ in PASOS:
        y0 = _y_fila("s%da" % num) + 2
        parr = [(texto, 12.5, True, BLANCO)] + ([(sub, 9, False, "CCFBF1")] if sub else [])
        formas += _forma(n, "Paso %d" % num, texto, PX_MARGEN, y0, 2 * ANCHO_TARJ + PX_GAP, 52, parr, macro, VERDE if num == 5 else TEAL)
        n += 1
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">%s</xdr:wsDr>' % formas)

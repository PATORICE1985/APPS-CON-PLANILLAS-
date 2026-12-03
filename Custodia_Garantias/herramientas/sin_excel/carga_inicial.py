"""Carga inicial v6.0 (una sola vez, al armar el libro): mueve a PARA DEVOLUCIÓN y a HISTORIAL BAJAS las boletas que ya salieron físicamente de las cajas.

Trabaja sobre el XML de las hojas (sin Excel): quita filas de CUSTODIA, arma las filas de PARA DEVOLUCIÓN (A:T iguales a CUSTODIA + N° de devolución, tipo,
fecha del correo y observación) y agrega al HISTORIAL BAJAS (A:S iguales a CUSTODIA + fecha, período, motivo y observación).
La clasificación sale de cruzar las planillas de Garantías contra CUSTODIA y la GLOBAL de noviembre (ver herramientas/cruce_garantias).
El archivo JSON de entrada tiene datos institucionales: no se sube al repositorio.
"""
import re
import json
import datetime as dt
from xml.sax.saxutils import escape

FILA = re.compile(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', re.S)
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]


def nombre_mes(serial):
    d = dt.datetime(1899, 12, 30) + dt.timedelta(days=int(serial))
    return "%s %d" % (MESES[d.month - 1], d.year)


def fecha_txt(serial):
    return (dt.datetime(1899, 12, 30) + dt.timedelta(days=int(serial))).strftime("%d-%m-%Y")


def leer_textos(ss_xml):
    """Lista de textos compartidos (en el mismo orden del archivo)."""
    out = []
    for si in re.findall(r"<si>(.*?)</si>", ss_xml, re.S):
        partes = re.findall(r"<t[^>]*>(.*?)</t>", si, re.S)
        t = "".join(partes)
        out.append(t.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&"))
    return out


def valores_fila(xml, textos):
    """Devuelve {columna: valor} de una fila de datos (números como float, textos resueltos)."""
    v = {}
    for m in re.finditer(r'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', xml, re.S):
        col, atr, cuerpo = m.group(1), m.group(2), m.group(3)
        if cuerpo is None:
            continue
        t = re.search(r't="(\w+)"', atr)
        val = re.search(r"<v>(.*?)</v>", cuerpo, re.S)
        if t and t.group(1) == "s" and val:
            v[col] = textos[int(val.group(1))]
        elif t and t.group(1) == "inlineStr":
            v[col] = "".join(re.findall(r"<t[^>]*>(.*?)</t>", cuerpo, re.S))
        elif val:
            try:
                v[col] = float(val.group(1))
            except ValueError:
                v[col] = val.group(1)
    return v


def renumerar(xml, n, spans=None):
    xml = re.sub(r'^<row r="\d+"', '<row r="%d"' % n, xml)
    xml = re.sub(r'(<c r="[A-Z]+)\d+"', lambda m: '%s%d"' % (m.group(1), n), xml)
    if spans:
        xml = re.sub(r'spans="\d+:\d+"', 'spans="%s"' % spans, xml, count=1)
    return xml


def sin_celda(xml, col):
    return re.sub(r'<c r="%s\d+"[^>]*?(?:/>|>.*?</c>)' % col, "", xml, flags=re.S)


def c_txt(ref, estilo, texto):
    return '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, estilo, escape(texto))


def c_num(ref, estilo, n):
    return '<c r="%s" s="%d"><v>%s</v></c>' % (ref, estilo, n)


def cerrar_fila(xml, extra):
    return xml[:-len("</row>")] + extra + "</row>"


def hornear(c3, h, carga, textos):
    """c3 = XML de CUSTODIA, h = XML de HISTORIAL BAJAS (ya con la columna Motivo), carga = dict del JSON, textos = textos compartidos.
    Devuelve (c3_nuevo, h_nuevo, filas_pdev_xml, info)."""
    i0 = c3.index("<sheetData>") + len("<sheetData>")
    i1 = c3.index("</sheetData>")
    filas = [(int(m.group(1)), m.group(0)) for m in FILA.finditer(c3[i0:i1])]
    cab = [x for n, x in filas if n < 6]
    cuerpo = [(n, x) for n, x in filas if n >= 6]

    mover = {}
    for clave in ("pdev", "hist_dev", "cobro"):
        for rec in carga[clave]:
            mover[rec["folio"]] = (clave, rec)
    quedan, salen = [], []
    for n, x in cuerpo:
        m = re.search(r'<c r="L\d+"[^>]*?><v>(\d+)</v>', x)
        folio = int(m.group(1)) if m else None
        if folio in mover:
            salen.append((folio, x))
        else:
            quedan.append(x)
    assert len(salen) == len(mover), "No encontré en CUSTODIA todas las boletas a mover: %d de %d" % (len(salen), len(mover))
    assert len(quedan) + len(salen) == len(cuerpo)

    # --- CUSTODIA sin las que salieron
    nuevo = "".join(renumerar(x, 6 + i) for i, x in enumerate(quedan))
    ultima = 5 + len(quedan)
    c3n = c3[:i0] + "".join(cab) + nuevo + c3[i1:]
    for viejo, nueva in ((re.search(r'<dimension ref="A1:T\d+"/>', c3).group(0), '<dimension ref="A1:T%d"/>' % ultima),
                         (re.search(r'<autoFilter ref="A5:T\d+"', c3).group(0), '<autoFilter ref="A5:T%d"' % ultima)):
        assert c3n.count(viejo) == 1
        c3n = c3n.replace(viejo, nueva)

    # --- PARA DEVOLUCIÓN (ordenadas por RUT del deudor, luego N° de devolución y folio)
    pd_items = []
    for folio, x in salen:
        clave, rec = mover[folio]
        if clave != "pdev":
            continue
        v = valores_fila(x, textos)
        pd_items.append((v.get("E", 0), rec["ndev"], folio, x, rec, v))
    pd_items.sort(key=lambda t: (t[0], t[1], t[2]))
    pdev_xml, monto_pdev, ruts = [], 0.0, set()
    for i, (rut, ndev, folio, x, rec, v) in enumerate(pd_items):
        n = 6 + i
        partes = []
        if rec.get("nota"):
            partes.append(rec["nota"])
        if rec.get("obs"):
            partes.append("Planilla Garantías: " + rec["obs"])
        partes.append("Carga inicial · fuente: planilla Garantías %s, fila %d" % (rec["archivo"], rec["fila"]))
        assert "T" not in v, "La boleta %s tiene Observación en CUSTODIA: no se puede cargar sin perderla" % folio
        extra = c_num("U%d" % n, 3, ndev) + c_txt("V%d" % n, 3, "DEVOLUCIÓN")
        if rec.get("fecha"):
            extra += c_num("W%d" % n, 4, rec["fecha"])
        extra += c_txt("X%d" % n, 3, " · ".join(partes))
        pdev_xml.append(cerrar_fila(renumerar(x, n, "1:24"), extra))
        monto_pdev += v.get("Q", 0)
        ruts.add(rut)

    # --- HISTORIAL BAJAS: devoluciones ya retiradas y boletas enviadas a cobro
    hi_items = []
    for folio, x in salen:
        clave, rec = mover[folio]
        if clave == "pdev":
            continue
        hi_items.append((rec["fecha"] or 0, folio, x, rec, clave))
    hi_items.sort(key=lambda t: (t[0], t[1]))
    hist_xml, monto_hist = [], 0.0
    for i, (f, folio, x, rec, clave) in enumerate(hi_items):
        n = 6 + i
        v = valores_fila(x, textos)
        assert "T" not in v, "La boleta %s tiene Observación en CUSTODIA: no se puede cargar sin perderla" % folio
        x2 = sin_celda(x, "T")
        if clave == "cobro":
            motivo = "COBRO"
            o = "ENVIADA A COBRO · N° %s" % rec["ndev"]
        else:
            motivo = "DEVOLUCIÓN"
            o = "Devolución N° %s" % rec["ndev"]
        if rec.get("retira"):
            o += " · retiró %s%s" % (rec["retira"], " (RUT %s)" % rec["rut_retira"] if rec.get("rut_retira") else "")
        if rec["fecha"]:
            o += " el " + fecha_txt(rec["fecha"])
        if rec.get("obs"):
            o += " · Planilla Garantías: " + rec["obs"]
        o += " · Carga inicial · fuente: planilla Garantías %s, fila %d" % (rec["archivo"], rec["fila"])
        extra = ""
        if rec["fecha"]:
            extra += c_num("T%d" % n, 4, rec["fecha"]) + c_txt("U%d" % n, 3, nombre_mes(rec["fecha"]))
        else:                                              # las planillas de Garantías no traen fecha: no se inventa una
            extra += c_txt("U%d" % n, 3, "Sin fecha registrada")
        extra += c_txt("V%d" % n, 3, motivo) + c_txt("W%d" % n, 3, o)
        hist_xml.append(cerrar_fila(renumerar(x2, n, "1:23"), extra))
        monto_hist += v.get("Q", 0)
    uh = 5 + len(hist_xml)
    assert "</sheetData>" in h
    hn = h.replace("</sheetData>", "".join(hist_xml) + "</sheetData>", 1)
    for viejo, nueva in ((re.search(r'<dimension ref="A1:W\d+"/>', h).group(0), '<dimension ref="A1:W%d"/>' % max(uh, 5)),
                         (re.search(r'<autoFilter ref="A5:W\d+"', h).group(0), '<autoFilter ref="A5:W%d"' % max(uh, 6))):
        assert hn.count(viejo) == 1
        hn = hn.replace(viejo, nueva)
    info = dict(custodia_filas=len(quedan), custodia_ultima=ultima, pdev=len(pdev_xml), pdev_ruts=len(ruts), pdev_monto=monto_pdev,
                hist=len(hist_xml), hist_ultima=max(uh, 6), hist_monto=monto_hist,
                hist_dev=sum(1 for t in hi_items if t[4] == "hist_dev"), hist_cobro=sum(1 for t in hi_items if t[4] == "cobro"))
    return c3n, hn, "".join(pdev_xml), info


def cargar_json(ruta):
    return json.load(open(ruta, encoding="utf-8"))


# ---------------------------------------------------------------- cifras de INFORMES (las mismas que calcula la macro ActualizarInformes)
def txt(v):
    """Como Txt() de VBA: texto sin espacios sobrantes; los números enteros sin decimales."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def filas_de(xml, textos, desde=6):
    """Lista de dict {columna: valor} de las filas de datos (fila >= desde) de un XML de hoja o de un trozo de él."""
    return [valores_fila(m.group(0), textos) for m in FILA.finditer(xml) if int(m.group(1)) >= desde]


PRODUCTOS = {1: "1 · Boleta de garantía", 2: "2 · Depósito a plazo", 3: "3 · Garantía por daños a terceros / responsabilidad civil", 4: "4 · Vale vista",
             5: "5 · Certificado de fianza", 6: "6 · Depósito a la vista", 8: "8 · Pagaré", 9: "9 · Póliza de garantía (cumplimiento)"}


def _sumar(d, clave, monto):
    n, m = d.get(clave, (0, 0.0))
    d[clave] = (n + 1, m + monto)


def _top(d, k=10):
    """Los k de mayor número de boletas (empates: el primero que apareció, igual que la macro)."""
    orden = sorted(d.items(), key=lambda kv: -kv[1][0])[:k]
    return [(c, v[0], v[1]) for c, v in orden]


def cifras_informe(cust, pdev, hist, corte, per_mes, n_incid, n_global, periodo_global, leyenda):
    nC = len(cust)
    mC = sum(v.get("Q", 0) for v in cust)
    prodN, prodM = {}, {}
    venc = [[0, 0.0] for _ in range(7)]
    emi, deu, rut = {}, {}, {}
    for v in cust:
        mon = v.get("Q", 0)
        try:
            t = int(float(v["B"]))
        except (KeyError, ValueError, TypeError):
            t = 0
        if t < 0 or t > 9:
            t = 0
        prodN[t] = prodN.get(t, 0) + 1
        prodM[t] = prodM.get(t, 0.0) + mon
        _sumar(emi, txt(v.get("D")), mon)
        _sumar(deu, txt(v.get("G")), mon)
        fi = v.get("I")
        if not isinstance(fi, float) or fi <= 0:
            i = 6
        else:
            dias = int(fi) - corte
            i = 0 if dias <= 0 else 1 if dias <= 30 else 2 if dias <= 60 else 3 if dias <= 90 else 4 if dias <= 180 else 5
        venc[i][0] += 1
        venc[i][1] += mon
    mP = 0.0
    nombre_rut = {}
    for v in pdev:
        mon = v.get("Q", 0)
        mP += mon
        kr = "%s-%s" % (txt(v.get("E")), txt(v.get("F")))                    # se agrupa por RUT (archivador); el nombre es el primero que aparece
        nombre_rut.setdefault(kr, txt(v.get("G")))
        _sumar(rut, "%s · %s" % (kr, nombre_rut[kr]), mon)
    mot_mes, mot_tot = [0] * 6, [0] * 6
    for v in hist:
        m = txt(v.get("V")).upper()
        i = {"DEVOLUCIÓN": 0, "DEVOLUCION": 0, "COBRO": 1, "PRÓRROGA": 2, "PRORROGA": 2, "CANJE": 3, "REFOLIADO": 4}.get(m, 5)
        mot_tot[i] += 1
        if txt(v.get("U")) == per_mes:
            mot_mes[i] += 1
    prod = [(PRODUCTOS[t], prodN.get(t, 0), prodM.get(t, 0.0)) for t in (1, 2, 3, 4, 5, 6, 8, 9)] + [("Total EN CUSTODIA", nC, mC)]
    hoy = [(nC, mC, "boletas en las cajas fuertes"), (len(pdev), mP, "%d RUT distintos" % len(rut)),
           (0, None, "ingresos, reingresos y prórrogas nuevas que entran con CERRAR MES"), (n_incid, None, "no encontradas en el arqueo, siguen vigentes"),
           (0, None, "salieron de la GLOBAL y falta su correo de devolución o cobro"), (0, None, "están en la GLOBAL y no en CUSTODIA: se buscan en las cajas"),
           (n_global, None, "GLOBAL de Contabilidad cargada (%s)" % periodo_global)]
    return dict(leyenda=leyenda, hoy=hoy, prod=prod, venc=[tuple(x) for x in venc], mot=[(mot_mes[i], mot_tot[i]) for i in range(6)],
                emi=_top(emi), deu=_top(deu), rut=_top(rut), nC=nC, mC=mC, nP=len(pdev), mP=mP, prod_otros=nC - sum(prodN.get(t, 0) for t in (1, 2, 3, 4, 5, 6, 8, 9)))


def miles(n):
    """Entero con puntos de miles (formato chileno)."""
    return "{:,.0f}".format(n).replace(",", ".")


def nombre_mes_hoy():
    """«Mes AAAA» de hoy (igual que NombreMes(Date) de la macro): sirve para la columna «Este mes» de INFORMES."""
    h = dt.date.today()
    return "%s %d" % (MESES[h.month - 1], h.year)

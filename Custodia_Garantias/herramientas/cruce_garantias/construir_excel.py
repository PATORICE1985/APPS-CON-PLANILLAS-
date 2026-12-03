"""Genera ANTECEDENTES_FOLIOS_CUSTODIA.xlsx (solo lectura de las planillas; no toca el libro de control)."""
import pickle, re, sys, datetime as dt
from collections import Counter, defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SALIDA = sys.argv[1]
D = pickle.load(open("datos.pkl", "rb")); gnov = pickle.load(open("gnov.pkl", "rb"))
plan, cust, goct = D["plan"], D["cust"], D["glob_oct"]
por = defaultdict(list)
for p in plan:
    if p["FOLIO_N"]:
        por[p["FOLIO_N"]].append(p)
cf = {c["FOLIO_N"]: c for c in cust}
PRODUCTO = {1: "Boleta de garantía", 2: "Depósito a plazo", 3: "Póliza de garantía (código 3: confirmar)", 4: "Vale vista", 5: "Certificado de fianza",
            6: "Depósito a la vista", 8: "Pagaré", 9: "Póliza de garantía"}

def nd(x): return re.sub(r"[^0-9A-Z]", "", str(x).upper()).lstrip("0")
def num(p):
    s = str(p["N_DEV"]).strip() if p["N_DEV"] is not None else ""
    return int(s) if re.fullmatch(r"\d+", s) else None
def txt(v): return "" if v is None else str(v).strip()
def fecha(v):
    if isinstance(v, dt.datetime): return v
    if isinstance(v, (int, float)) and 40000 < v < 60000: return dt.datetime(1899, 12, 30) + dt.timedelta(days=int(v))
    if isinstance(v, str):
        m = re.fullmatch(r"\s*(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})\d?\s*", v)
        if m:
            try: return dt.datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            except ValueError: return None
    return None
def fecha_rara(v):
    """Texto que no es fecha (p. ej. «DUPLI») o fecha con error de digitación (p. ej. «27-11-20266»)."""
    if v in (None, "") or isinstance(v, dt.datetime): return ""
    if isinstance(v, (int, float)): return ""
    return str(v).strip()

# ---- folios de CUSTODIA con N° de devolución
filas = []
for f, c in cf.items():
    for p in por.get(f, []):
        n = num(p)
        if n is None:
            continue
        a, b = nd(c["DOCTO"]), nd(p["DOCUMENTO"])
        if a == b:
            val = "COINCIDE (mismo N° de documento)"
        elif len(min(a, b, key=len)) >= 4 and (a in b or b in a):
            val = "COINCIDE (formato distinto: CUSTODIA %s / planilla %s)" % (txt(c["DOCTO"]), txt(p["DOCUMENTO"]))
        else:
            igual_emisor = nd(c["EMISOR"]) == nd(p["EMISOR"])
            val = "NO COINCIDE: CUSTODIA %s (%s) / planilla %s (%s)" % (txt(c["DOCTO"]), txt(c["EMISOR"])[:22], txt(p["DOCUMENTO"]), txt(p["EMISOR"])[:22])
            val += " · emisor igual" if igual_emisor else " · emisor distinto"
        coincide = val.startswith("COINCIDE")
        nota_fecha = ""
        retira, fdev = txt(p["RETIRA"]), fecha(p["F_DEV"])
        rara = fecha_rara(p["F_DEV"])
        if not coincide:
            cl = "REVISAR · el cruce no coincide"
        elif rara and not fdev:
            cl = "REVISAR · fecha de devolución no válida (%s)" % rara
        elif fdev and retira:
            cl = "YA RETIRADA (según planilla de Garantías)"
        elif fdev or retira:
            cl = "REVISAR · fecha de devolución o quien retira incompleto"
        else:
            cl = "PARA DEVOLUCIÓN (N° asignado, sin retiro)"
        if coincide and f in gnov:
            cl += " · Contabilidad aún lo informa (GLOBAL nov)"
        obs = txt(p["OBS"]); pista = ""
        if fecha_rara(p["F_DEV"]) and fdev:
            obs = (obs + " · " if obs else "") + "Fecha con error de digitación en la planilla: «%s», se interpreta %s" % (fecha_rara(p["F_DEV"]), fdev.strftime("%d-%m-%Y"))
        if "COBRO" in obs.upper(): pista = "COBRO"
        elif obs.upper().startswith("PR.") or "PRORROG" in obs.upper() or "PRÓRROG" in obs.upper(): pista = "PRÓRROGA"
        elif "ENTREGADO" in obs.upper() or "ENVIADA" in obs.upper(): pista = "ENTREGA A BANCO"
        filas.append(dict(f=f, c=c, p=p, n=n, val=val, cl=cl, pista=pista, coincide=coincide))
cuenta_n = Counter(x["n"] for x in filas)
orden_cl = {"PARA D": 0, "YA RET": 1, "REVISAR": 2}
filas.sort(key=lambda x: (0 if x["cl"].startswith("PARA") else (1 if x["cl"].startswith("YA RET") else 2), x["n"], x["f"]))

# ---- BAJAS de noviembre sin N° y no halladas
bajas = [f for f in cf if f not in gnov]
con_n = {x["f"] for x in filas}
def banda(f):
    if f < 360000: return "1 · folio anterior a 2017 (planillas anteriores a 2017: no entregadas)"
    if f < 686618: return "2 · 2017-2022 (planillas entregadas, el folio no aparece)"
    if f < 758503: return "3 · 2023-2024 (planillas entregadas, el folio no aparece)"
    return "4 · 2025-2026 (planillas entregadas, el folio no aparece)"
sin_n = []
for f in bajas:
    if f in con_n: continue
    c = cf[f]
    ps = por.get(f)
    if ps:
        p = ps[-1]
        sit = "Está en las planillas, SIN N° de devolución"
    else:
        p = None
        sit = "NO está en las planillas entregadas"
    sin_n.append((f, c, p, sit))
sin_n.sort(key=lambda x: (x[3], x[0]))
no_hallados = sorted((f for f in cf if f not in por), key=lambda f: (banda(f), f))

# ---- libro
AZUL = PatternFill("solid", fgColor="1F3864"); CELESTE = PatternFill("solid", fgColor="EEF3FA")
VERDE = PatternFill("solid", fgColor="E2EFDA"); AMBAR = PatternFill("solid", fgColor="FFF2CC"); ROJO = PatternFill("solid", fgColor="FCE4E4"); GRIS = PatternFill("solid", fgColor="F2F2F2")
borde = Border(*(Side(style="thin", color="D9D9D9"),) * 4)
wb = Workbook()

def hoja(nombre, enc, anchos, filas_, formatos=None, relleno=None):
    ws = wb.create_sheet(nombre)
    ws.append(enc)
    for j, h in enumerate(enc, 1):
        c = ws.cell(row=1, column=j); c.fill = AZUL; c.font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = anchos[j - 1]
    ws.row_dimensions[1].height = 34
    for r in filas_:
        ws.append(r)
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        rf = relleno(i - 2) if relleno else None
        for j, c in enumerate(row, 1):
            c.font = Font(name="Calibri", size=10)
            if formatos and formatos.get(j): c.number_format = formatos[j]
            if rf is not None and j <= 2: c.fill = rf
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(enc)), max(ws.max_row, 2))
    return ws

# 2) CON N°
enc = ["Folio", "Clasificación", "Validación del cruce (N° de documento de la boleta)", "N° docto devolución", "Folios de CUSTODIA con este N°", "Fecha devolución",
       "Nombre de quien retira", "RUT quien retira", "Observaciones (planilla Garantías)", "Pista en observaciones", "Responsable", "Origen (archivo · fila)",
       "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Moneda", "Monto en pesos", "En GLOBAL octubre", "En GLOBAL noviembre"]
datos = []
for x in filas:
    c, p = x["c"], x["p"]
    datos.append([x["f"], x["cl"], x["val"], x["n"], cuenta_n[x["n"]], fecha(p["F_DEV"]), txt(p["RETIRA"]), txt(p["RUT_RETIRA"]), txt(p["OBS"]), x["pista"], txt(p["RESP"]),
                  "%s · fila %d" % (p["ARCHIVO"], p["FILA"]), "%s · %s" % (c["T"], PRODUCTO.get(c["T"], "?")), txt(c["DOCTO"]), txt(c["EMISOR"]),
                  "%s-%s" % (c["RUT"], c["DV"]), txt(c["DEUDOR"]), fecha(c["F_TERMINO"]), txt(c["MONEDA"]), c["MONTO_PESOS"],
                  "SÍ" if x["f"] in goct else "NO", "SÍ" if x["f"] in gnov else "NO"])
def rel_cl(i):
    cl = filas[i]["cl"]
    return VERDE if cl.startswith("PARA") else (AMBAR if cl.startswith("YA RET") else ROJO)
ws2 = hoja("CON_N_DEVOLUCION", enc, [11, 46, 52, 12, 12, 13, 34, 13, 40, 16, 18, 18, 30, 16, 28, 13, 34, 12, 16, 16, 11, 11], datos,
           {6: "dd-mm-yyyy", 18: "dd-mm-yyyy", 20: "#,##0"}, rel_cl)

# 3) BAJAS sin N°
enc3 = ["Folio", "Situación", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Monto en pesos", "En planillas: fecha devolución",
        "En planillas: observaciones", "En planillas: origen", "Banda de folio"]
d3 = []
for f, c, p, sit in sin_n:
    d3.append([f, sit, "%s · %s" % (c["T"], PRODUCTO.get(c["T"], "?")), txt(c["DOCTO"]), txt(c["EMISOR"]), "%s-%s" % (c["RUT"], c["DV"]), txt(c["DEUDOR"]), fecha(c["F_TERMINO"]),
               c["MONTO_PESOS"], fecha(p["F_DEV"]) if p else None, txt(p["OBS"]) if p else "", ("%s · fila %d" % (p["ARCHIVO"], p["FILA"])) if p else "", banda(f)])
hoja("BAJAS_NOV_SIN_N", enc3, [11, 40, 30, 16, 28, 13, 34, 12, 16, 14, 40, 18, 44], d3, {8: "dd-mm-yyyy", 9: "#,##0", 10: "dd-mm-yyyy"},
     lambda i: AMBAR if sin_n[i][3].startswith("Está") else GRIS)

# 4) NO HALLADOS
enc4 = ["Folio", "Banda de folio", "¿Es baja de noviembre?", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Inicio", "F. Término", "Monto en pesos"]
d4 = []
for f in no_hallados:
    c = cf[f]
    d4.append([f, banda(f), "SÍ" if f not in gnov else "NO", "%s · %s" % (c["T"], PRODUCTO.get(c["T"], "?")), txt(c["DOCTO"]), txt(c["EMISOR"]), "%s-%s" % (c["RUT"], c["DV"]),
               txt(c["DEUDOR"]), fecha(c["F_INICIO"]), fecha(c["F_TERMINO"]), c["MONTO_PESOS"]])
hoja("NO_HALLADOS", enc4, [11, 52, 14, 30, 16, 30, 13, 36, 12, 12, 16], d4, {9: "dd-mm-yyyy", 10: "dd-mm-yyyy", 11: "#,##0"})

# 1) RESUMEN
ws = wb["Sheet"]; ws.title = "RESUMEN"
cl_cuenta = Counter(x["cl"] for x in filas)
bandas = Counter(banda(f) for f in no_hallados)
nbaj = len(bajas)
lineas = [
    ("ANTECEDENTES DE FOLIOS DE CUSTODIA CON N° DE DOCUMENTO DE GARANTÍA", None, "t"),
    ("Cruce de solo lectura entre las planillas de Garantías entregadas y la CUSTODIA del libro de control. No modifica ninguna planilla.", None, "n"),
    ("", None, ""),
    ("FUENTES", None, "h"),
    ("Planillas de Garantías leídas: 2019, 2020-2021, 2022, 2023-2024, 2025 y 2026", "%d filas con folio · %d folios distintos" % (sum(len(v) for v in por.values()), len(por)), ""),
    ("CUSTODIA (libro de control, base de octubre)", "%d boletas" % len(cf), ""),
    ("GLOBAL de octubre / GLOBAL de noviembre", "%d / %d folios" % (len(goct), len(gnov)), ""),
    ("", None, ""),
    ("RESULTADO DEL CRUCE POR FOLIO", None, "h"),
    ("Folios de CUSTODIA que aparecen en las planillas", len(cf) - len(no_hallados), ""),
    ("Folios de CUSTODIA que NO aparecen en las planillas entregadas", len(no_hallados), ""),
    ("   de ellos, en la banda de folios 2023-2024 (el folio no aparece en su planilla)", bandas.get("3 · 2023-2024 (planillas entregadas, el folio no aparece)", 0), ""),
    ("   de ellos, con folio anterior a 2017", bandas.get("1 · folio anterior a 2017 (planillas anteriores a 2017: no entregadas)", 0), ""),
    ("   de ellos, en 2017-2022 o 2025-2026 (el folio no aparece en su planilla)", bandas.get("2 · 2017-2022 (planillas entregadas, el folio no aparece)", 0) + bandas.get("4 · 2025-2026 (planillas entregadas, el folio no aparece)", 0), ""),
    ("", None, ""),
    ("FOLIOS DE CUSTODIA CON N° DE DOCUMENTO DE DEVOLUCIÓN", len(filas), "b"),
]
for k, v in sorted(cl_cuenta.items(), key=lambda x: x[0]):
    lineas.append(("   " + k, v, ""))
lineas += [
    ("   N° de devolución distintos", len(cuenta_n), ""),
    ("   N° que cubren más de un folio", sum(1 for v in cuenta_n.values() if v > 1), ""),
    ("", None, ""),
    ("FRENTE A LAS BAJAS DE NOVIEMBRE (CUSTODIA que Contabilidad ya no informa)", None, "h"),
    ("Bajas de noviembre (CUSTODIA no informada en la GLOBAL de noviembre)", nbaj, ""),
    ("   con N° de devolución", len(con_n & set(bajas)), ""),
    ("   en las planillas pero SIN N°", sum(1 for s in sin_n if s[3].startswith("Está")), ""),
    ("   NO están en las planillas entregadas", sum(1 for s in sin_n if s[3].startswith("NO")), ""),
    ("", None, ""),
    ("HOJAS DE ESTE ARCHIVO", None, "h"),
    ("CON_N_DEVOLUCION", "folios de CUSTODIA con N° de devolución, su clasificación y los datos de la planilla de Garantías", ""),
    ("BAJAS_NOV_SIN_N", "bajas de noviembre sin N° (en las planillas sin N°, o no halladas)", ""),
    ("NO_HALLADOS", "todos los folios de CUSTODIA que no aparecen en las planillas entregadas, por banda de folio", ""),
]
for i, (a, b, t) in enumerate(lineas, 1):
    ws.cell(row=i, column=1, value=a); ws.cell(row=i, column=2, value=b)
    ws.cell(row=i, column=1).font = Font(name="Calibri", size=11 if t != "t" else 14, bold=t in ("t", "h", "b"), color="1F3864" if t in ("t", "h") else "000000")
    ws.cell(row=i, column=2).font = Font(name="Calibri", size=11, bold=t == "b")
    ws.cell(row=i, column=2).alignment = Alignment(horizontal="left")
    if isinstance(b, int): ws.cell(row=i, column=2).number_format = "#,##0"
    if t == "h":
        ws.cell(row=i, column=1).fill = CELESTE; ws.cell(row=i, column=2).fill = CELESTE
ws.column_dimensions["A"].width = 78; ws.column_dimensions["B"].width = 70
ws.sheet_view.showGridLines = False
wb.move_sheet("RESUMEN", offset=-wb.index(wb["RESUMEN"]))
wb.save(SALIDA)
print("guardado:", SALIDA)
print("CON N°:", len(filas), dict(cl_cuenta))
print("BAJAS nov:", nbaj, "| con N°:", len(con_n & set(bajas)), "| sin N° en planillas:", sum(1 for s in sin_n if s[3].startswith("Está")), "| no halladas:", sum(1 for s in sin_n if s[3].startswith("NO")))
print("no hallados:", len(no_hallados), dict(bandas))
print("N° distintos:", len(cuenta_n), "con >1 folio:", sum(1 for v in cuenta_n.values() if v > 1), "máx:", max(cuenta_n.values()))
print("pistas:", Counter(x["pista"] for x in filas))
print("productos de los listos:", Counter(x["c"]["T"] for x in filas if x["cl"].startswith("PARA")))
print("monto total listos/ya retiradas (pesos):", sum(x["c"]["MONTO_PESOS"] or 0 for x in filas if x["cl"].startswith("PARA")), sum(x["c"]["MONTO_PESOS"] or 0 for x in filas if x["cl"].startswith("YA RET")))

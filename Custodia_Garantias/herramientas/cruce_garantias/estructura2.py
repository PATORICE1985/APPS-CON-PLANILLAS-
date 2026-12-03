"""Estructura final prevista v2 (solo lectura): reglas del usuario. Sale de CUSTODIA lo que tiene N° de devolución coincidente y la GLOBAL ya no informa;
lo certificado en la GLOBAL se queda. Solo PARA DEVOLUCIÓN va a los archivadores (por RUT); los cobros son salidas puntuales."""
import pickle, re, sys, json, datetime as dt
from collections import Counter, defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
SAL_XLSX, SAL_JSON = sys.argv[1], sys.argv[2]
D = pickle.load(open("datos.pkl", "rb")); gnov = pickle.load(open("gnov.pkl", "rb"))
plan, cust, goct = D["plan"], D["cust"], D["glob_oct"]
por = defaultdict(list)
for p in plan:
    if p["FOLIO_N"]: por[p["FOLIO_N"]].append(p)
cf = {c["FOLIO_N"]: c for c in cust}
g = set(gnov)
PRODUCTO = {1: "Boleta de garantía", 2: "Depósito a plazo", 3: "Póliza (código 3: confirmar)", 4: "Vale vista", 5: "Certificado de fianza", 6: "Depósito a la vista", 8: "Pagaré", 9: "Póliza de garantía"}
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
para_dev, cobro_puntual, historial, quedan_gl, verificar = [], [], [], [], []
for f, c in cf.items():
    for p in por.get(f, []):
        n = num(p)
        if n is None: continue
        a, b = nd(c["DOCTO"]), nd(p["DOCUMENTO"])
        ok = a == b or (len(min(a, b, key=len)) >= 4 and (a in b or b in a))
        fd, rt = fecha(p["F_DEV"]), txt(p["RETIRA"])
        raro = p["F_DEV"] not in (None, "") and not isinstance(p["F_DEV"], (dt.datetime, int, float)) and not fd
        o = txt(p["OBS"]).upper()
        pista = "COBRO" if ("COBRO" in o or ("BANCO" in o and ("ENTREG" in o or "ENVIAD" in o))) else ("PRÓRROGA" if (o.startswith("PR.") or "PRORROG" in o or "PRÓRROG" in o) else "")
        x = dict(f=f, c=c, p=p, n=n, fd=fd, rt=rt, pista=pista, tipo=pista or "DEVOLUCIÓN", informa=f in g)
        if not ok:
            x["motivo"] = "El N° de documento de la boleta no coincide con la planilla (CUSTODIA %s / planilla %s)" % (txt(c["DOCTO"]), txt(p["DOCUMENTO"]))
            (quedan_gl if x["informa"] else verificar).append(x)
        elif raro:
            x["motivo"] = "La fecha de devolución de la planilla dice «%s» (no es una fecha) y la GLOBAL de noviembre no la informa" % txt(p["F_DEV"])
            (quedan_gl if x["informa"] else verificar).append(x)
        elif x["informa"]:
            x["motivo"] = "La GLOBAL de noviembre la informa (certificada): se queda en CUSTODIA con su N° anotado"
            quedan_gl.append(x)
        elif fd and rt: historial.append(x)
        elif fd or rt:
            x["motivo"] = "Fecha de devolución o quien retira incompleto"; verificar.append(x)
        elif pista == "COBRO": cobro_puntual.append(x)
        else: para_dev.append(x)
salen = {x["f"] for x in para_dev + cobro_puntual + historial}
custodia_despues = set(cf) - salen
bajas_antes, bajas_despues = set(cf) - g, custodia_despues - g
por_arq = g - set(cf)
rutnum = lambda x: int(re.sub(r"\D", "", str(x["c"]["RUT"])) or 0)
por_rut = Counter(rutnum(x) for x in para_dev)
cifras = dict(custodia_antes=len(cf), custodia_despues=len(custodia_despues), para_dev=len(para_dev), n_rut=len(por_rut), max_por_rut=max(por_rut.values()), cobro_puntual=len(cobro_puntual),
              historial=len(historial), historial_tipos=dict(Counter(x["tipo"] for x in historial)), quedan_global=len([x for x in quedan_gl if x["informa"]]), por_verificar=len(verificar),
              bajas_antes=len(bajas_antes), bajas_despues=len(bajas_despues), global_nov=len(g), custodia_en_global_despues=len(custodia_despues & g), por_arquear=len(por_arq),
              monto_para_dev=sum(x["c"]["MONTO_PESOS"] or 0 for x in para_dev), monto_hist=sum(x["c"]["MONTO_PESOS"] or 0 for x in historial),
              tipos_para_dev=dict(Counter(x["tipo"] for x in para_dev)), n_con_numero=len(para_dev) + len(cobro_puntual) + len(historial) + len(quedan_gl) + len(verificar))
assert cifras["custodia_en_global_despues"] + cifras["por_arquear"] == cifras["global_nov"], "no cuadra con la GLOBAL"
json.dump(cifras, open(SAL_JSON, "w"), ensure_ascii=False, indent=1)
print(json.dumps(cifras, ensure_ascii=False))

AZUL = PatternFill("solid", fgColor="1F3864"); CEL = PatternFill("solid", fgColor="EEF3FA")
wb = Workbook()
def hoja(nombre, enc, anchos, filas, fmt=None):
    ws = wb.create_sheet(nombre); ws.append(enc)
    for j, h in enumerate(enc, 1):
        c = ws.cell(row=1, column=j); c.fill = AZUL; c.font = Font(bold=True, color="FFFFFF", name="Calibri", size=10); c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = anchos[j - 1]
    ws.row_dimensions[1].height = 34
    for r in filas: ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for j, c in enumerate(row, 1):
            c.font = Font(name="Calibri", size=10)
            if fmt and fmt.get(j): c.number_format = fmt[j]
    ws.freeze_panes = "B2"; ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(enc)), max(ws.max_row, 2))
base = lambda x: [x["f"], "%s · %s" % (x["c"]["T"], PRODUCTO.get(x["c"]["T"], "?")), txt(x["c"]["DOCTO"]), txt(x["c"]["EMISOR"]), "%s-%s" % (x["c"]["RUT"], x["c"]["DV"]), txt(x["c"]["DEUDOR"]), fecha(x["c"]["F_TERMINO"]), x["c"]["MONTO_PESOS"]]
lst = sorted(para_dev, key=lambda x: (rutnum(x), x["n"], x["f"]))
hoja("PARA_DEVOLUCION", ["RUT deudor", "Deudor", "Boletas de este RUT", "Folio", "N° docto devolución", "Tipo (a confirmar si hay duda)", "Estado", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "F. Término", "Monto en pesos", "Observaciones (planilla Garantías)"],
     [13, 36, 11, 11, 12, 18, 16, 28, 16, 28, 12, 16, 44],
     [["%s-%s" % (x["c"]["RUT"], x["c"]["DV"]), txt(x["c"]["DEUDOR"]), por_rut[rutnum(x)], x["f"], x["n"], x["tipo"], "PARA DEVOLUCIÓN", "%s · %s" % (x["c"]["T"], PRODUCTO.get(x["c"]["T"], "?")), txt(x["c"]["DOCTO"]),
       txt(x["c"]["EMISOR"]), fecha(x["c"]["F_TERMINO"]), x["c"]["MONTO_PESOS"], txt(x["p"]["OBS"])] for x in lst], {11: "dd-mm-yyyy", 12: "#,##0"})
rr = defaultdict(list)
for x in lst: rr[rutnum(x)].append(x)
hoja("POR_RUT", ["RUT deudor", "Deudor", "Boletas para entregar juntas", "N° de devolución involucrados", "Monto en pesos"], [13, 40, 14, 40, 16],
     [["%s-%s" % (v[0]["c"]["RUT"], v[0]["c"]["DV"]), txt(v[0]["c"]["DEUDOR"]), len(v), ", ".join(str(n) for n in sorted({y["n"] for y in v})), sum(y["c"]["MONTO_PESOS"] or 0 for y in v)]
      for k, v in sorted(rr.items(), key=lambda kv: (-len(kv[1]), kv[0]))], {5: "#,##0"})
hoja("COBRO_PUNTUAL", ["Folio", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Monto en pesos", "N° docto", "Observaciones (planilla Garantías)", "Estado propuesto"],
     [11, 28, 16, 28, 13, 34, 12, 16, 10, 50, 34], [base(x) + [x["n"], txt(x["p"]["OBS"]), "FUERA DE CUSTODIA · COBRO (salida puntual)"] for x in sorted(cobro_puntual, key=lambda x: x["f"])], {7: "dd-mm-yyyy", 8: "#,##0"})
hoja("SALEN_A_HISTORIAL", ["Folio", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Monto en pesos", "Fecha baja", "Período baja", "Motivo", "N° docto devolución", "Nombre de quien retira", "RUT quien retira", "Observaciones (planilla Garantías)"],
     [11, 28, 16, 28, 13, 34, 12, 16, 12, 11, 12, 12, 34, 13, 40],
     [base(x) + [x["fd"], x["fd"].strftime("%Y-%m"), x["tipo"], x["n"], x["rt"], txt(x["p"]["RUT_RETIRA"]), txt(x["p"]["OBS"])] for x in sorted(historial, key=lambda x: (x["fd"], x["n"], x["f"]))], {7: "dd-mm-yyyy", 8: "#,##0", 9: "dd-mm-yyyy"})
hoja("SE_QUEDAN_EN_CUSTODIA", ["Folio", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Monto en pesos", "N° docto devolución (planilla)", "Por qué se queda", "Observaciones (planilla)"],
     [11, 28, 16, 28, 13, 34, 12, 16, 14, 70, 40], [base(x) + [x["n"], x["motivo"], txt(x["p"]["OBS"])] for x in sorted(quedan_gl, key=lambda x: x["f"])], {7: "dd-mm-yyyy", 8: "#,##0"})
hoja("POR_VERIFICAR", ["Folio", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Monto en pesos", "N° docto devolución (planilla)", "Qué hay que verificar", "Observaciones (planilla)"],
     [11, 28, 16, 28, 13, 34, 12, 16, 14, 70, 40], [base(x) + [x["n"], x["motivo"] + " · la GLOBAL de noviembre NO la informa: debería estar fuera de custodia", txt(x["p"]["OBS"])] for x in sorted(verificar, key=lambda x: x["f"])], {7: "dd-mm-yyyy", 8: "#,##0"})
conf = [x for x in para_dev + cobro_puntual + historial if x["pista"]]
hoja("TIPO_A_CONFIRMAR", ["Folio", "Va a", "Tipo propuesto", "N° docto devolución", "Fecha devolución (planilla)", "Quien retira", "Deudor", "Observaciones (planilla Garantías)"], [11, 30, 14, 12, 14, 30, 34, 80],
     [[x["f"], ("HISTORIAL (ya retirada)" if x in historial else ("COBRO PUNTUAL" if x in cobro_puntual else "PARA DEVOLUCIÓN")), x["tipo"], x["n"], x["fd"], x["rt"], txt(x["c"]["DEUDOR"]), txt(x["p"]["OBS"])] for x in sorted(conf, key=lambda x: (x["tipo"], x["f"]))], {5: "dd-mm-yyyy"})
cifras["pistas"] = len(conf); cifras["pistas_tipos"] = dict(Counter(x["tipo"] for x in conf))
json.dump(cifras, open(SAL_JSON, "w"), ensure_ascii=False, indent=1)
ws0 = wb["Sheet"]; ws0.title = "ESTRUCTURA"
F = lambda v: format(v, ",").replace(",", ".")
filas = [("ESTRUCTURA FINAL PREVISTA — CUSTODIA, PARA DEVOLUCIÓN E HISTORIAL (v2)", "", "", "", "t"),
 ("Proyección de solo lectura con las 6 planillas de Garantías (2019 a 2026), la CUSTODIA de octubre y la GLOBAL de noviembre. Regla: la GLOBAL manda; lo que tiene N° coincidente y la GLOBAL no informa sale de CUSTODIA.", "", "", "", "n"),
 ("", "", "", "", ""), ("LUGAR", "QUÉ ES", "ANTES", "DESPUÉS", "h"),
 ("CUSTODIA", "Cajas fuertes (lo que Contabilidad informa)", F(cifras["custodia_antes"]), F(cifras["custodia_despues"]), ""),
 ("PARA DEVOLUCIÓN (archivadores)", "Fuera de la caja, ordenados por RUT del deudor", "0", "%s boletas de %d RUT (hasta %d por RUT)" % (F(cifras["para_dev"]), cifras["n_rut"], cifras["max_por_rut"]), ""),
 ("COBRO (salida puntual)", "Fuera de custodia por cobro; si no se cobran, reingresan", "0", F(cifras["cobro_puntual"]), ""),
 ("HISTORIAL BAJAS", "Ya retiradas, con quién y cuándo", "0", F(cifras["historial"]), ""), ("", "", "", "", ""),
 ("RELACIÓN CON CONTABILIDAD (GLOBAL de noviembre = %s)" % F(cifras["global_nov"]), "", "", "", "h"),
 ("En CUSTODIA y en la GLOBAL", "", F(19798), F(cifras["custodia_en_global_despues"]), ""),
 ("En la GLOBAL y no en CUSTODIA (POR ARQUEAR, antes de la bitácora)", "", F(cifras["por_arquear"]), F(cifras["por_arquear"]), ""),
 ("Suma = GLOBAL", "", F(20351), F(cifras["custodia_en_global_despues"] + cifras["por_arquear"]), "b"), ("", "", "", "", ""),
 ("BAJAS (CUSTODIA que la GLOBAL ya no informa)", "", F(cifras["bajas_antes"]), F(cifras["bajas_despues"]), ""), ("", "", "", "", ""),
 ("SE QUEDAN EN CUSTODIA CON SU N° ANOTADO", "La GLOBAL las informa (certificadas): %d folios (hoja SE_QUEDAN_EN_CUSTODIA)" % cifras["quedan_global"], "", "", ""),
 ("POR VERIFICAR (fuera de la GLOBAL)", "%d folios con N° dudoso (hoja POR_VERIFICAR)" % cifras["por_verificar"], "", "", "")]
for i, (a, b, c, d, t) in enumerate(filas, 1):
    for j, v in enumerate((a, b, c, d), 1):
        cel = ws0.cell(row=i, column=j, value=v)
        cel.font = Font(name="Calibri", size=14 if t == "t" else 11, bold=t in ("t", "h", "b"), color="1F3864" if t in ("t", "h") else "000000")
        cel.alignment = Alignment(wrap_text=True, vertical="center")
        if t == "h": cel.fill = CEL
        if j >= 3 and t in ("", "b"): cel.alignment = Alignment(horizontal="right", vertical="center")
for col, w in zip("ABCD", (62, 62, 18, 40)): ws0.column_dimensions[col].width = w
ws0.sheet_view.showGridLines = False
wb.save(SAL_XLSX)
print("guardado", SAL_XLSX)

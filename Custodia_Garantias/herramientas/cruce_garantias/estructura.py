"""Estructura final prevista (solo lectura): Excel con lo que quedaría en archivadores / historial / custodia y las cifras para el PDF."""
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
listos, retiradas, quedan = [], [], []
for f, c in cf.items():
    for p in por.get(f, []):
        n = num(p)
        if n is None: continue
        a, b = nd(c["DOCTO"]), nd(p["DOCUMENTO"])
        ok = a == b or (len(min(a, b, key=len)) >= 4 and (a in b or b in a))
        fd, rt = fecha(p["F_DEV"]), txt(p["RETIRA"])
        raro = p["F_DEV"] not in (None, "") and not isinstance(p["F_DEV"], (dt.datetime, int, float)) and not fd
        pista = ""
        o = txt(p["OBS"]).upper()
        if "COBRO" in o: pista = "COBRO"
        elif o.startswith("PR.") or "PRORROG" in o: pista = "PRÓRROGA"
        item = dict(f=f, c=c, p=p, n=n, fd=fd, rt=rt, pista=pista)
        if not ok:
            item["motivo"] = "El N° de documento de la boleta no coincide con la planilla de Garantías (CUSTODIA %s / planilla %s)" % (txt(c["DOCTO"]), txt(p["DOCUMENTO"])); quedan.append(item)
        elif raro:
            item["motivo"] = "La fecha de devolución de la planilla no es una fecha («%s»)" % txt(p["F_DEV"]); quedan.append(item)
        elif fd and rt: retiradas.append(item)
        elif fd or rt:
            item["motivo"] = "Fecha de devolución o quien retira incompleto"; quedan.append(item)
        else: listos.append(item)
mueven = {x["f"] for x in listos + retiradas}
g = set(gnov)
aun = sorted(x["f"] for x in listos + retiradas if x["f"] in g)
custodia_despues = set(cf) - mueven
bajas_antes, bajas_despues = set(cf) - g, custodia_despues - g
por_arq = g - set(cf)
numeros = sorted({x["n"] for x in listos})
cifras = dict(custodia_antes=len(cf), custodia_despues=len(custodia_despues), listos=len(listos), n_listos=len(numeros), n_min=min(numeros), n_max=max(numeros), retiradas=len(retiradas),
              quedan=len(quedan), bajas_antes=len(bajas_antes), bajas_despues=len(bajas_despues), aun=len(aun), por_arquear=len(por_arq), global_nov=len(g),
              custodia_en_global_despues=len(custodia_despues & g), monto_listos=sum(x["c"]["MONTO_PESOS"] or 0 for x in listos), monto_ret=sum(x["c"]["MONTO_PESOS"] or 0 for x in retiradas),
              mayor_n=max(Counter(x["n"] for x in listos).values()), pistas=sum(1 for x in listos + retiradas if x["pista"]))
assert cifras["custodia_en_global_despues"] + cifras["aun"] + cifras["por_arquear"] == cifras["global_nov"], "no cuadra con la GLOBAL"
json.dump(cifras, open(SAL_JSON, "w"), ensure_ascii=False, indent=1)
print(json.dumps(cifras, ensure_ascii=False))

AZUL = PatternFill("solid", fgColor="1F3864"); CEL = PatternFill("solid", fgColor="EEF3FA"); VER = PatternFill("solid", fgColor="E2EFDA"); AMB = PatternFill("solid", fgColor="FFF2CC"); ROJ = PatternFill("solid", fgColor="FCE4E4")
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
    return ws
base = lambda x: [x["f"], "%s · %s" % (x["c"]["T"], PRODUCTO.get(x["c"]["T"], "?")), txt(x["c"]["DOCTO"]), txt(x["c"]["EMISOR"]), "%s-%s" % (x["c"]["RUT"], x["c"]["DV"]), txt(x["c"]["DEUDOR"]),
                  fecha(x["c"]["F_TERMINO"]), x["c"]["MONTO_PESOS"]]
cuenta = Counter(x["n"] for x in listos)
# ARCHIVADORES: ordenados por N° de devolución (como en los archivadores enumerados)
lst = sorted(listos, key=lambda x: (x["n"], x["f"]))
ws = hoja("ARCHIVADORES_PREVISTOS", ["N° docto devolución", "Boletas en este N°", "Folio", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Monto en pesos",
          "Estado previsto", "Archivador N° (opcional, se anota al guardar)", "Contabilidad aún lo informa (GLOBAL nov)", "Pista en observaciones"],
          [13, 11, 11, 28, 16, 28, 13, 34, 12, 16, 34, 18, 16, 16],
          [[x["n"], cuenta[x["n"]]] + base(x) + ["ENDOSADO LISTO PARA DEVOLUCIÓN", "", "SÍ" if x["f"] in g else "NO", x["pista"]] for x in lst], {9: "dd-mm-yyyy", 10: "#,##0"})
# HISTORIAL
rts = sorted(retiradas, key=lambda x: (x["fd"], x["n"], x["f"]))
hoja("SALEN_A_HISTORIAL", ["Folio", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Monto en pesos", "Fecha baja (devolución)", "Período baja", "Motivo",
      "N° docto devolución", "Nombre de quien retira", "RUT quien retira", "Observaciones (planilla Garantías)", "Contabilidad aún lo informa (GLOBAL nov)"], [11, 28, 16, 28, 13, 34, 12, 16, 14, 11, 12, 12, 34, 13, 40, 16],
      [base(x) + [x["fd"], x["fd"].strftime("%Y-%m"), "DEVOLUCIÓN", x["n"], x["rt"], txt(x["p"]["RUT_RETIRA"]), txt(x["p"]["OBS"]), "SÍ" if x["f"] in g else "NO"] for x in rts],
      {7: "dd-mm-yyyy", 8: "#,##0", 9: "dd-mm-yyyy"})
# QUEDAN
hoja("SE_QUEDAN_EN_CUSTODIA", ["Folio", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Monto en pesos", "N° docto devolución (planilla)", "Por qué se queda", "Observaciones (planilla)"],
      [11, 28, 16, 28, 13, 34, 12, 16, 14, 60, 40], [base(x) + [x["n"], x["motivo"], txt(x["p"]["OBS"])] for x in sorted(quedan, key=lambda x: x["f"])], {7: "dd-mm-yyyy", 8: "#,##0"})
# CONTABILIDAD AÚN INFORMA
hoja("CONTABILIDAD_AUN_INFORMA", ["Folio", "Estado previsto", "N° docto devolución", "Producto (T)", "Docto. (CUSTODIA)", "Emisor", "RUT deudor", "Deudor", "F. Término", "Monto en pesos"], [11, 40, 12, 28, 16, 28, 13, 34, 12, 16],
      [[x["f"], "ENDOSADO LISTO PARA DEVOLUCIÓN" if x in listos else "RETIRADA (según planilla)", x["n"]] + base(x)[1:] for x in sorted(listos + retiradas, key=lambda x: x["f"]) if x["f"] in g], {9: "dd-mm-yyyy", 10: "#,##0"})
# ESTRUCTURA
ws0 = wb["Sheet"]; ws0.title = "ESTRUCTURA"
F = lambda v: format(v, ",").replace(",", ".")
filas = [
    ("ESTRUCTURA FINAL PREVISTA — CUSTODIA, ARCHIVADORES E HISTORIAL", "", "", "", "t"),
    ("Proyección de solo lectura con tus datos (CUSTODIA de octubre, planillas de Garantías y GLOBAL de noviembre). Regla: coincide → sale; no coincide → se queda.", "", "", "", "n"),
    ("", "", "", "", ""),
    ("LUGAR", "QUÉ ES", "ANTES", "DESPUÉS", "h"),
    ("CUSTODIA", "Boletas en las cajas fuertes (lo que Contabilidad informa)", F(cifras["custodia_antes"]), F(cifras["custodia_despues"]), ""),
    ("ENDOSADOS (archivadores)", "ENDOSADO LISTO PARA DEVOLUCIÓN, fuera de la caja, enumerados por N° de devolución", "0", "%s boletas en %d N° (del %d al %d)" % (F(cifras["listos"]), cifras["n_listos"], cifras["n_min"], cifras["n_max"]), ""),
    ("HISTORIAL BAJAS", "Lo que ya salió (con quién retiró y cuándo)", "0", "%s boletas (devolución)" % F(cifras["retiradas"]), ""),
    ("", "", "", "", ""),
    ("RELACIÓN CON CONTABILIDAD (GLOBAL de noviembre = %s)" % F(cifras["global_nov"]), "", "", "", "h"),
    ("En CUSTODIA y en la GLOBAL", "", F(19798), F(cifras["custodia_en_global_despues"]), ""),
    ("Endosados/retirados que la GLOBAL aún informa (Contabilidad debe rebajarlos)", "", "—", F(cifras["aun"]), ""),
    ("En la GLOBAL y no en CUSTODIA (POR ARQUEAR, antes de la bitácora)", "", F(cifras["por_arquear"]), F(cifras["por_arquear"]), ""),
    ("Suma = GLOBAL", "", F(20351), F(cifras["custodia_en_global_despues"] + cifras["aun"] + cifras["por_arquear"]), "b"),
    ("", "", "", "", ""),
    ("BAJAS (CUSTODIA que la GLOBAL ya no informa)", "", F(cifras["bajas_antes"]), F(cifras["bajas_despues"]), ""),
    ("", "", "", "", ""),
    ("SE QUEDAN EN CUSTODIA PARA REVISAR", "%d folios con N° cuyo cruce no es confiable (ver hoja SE_QUEDAN_EN_CUSTODIA)" % cifras["quedan"], "", "", "h"),
]
for i, (a, b, c, d, t) in enumerate(filas, 1):
    for j, v in enumerate((a, b, c, d), 1):
        cel = ws0.cell(row=i, column=j, value=v)
        cel.font = Font(name="Calibri", size=14 if t == "t" else 11, bold=t in ("t", "h", "b"), color="1F3864" if t in ("t", "h") else "000000")
        cel.alignment = Alignment(wrap_text=True, vertical="center")
        if t == "h": cel.fill = CEL
        if j >= 3 and t in ("", "b"): cel.alignment = Alignment(horizontal="right", vertical="center")
for col, w in zip("ABCD", (62, 62, 18, 36)): ws0.column_dimensions[col].width = w
ws0.sheet_view.showGridLines = False
wb.save(SAL_XLSX)
print("guardado", SAL_XLSX)

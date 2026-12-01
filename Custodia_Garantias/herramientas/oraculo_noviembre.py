"""ORÁCULO independiente de Excel: emula el cruce por folio con el archivo de noviembre y entrega los valores
esperados (20.351 / 19.798 / 553 / 44 / 51 / 416 / 47 / VENCIDA). Sirve para contrastar lo que obtenga la macro.
No requiere Excel. Uso:  python3 -I oraculo_noviembre.py <noviembre.xlsx> <planilla.xlsx>
"""
import sys
import re
from collections import Counter
from decimal import Decimal, InvalidOperation
from openpyxl import load_workbook

nov_path, plan_path = sys.argv[1], sys.argv[2]


def txt(v):
    return "" if v is None else str(v).strip()


def key_folio(v):
    """Réplica de KeyFolio() del borrador: numérico -> entero normalizado; resto -> texto en mayúsculas."""
    s = txt(v)
    if not s:
        return ""
    try:
        d = Decimal(s)
        if d == d.to_integral_value():
            return str(int(d))
        return str(d)
    except InvalidOperation:
        return s.upper()


def key_doc(docto, rut):
    d, r = key_folio(docto), key_folio(rut)
    return f"{d}|{r}" if d and r else ""


# ---------------- Noviembre ----------------
wb = load_workbook(nov_path, read_only=True, data_only=False)
print("Hojas en archivo Contabilidad:", wb.sheetnames)
ws = wb[wb.sheetnames[0]]
rows = list(ws.iter_rows(values_only=True))
hdr = rows[0]
print("Encabezados fila 1:", hdr)
data = [r[:17] for r in rows[1:]]
print("Filas bajo encabezado:", len(data))

folio_i = 11
validas, dup, ign = [], 0, 0
vistos = set()
for r in data:
    k = key_folio(r[folio_i])
    if not k or not re.fullmatch(r"-?\d+", k):
        if txt(r[folio_i]):
            ign += 1
        continue
    if k in vistos:
        dup += 1
        continue
    vistos.add(k)
    validas.append(r)
print("Folios válidos:", len(validas), "| repetidos:", dup, "| ignorados (no numéricos):", ign)
print("Es:", Counter(txt(r[12]).upper() for r in validas))
print("Suma Monto en pesos:", sum(r[16] for r in validas if isinstance(r[16], (int, float))))
print("Tipos Docto:", Counter(type(r[2]).__name__ for r in validas), "| DV:", Counter(type(r[5]).__name__ for r in validas))
print("Glosas que empiezan con '=':", sum(1 for r in validas if isinstance(r[10], str) and r[10].lstrip().startswith("=")))
print("Glosas que empiezan con '+', '-' o '@':", sum(1 for r in validas if isinstance(r[10], str) and r[10].lstrip()[:1] in "+-@" and r[10].strip()))
print("Textos tipo número/fecha en Docto/Ref (riesgo de conversión):",
      sum(1 for r in validas if isinstance(r[2], str) and re.fullmatch(r"\d+[-/]\d+", r[2].strip())),
      sum(1 for r in validas if isinstance(r[13], str) and re.fullmatch(r"\d+[-/]\d+", r[13].strip())))
print("Ejemplos Docto texto:", [r[2] for r in validas if isinstance(r[2], str)][:6])
print("Ejemplos Ref:", [r[13] for r in validas[:6]])
print("Largo máx. glosa:", max(len(r[10]) for r in validas if isinstance(r[10], str)))

# ---------------- Planilla ----------------
wp = load_workbook(plan_path, read_only=True, data_only=False)
cust = [r[:20] for r in wp["CUSTODIA"].iter_rows(min_row=6, values_only=True) if r[11] is not None]
inc = [r[:21] for r in wp["INCIDENCIAS"].iter_rows(min_row=6, values_only=True) if r[11] is not None]
print("\nCUSTODIA:", len(cust), "| INCIDENCIAS:", len(inc))

dC = {key_folio(r[11]): r for r in cust}
dCDoc = {}
for r in cust:
    kd = key_doc(r[2], r[4])
    if kd and kd not in dCDoc:
        dCDoc[kd] = txt(r[11])
dInc = {key_folio(r[11]) for r in inc if txt(r[20]).upper() == "VIGENTE"}

gl = {key_folio(r[11]): r for r in validas}
dGDoc = {}
for r in validas:
    kd = key_doc(r[2], r[4])
    if kd and kd not in dGDoc:
        dGDoc[kd] = txt(r[11])

en_cust = sum(1 for k in gl if k in dC)
por_arq = [k for k in gl if k not in dC]
prev = sum(1 for k in por_arq if k in dInc)
refol = sum(1 for k in por_arq if key_doc(gl[k][2], gl[k][4]) in dCDoc and key_doc(gl[k][2], gl[k][4]))
print("Ya en custodia:", en_cust, "(esperado 19798)")
print("POR ARQUEAR:", len(por_arq), "(esperado 553) | incidencias previas:", prev, "(44) | posibles refoliados:", refol, "(51)")
print("Incidencias vigentes que NO vienen en la GLOBAL:", sum(1 for k in dInc if k not in gl))
print("Incidencias vigentes que son además refoliado:", sum(1 for k in por_arq if k in dInc and key_doc(gl[k][2], gl[k][4]) in dCDoc))

bajas = [k for k in dC if k not in gl]
refb = sum(1 for k in bajas if key_doc(dC[k][2], dC[k][4]) and key_doc(dC[k][2], dC[k][4]) in dGDoc)
print("BAJAS (en CUSTODIA, no en GLOBAL):", len(bajas), "(esperado 416) | refoliados:", refb, "(47)")

# Cuadratura con precedencia: CUSTODIA -> POR ARQUEAR -> INCIDENCIA vigente
enC = enA = enI = sinC = 0
for k in gl:
    if k in dC:
        enC += 1
    elif k in set(por_arq):
        enA += 1
    elif k in dInc:
        enI += 1
    else:
        sinC += 1
print(f"Cuadratura: {len(gl)} = {enC} + {enA} + {enI} (sin clasificar {sinC})")

# VENCIDA: comparación de fecha de corte vs. fecha de hoy (2026-12-01)
import datetime as dt
corte = dt.datetime(2026, 11, 30)
hoy = dt.datetime(2026, 12, 1)
venc_corte = sum(1 for k in bajas if isinstance(dC[k][8], dt.datetime) and dC[k][8] < corte)
venc_hoy = sum(1 for k in bajas if isinstance(dC[k][8], dt.datetime) and dC[k][8] < hoy)
venc_corte_le = sum(1 for k in bajas if isinstance(dC[k][8], dt.datetime) and dC[k][8] <= corte)
print("Bajas VENCIDAS: F.Término < corte (30-11):", venc_corte, "| F.Término <= corte (criterio aprobado):", venc_corte_le, "| < fecha de hoy (01-12):", venc_hoy)
print("Bajas con F.Término vacía o no-fecha:", sum(1 for k in bajas if not isinstance(dC[k][8], dt.datetime)))

# Docto/RUT repetidos dentro de la misma base (un mismo Docto+RUT con varios folios)
c_dups = Counter(key_doc(r[2], r[4]) for r in cust if key_doc(r[2], r[4]))
g_dups = Counter(key_doc(r[2], r[4]) for r in validas if key_doc(r[2], r[4]))
print("Docto+RUT con >1 folio en CUSTODIA:", sum(1 for v in c_dups.values() if v > 1), "| en GLOBAL nov:", sum(1 for v in g_dups.values() if v > 1))
print("Filas sin RUT o sin Docto (no cruzan refoliado) CUST/GLOBAL:",
      sum(1 for r in cust if not key_doc(r[2], r[4])), sum(1 for r in validas if not key_doc(r[2], r[4])))

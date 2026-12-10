"""Maqueta de la hoja de impresión de POR ARQUEAR (datos reales de noviembre, solo para vista previa; v6.4: ordenada por folio y sin Monto en pesos).
Uso: python3 -I maqueta_impresion.py planilla.xlsx noviembre.xlsx salida.xlsx [papel: carta|oficio]
"""
import datetime as dt
import re
import sys
from decimal import Decimal, InvalidOperation

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

plan, nov, salida = sys.argv[1:4]
papel = sys.argv[4] if len(sys.argv) > 4 else "carta"


def txt(v):
    return "" if v is None else str(v).strip()


def kf(v):
    s = txt(v)
    if not s:
        return ""
    try:
        d = Decimal(s)
        return str(int(d)) if d == d.to_integral_value() else str(d)
    except InvalidOperation:
        return s.upper()


wn = load_workbook(nov, read_only=True)
N = [r[:17] for r in list(wn[wn.sheetnames[0]].iter_rows(values_only=True))[1:]]
wp = load_workbook(plan, read_only=True)
C = [r[:20] for r in wp["CUSTODIA"].iter_rows(min_row=6, values_only=True) if r[11] is not None]
INC = [r[:21] for r in wp["INCIDENCIAS"].iter_rows(min_row=6, values_only=True) if r[11] is not None]

dC = {kf(r[11]) for r in C}
dCDoc = {}
for r in C:
    dCDoc.setdefault(f"{kf(r[2])}|{kf(r[4])}", []).append(txt(r[11]))
dInc = {kf(r[11]): f"{txt(r[18])}: {txt(r[17])}" for r in INC if txt(r[20]).upper() == "VIGENTE"}

filas = []
for r in N:
    if kf(r[11]) in dC:
        continue
    alerta = ""
    if kf(r[11]) in dInc:
        alerta = f"INCIDENCIA PREVIA ({dInc[kf(r[11])]})"
    kd = f"{kf(r[2])}|{kf(r[4])}"
    if kd in dCDoc:
        f = dCDoc[kd]
        alerta += (" | " if alerta else "") + "POSIBLE REFOLIADO: en CUSTODIA con " + ("folio " if len(f) == 1 else "folios ") + ", ".join(f[:3])
    filas.append((r, alerta))
print("POR ARQUEAR (simulado):", len(filas), "filas")



def clave_orden(v):
    """Réplica de ClaveOrdenFolio() de modCustodia.bas: numéricos primero (menor a mayor), luego texto, al final sin folio."""
    k = kf(v)
    if not k:
        return "2"
    if k.isdigit() and len(k) <= 18:
        return "0" + k.rjust(18, "0")
    return "1" + k


def shell(clave):
    """Réplica de OrdenarIndices() (Shell sort con pasos 1, 4, 13, 40...) sobre una lista de claves; devuelve los índices ordenados."""
    n = len(clave)
    idx = list(range(n))
    gap = 1
    while gap < n // 3:
        gap = gap * 3 + 1
    while gap >= 1:
        for i in range(gap, n):
            tmp = idx[i]
            j = i
            while j >= gap and not (clave[idx[j - gap]] <= clave[tmp]):
                idx[j] = idx[j - gap]
                j -= gap
            idx[j] = tmp
        gap //= 3
    return idx


orden = shell([clave_orden(r[11]) for r, _ in filas])
assert orden == sorted(range(len(filas)), key=lambda i: clave_orden(filas[i][0][11])), "el orden de la macro no coincide"
filas = [filas[i] for i in orden]
folios_ord = [int(kf(r[11])) for r, _ in filas]
assert folios_ord == sorted(folios_ord), "no quedó ordenada por folio"
print("Orden por folio verificado (réplica de la macro):", folios_ord[0], "→", folios_ord[-1])

# muestra: la lista completa que se imprimiría (si se pide con MAQUETA_N se limita a las primeras N filas)
import os
muestra = filas[: int(os.environ["MAQUETA_N"])] if os.environ.get("MAQUETA_N") else filas

AZUL = "1F3864"
wb = Workbook()
ws = wb.active
ws.title = "POR ARQUEAR"
cols = [  # (encabezado, ancho, índice en A:Q, alineación)
    ("Folio", 10, 11, "center"), ("T", 4, 1, "center"), ("Docto.", 12, 2, "center"), ("Emisor", 21, 3, "left"), ("Deudor garantía", 28, 6, "left"),
    ("F. término", 11, 8, "center"), ("Es", 4, 12, "center"),
    ("Alerta", 29, None, "left"), ("Resultado\nE / NE", 11, "blank", "center"), ("Observación", 20, "blank", "left"),
]
fino = Side(style="thin", color="808080")
borde = Border(left=fino, right=fino, top=fino, bottom=fino)
for j, (h, w, _, _) in enumerate(cols, start=1):
    c = ws.cell(row=1, column=j, value=h)
    c.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = borde
    ws.column_dimensions[chr(64 + j)].width = w
ws.row_dimensions[1].height = 28
for i, (r, a) in enumerate(muestra, start=2):
    for j, (h, w, idx, al) in enumerate(cols, start=1):
        if h == "Alerta":
            v = a
        elif idx == "blank":
            v = None
        else:
            v = r[idx]
            if isinstance(v, dt.datetime):
                v = v.date()
        c = ws.cell(row=i, column=j, value=v)
        c.font = Font(name="Calibri", size=9, bold=(h == "Folio"))
        c.alignment = Alignment(horizontal=al, vertical="center", wrap_text=True)
        c.border = borde
        if h == "F. término":
            c.number_format = "dd-mm-yyyy"
        if h == "Alerta" and a:
            c.font = Font(name="Calibri", size=8, bold=True, color="9C0006")
            c.fill = PatternFill("solid", fgColor="FFF2CC")
        if idx == "blank":
            c.fill = PatternFill("solid", fgColor="FFFFFF")
    ws.row_dimensions[i].height = 27
    if i % 2 == 1:
        for j in range(1, 8):
            ws.cell(row=i, column=j).fill = PatternFill("solid", fgColor="F2F2F2")

# --- configuración de página
ws.page_setup.orientation = "landscape"
ws.page_setup.paperSize = ws.PAPERSIZE_LETTER if papel == "carta" else ws.PAPERSIZE_LEGAL
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.print_title_rows = "1:1"
ws.page_margins.left = ws.page_margins.right = 0.4
ws.page_margins.top = 0.95
ws.page_margins.bottom = 0.75
ws.page_margins.header = 0.3
ws.page_margins.footer = 0.3
ws.print_options.horizontalCentered = True
ws.oddHeader.left.text = "LISTA DE ARQUEO FÍSICO — POR ARQUEAR"
ws.oddHeader.left.size = 13
ws.oddHeader.left.font = "Calibri,Bold"
ws.oddHeader.center.text = "Período: Noviembre 2026 · Corte 30-11-2026 · Pendientes: %d documentos · Orden: por folio" % len(filas)
ws.oddHeader.center.size = 9
ws.oddHeader.right.text = "Impreso: 02-12-2026 09:30"
ws.oddHeader.right.size = 9
ws.oddFooter.left.text = "Arqueado por: ______________________   Fecha: ____/____/______"
ws.oddFooter.left.size = 9
ws.oddFooter.center.text = "Tesorería SERVIU Metropolitano"
ws.oddFooter.center.size = 8
ws.oddFooter.right.text = "Página &P de &N"
ws.oddFooter.right.size = 9
wb.save(salida)
print("maqueta:", salida, "|", len(muestra), "filas de muestra |", papel)

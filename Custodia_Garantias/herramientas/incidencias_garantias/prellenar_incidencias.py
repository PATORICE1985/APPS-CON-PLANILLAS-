"""Deja la hoja INCIDENCIAS de un .xlsm v6.5 ya armada para PREPARAR CORREO: escribe Fundamento (V), Solicitud (W) y ¿Lista? (X)
tal como lo haría ARMAR FUNDAMENTOS + REVISAR, usando la BASE GLOBAL que el MISMO libro tiene cargada (sin Excel).
Uso: python3 -I -W ignore prellenar_incidencias.py entrada.xlsm salida.xlsm "Octubre 2026"      (el 3.er dato es el período de la GLOBAL cargada en el libro)
Solo cambia las celdas V, W y X de las incidencias VIGENTES de la hoja INCIDENCIAS (y la altura de sus filas); el resto del archivo queda byte a byte igual."""
import html
import math
import os
import re
import sys
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import oraculo_incidencias as o  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

entrada, salida, per_global = sys.argv[1:4]

# --- datos del libro (la GLOBAL es la hoja GLOBAL del mismo libro)
wb = load_workbook(entrada, read_only=True, data_only=True)


def filas(nombre, n):
    return [tuple(r[:n]) for r in wb[nombre].iter_rows(min_row=6, values_only=True) if r[11] is not None]


cust, inc_filas = filas("CUSTODIA", 20), filas("INCIDENCIAS", 21)
pdev, hist = filas("PARA DEVOLUCIÓN", 24), filas("HISTORIAL BAJAS", 23)
g = {o.key_folio(r[11]) for r in wb["GLOBAL"].iter_rows(min_row=6, values_only=True) if r[11] is not None}
calc = o.calcular(cust, inc_filas, pdev, hist, g, per_global)

# --- celdas a escribir por fila de la hoja (las incidencias empiezan en la fila 6, en el mismo orden)
valores = {}
for i, d in enumerate(calc):
    if not d["vigente"]:
        continue
    fila = 6 + i
    x = d["falta"] if d["falta"] else ("LISTA" if d["fund"] and d["solic"] else ("FALTA: presiona ARMAR FUNDAMENTOS" if not d["fund"] else "FALTA: escribe la Solicitud a Garantías (columna W)"))
    valores[fila] = (d["fund"], d["solic"], x)


def inline(ref, estilo, txt):
    if txt == "":
        return '<c r="%s" s="%d"/>' % (ref, estilo)
    return '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, estilo, html.escape(txt, quote=False))


zin = zipfile.ZipFile(entrada)
xml = zin.read("xl/worksheets/sheet4.xml").decode("utf-8")
cambios = 0
for fila, (fund, solic, x) in valores.items():
    for col, estilo, txt in (("V", 27, fund), ("W", 27, solic), ("X", 28, x)):
        viejo = '<c r="%s%d" s="%d"/>' % (col, fila, estilo)
        assert xml.count(viejo) == 1, "no se encontró %s%d vacía con el estilo esperado" % (col, fila)
        xml = xml.replace(viejo, inline("%s%d" % (col, fila), estilo, txt))
        cambios += 1
    lineas = max(math.ceil(len(fund) / 88), math.ceil(len(solic) / 55), math.ceil(len(x) / 26), 1)      # alto aproximado para que se lea sin ajustar a mano
    fila_xml = re.search(r'<row r="%d" [^>]*>' % fila, xml).group(0)
    assert " ht=" not in fila_xml
    xml = xml.replace(fila_xml, fila_xml.replace('<row r="%d" ' % fila, '<row r="%d" ht="%.1f" ' % (fila, 13.0 * lineas + 3), 1), 1)

with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
    for it in zin.infolist():
        datos = xml.encode("utf-8") if it.filename == "xl/worksheets/sheet4.xml" else zin.read(it.filename)
        zout.writestr(it, datos, compress_type=zipfile.ZIP_DEFLATED)
n_l = sum(1 for v in valores.values() if v[2] == "LISTA")
print("incidencias vigentes:", len(valores), "· LISTAS:", n_l, "· con FALTA:", len(valores) - n_l, "· celdas escritas:", cambios)

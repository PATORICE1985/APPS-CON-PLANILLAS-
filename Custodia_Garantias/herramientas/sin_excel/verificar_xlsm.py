"""Verifica el .xlsm armado sin Excel (v3.0). Uso: python3 -W ignore -I verificar_xlsm.py original.xlsx modCustodia.bas salida.xlsm"""
import io
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

QUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, QUI)
sys.path.insert(0, os.path.join(QUI, "..", "pipt", "lib"))
import olefile  # noqa: E402

import dirparse  # noqa: E402
import ovba  # noqa: E402

orig, bas, xlsm = sys.argv[1:4]
ok = True


def chk(cond, msg):
    global ok
    print(("  OK   " if cond else "  FALLA ") + msg)
    ok = ok and cond


zo, zx = zipfile.ZipFile(orig), zipfile.ZipFile(xlsm)
print("1) Estructura del ZIP")
chk(zx.testzip() is None, "ZIP íntegro (CRC)")
bien = True
for n in zx.namelist():
    if n.endswith((".xml", ".rels", ".vml")):
        try:
            ET.fromstring(zx.read(n))
        except Exception as e:
            bien = False
            print("     XML mal formado:", n, e)
chk(bien, "todas las partes XML/rels/vml están bien formadas")
ct = zx.read("[Content_Types].xml").decode()
chk('Extension="bin" ContentType="application/vnd.ms-office.vbaProject"' in ct, "tipo de contenido de vbaProject.bin declarado")
chk("sheet.macroEnabled.main+xml" in ct, "libro declarado como habilitado para macros")
partes_ct = re.findall(r'PartName="/([^"]+)"', ct)
chk(all(p in zx.namelist() for p in partes_ct), "todas las partes declaradas en [Content_Types] existen en el ZIP")
chk(all(re.search(r'Extension="%s"' % p.rsplit(".", 1)[1], ct) or ("/" + p) in ct for p in zx.namelist() if not p.endswith("/")),
    "todas las partes del ZIP tienen tipo de contenido")
# rutas de las relaciones existentes
mal = []
for n in zx.namelist():
    if n.endswith(".rels"):
        base = os.path.dirname(os.path.dirname(n))
        for t in re.findall(r'Target="([^"]+)"', zx.read(n).decode()):
            if t.startswith("http"):
                continue
            ruta = os.path.normpath(os.path.join(base, t)).replace("\\", "/") if not t.startswith("/") else t[1:]
            if ruta not in zx.namelist():
                mal.append((n, t))
chk(not mal, "todas las relaciones (.rels) apuntan a partes que existen %s" % (mal[:3] if mal else ""))

print("2) Datos y botones")
cambiadas = [n for n in zo.namelist() if zo.read(n) != zx.read(n)]
print("     partes modificadas:", cambiadas)
for hoja, nom in (("sheet4", "INCIDENCIAS"), ("sheet6", "GLOBAL")):
    chk("xl/worksheets/%s.xml" % hoja not in cambiadas, "%s idéntica byte a byte" % nom)
dato = lambda z: re.search(r"<sheetData>.*</sheetData>", z.read("xl/worksheets/sheet3.xml").decode(), re.S).group(0)  # noqa: E731
chk(dato(zo) == dato(zx), "CUSTODIA: los 20.214 registros (sheetData) son idénticos al original; solo se agregó formato condicional")
macros = []
for n in zx.namelist():
    if re.match(r"xl/worksheets/sheet\d+\.xml", n):
        macros += re.findall(r'macro="\[0\]!([A-Za-z]+)"', zx.read(n).decode())
chk(len(macros) == 30, f"30 botones con macro asignada ({len(macros)} encontrados)")
fuente = open(bas, "rb").read().decode("cp1252")
faltan = sorted({m for m in macros if not re.search(r"^Public Sub %s\(\)" % m, fuente, re.M)})
chk(not faltan, "cada macro de botón existe como 'Public Sub' en el módulo %s" % (faltan or ""))
vml = "".join(zx.read(n).decode() for n in zx.namelist() if n.endswith(".vml"))
chk(len(re.findall(r"<x:FmlaMacro>", vml)) == 30, "30 botones en los dibujos VML")
dr = "".join(zx.read(n).decode() for n in zx.namelist() if re.match(r"xl/drawings/drawing\d+\.xml", n))
chk(len(re.findall(r'name="Button \d+" hidden="1"', dr)) == 30, "30 botones en los dibujos DrawingML")
ids = re.findall(r'<xdr:cNvPr id="(\d+)" name="Button', dr)
chk(len(ids) == len(set(ids)), "ids de botones únicos en todo el libro")
nct = len(re.findall(r"xl/ctrlProps/ctrlProp\d+\.xml", " ".join(zx.namelist())))
chk(nct == 30, f"30 archivos ctrlProp ({nct})")

print("3) Proyecto VBA (olefile + parser MS-OVBA propio + olevba)")
b = zx.read("xl/vbaProject.bin")
o = olefile.OleFileIO(io.BytesIO(b))
d = ovba.decompress(o.openstream("VBA/dir").read())
regs, _, _ = dirparse.parse(d)
mods = [kw["name"].decode() for _, n, kw in regs if n == "MODULE"]
print("     módulos en dir:", mods)
chk(mods == ["ThisWorkbook"] + ["Hoja%d" % i for i in range(1, 9)] + ["modCustodia"], "10 módulos: ThisWorkbook + Hoja1..8 + modCustodia")
src = ovba.decompress(o.openstream("VBA/modCustodia").read())
chk(src == open(bas, "rb").read(), "el código de modCustodia guardado es IDÉNTICO al .bas (%d bytes)" % len(src))
tm = ovba.decompress(o.openstream("VBA/Hoja8").read()).decode("cp1252")
chk("Private Sub Worksheet_Change(ByVal Target As Range)" in tm and "modCustodia.FolioCambio Target" in tm and re.search(r"^Public Sub FolioCambio\(", open(bas, "rb").read().decode("cp1252"), re.M),
    "hoja MOVIMIENTOS (Hoja8): Worksheet_Change -> modCustodia.FolioCambio (datos del folio al escribirlo)")
tw = ovba.decompress(o.openstream("VBA/ThisWorkbook").read()).decode("cp1252")
chk("Private Sub Workbook_Open()" in tw and "modCustodia.AlAbrir" in tw, "ThisWorkbook contiene Workbook_Open -> modCustodia.AlAbrir")
sheets_cn = re.findall(r'<sheetPr codeName="([^"]+)"', "".join(zx.read("xl/worksheets/sheet%d.xml" % i).decode() for i in range(1, 9)))
chk(sheets_cn == ["Hoja%d" % i for i in range(1, 9)], "codeName de las 8 hojas = Hoja1..Hoja8 (coinciden con los módulos)")
from oletools.olevba import VBA_Parser  # noqa: E402
vp = VBA_Parser(os.path.basename(xlsm), data=open(xlsm, "rb").read())
nombres = [(m[2], len(m[3])) for m in vp.extract_macros()]
chk(vp.detect_vba_macros() and any(n[0].startswith("modCustodia") for n in nombres), "olevba detecta y extrae modCustodia desde el .xlsm")

print("4) Lectura con openpyxl (keep_vba)")
from openpyxl import load_workbook  # noqa: E402
wb = load_workbook(xlsm, keep_vba=True)
chk(wb.sheetnames == ["INICIO", "POR ARQUEAR", "CUSTODIA", "INCIDENCIAS", "BAJAS", "GLOBAL", "HISTORIAL BAJAS", "MOVIMIENTOS"], "8 hojas en su orden")
h = wb["HISTORIAL BAJAS"]
chk([h["V5"].value, h["W5"].value] == ["Motivo", "Observación"], "HISTORIAL BAJAS: ... | Motivo | Observación")
dvb = wb["BAJAS"].data_validations.dataValidation[0]
chk(dvb.formula1 == '"COBRO,DEVOLUCIÓN,PRÓRROGA,CANJE,REFOLIADO,OTRO"', "BAJAS!U: lista COBRO/DEVOLUCIÓN/PRÓRROGA/CANJE/REFOLIADO/OTRO")
chk(wb.defined_names.get("FechaCorteGlobal") is not None, "nombre oculto FechaCorteGlobal presente")
mov = wb["MOVIMIENTOS"]
enc = [mov.cell(row=5, column=i).value for i in range(1, 16)]
chk(enc == ["Fecha del documento", "Tipo", "N° documento Garantías", "Folio", "Reemplaza a (folio antiguo)", "RUT del correo (opcional)", "Fecha de retiro",
            "Retira: nombre", "Retira: RUT", "Observación", "Estado", "Aviso", "Documento (emisor · deudor · monto)", "Frente a la GLOBAL", "Cerrado en"],
    "MOVIMIENTOS: columnas A:J = lo que se escribe (correo y retiro) · K:O = lo completa la planilla")
chk(len(mov.data_validations.dataValidation) == 3, "MOVIMIENTOS: 3 validaciones (Tipo, Folios, Fechas)")
chk(mov.freeze_panes == "E6", "MOVIMIENTOS: paneles congelados (fecha, tipo, N° y folio siempre visibles)")
chk(mov.protection.sheet, "MOVIMIENTOS protegida (clave tesoreria)")
sx = zx.read("xl/worksheets/sheet8.xml").decode()
stx = zx.read("xl/styles.xml").decode()
xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", stx, re.S).group(1), re.S)
chk('<f ' not in sx and 'fullCalcOnLoad' not in zx.read("xl/workbook.xml").decode(), "MOVIMIENTOS: sin fórmulas en la hoja (los datos del folio los muestra una macro de la hoja)")
estilo_col = {int(a): int(b) for a, b in re.findall(r'<col min="(\d+)" max="\1" width="[^"]+" style="(\d+)"', sx)}
desbloq = lambda i: 'locked="0"' in xfs[i]  # noqa: E731
chk(len(xfs) == 25 and all(desbloq(estilo_col[c]) for c in range(1, 11)) and not any(desbloq(estilo_col[c]) for c in range(11, 16)),
    "MOVIMIENTOS: columnas A:J editables; Estado, Aviso, Documento, Frente a la GLOBAL y Cerrado en (macro) bloqueadas")
chk(all('numFmtId="49"' in xfs[estilo_col[c]] for c in (3, 6, 8, 9, 10)), "MOVIMIENTOS: N° documento, RUT, nombre y observación con formato Texto")
dx = re.search(r'<dxfs count="(\d+)"', stx)
nd = len(re.findall(r"<dxf>", stx))
usados = [int(x) for n in zx.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml", n) for x in re.findall(r'dxfId="(\d+)"', zx.read(n).decode())]
chk(int(dx.group(1)) == nd == 15 and max(usados) < nd, "estilos de formato condicional: %s dxf declarados, ids usados 0..%d" % (nd, max(usados)))
c3 = zx.read("xl/worksheets/sheet3.xml").decode()
tail = c3[c3.rfind("</sheetData>"):]
chk(tail.count("<cfRule") == 5 and "TODAY()+30" in tail and "TODAY()+60" in tail and "TODAY()+90" in tail,
    "CUSTODIA: colores de vencimiento por fecha (<=30 / 31-60 / 61-90 días; vencidas en gris) y fila de ingresos manuales")
chk(tail.index("<autoFilter") < tail.index("<conditionalFormatting") < tail.index("<pageMargins"), "CUSTODIA: formato condicional en el orden correcto del XML")
ini = wb["INICIO"]
chk((ini["H7"].value, ini["E7"].value, ini["Q10"].value) == (20214, 20258, "CUADRA"), "INICIO: CUSTODIA 20.214 · GLOBAL 20.258 · CUADRA (indicadores intactos)")
mer = [str(r) for r in ini.merged_cells.ranges]
chk("H11:R11" in mer and str(ini["H11"].value).startswith("Aquí se registra el día a día"), "INICIO: bloque DÍA A DÍA en H11:R11")
chk("H21:R21" in mer and str(ini["H21"].value).startswith("Aplica a CUSTODIA"), "INICIO: paso 5 CERRAR MES descrito en H21:R21")
chk(ini["B23"].value == "CONSULTAS" and "B23:R23" in mer and ini["B27"].value.startswith("Versión 3.0") and "B27:R27" in mer, "INICIO: filas 21-25 desplazadas a 23-27 (consultas, nota y versión 3.0)")
si1 = zx.read("xl/worksheets/sheet1.xml").decode()
filas = [int(x) for x in re.findall(r'<row r="(\d+)"', si1)]
chk(filas == sorted(set(filas)), "INICIO: filas en orden ascendente y sin repetir (%s)" % filas)
dr1 = zx.read("xl/drawings/drawing1.xml").decode()
anc = re.findall(r"<xdr:from><xdr:col>\d+</xdr:col><xdr:colOff>-?\d+</xdr:colOff><xdr:row>(\d+)</xdr:row>.*?<a:t>([^<]*)</a:t>", dr1, re.S)
filas_b = {t: int(r) for r, t in anc}
chk(filas_b.get("DÍA A DÍA · MOVIMIENTOS") == 10 and filas_b.get("5 · CERRAR MES") == 20 and filas_b.get("1 · CARGAR GLOBAL DEL MES") == 12
    and filas_b.get("HISTORIAL BAJAS") == 23 and filas_b.get("BUSCAR FOLIO") == 23, "INICIO: botones en su fila (día a día 11, pasos 13-21, consultas 24)")
chk(set(macros) >= {"IrMovimientos", "CerrarMes", "ResumenMes", "RegistrarMovimientos", "CargarGlobal", "ConsolidarArqueo", "ImprimirPorArquear"}, "macros de botones: día a día, cerrar mes, resumen, revisar y registrar, pasos 1-4 e impresión")
chk("Color de F.Término" in str(wb["CUSTODIA"]["A2"].value), "CUSTODIA: la descripción explica los colores de vencimiento")
print("     INICIO B21:", ini["B21"].value)

print("\nRESULTADO:", "TODO OK" if ok else "HAY FALLAS")
sys.exit(0 if ok else 1)

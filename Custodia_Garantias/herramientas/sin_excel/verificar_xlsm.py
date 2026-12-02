"""Verifica el .xlsm armado sin Excel. Uso: python3 -W ignore -I verificar_xlsm.py original.xlsx modCustodia.bas salida.xlsm"""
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
    if n.endswith((".xml", ".rels", ".vml")) :
        try:
            ET.fromstring(zx.read(n))
        except Exception as e:
            bien = False
            print("     XML mal formado:", n, e)
chk(bien, "todas las partes XML/rels/vml están bien formadas")
ct = zx.read("[Content_Types].xml").decode()
chk('Extension="bin" ContentType="application/vnd.ms-office.vbaProject"' in ct, "tipo de contenido de vbaProject.bin declarado")
chk("sheet.macroEnabled.main+xml" in ct, "libro declarado como habilitado para macros")
chk("vbaProject" in zx.read("xl/_rels/workbook.xml.rels").decode(), "relación del libro con vbaProject.bin")

print("2) Datos y botones intactos")
cambiadas = [n for n in zo.namelist() if zo.read(n) != zx.read(n)]
print("     partes modificadas:", cambiadas)
for hoja in ("sheet1", "sheet2", "sheet3", "sheet4", "sheet6"):
    pass
chk("xl/worksheets/sheet3.xml" not in cambiadas, "CUSTODIA (sheet3) idéntica byte a byte")
chk("xl/worksheets/sheet4.xml" not in cambiadas, "INCIDENCIAS (sheet4) idéntica byte a byte")
chk("xl/worksheets/sheet6.xml" not in cambiadas, "GLOBAL (sheet6) idéntica byte a byte")
chk("xl/worksheets/sheet1.xml" not in cambiadas, "INICIO (sheet1: indicadores y botones) idéntica byte a byte")
chk(all(n.startswith("xl/ctrlProps") is False for n in cambiadas), "los 23 controles (ctrlProps) intactos")
macros = re.findall(r'macro="(\[0\]![A-Za-z]+)"', "".join(zx.read(n).decode() for n in zx.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml", n)))
chk(len(macros) == 23, f"23 botones con macro asignada ({len(macros)} encontrados)")
print("     solo cambian:", sorted(set(cambiadas) - {"[Content_Types].xml", "xl/_rels/workbook.xml.rels", "xl/workbook.xml"}))

print("3) Proyecto VBA (olefile + parser MS-OVBA propio + olevba)")
b = zx.read("xl/vbaProject.bin")
o = olefile.OleFileIO(io.BytesIO(b))
streams = sorted("/".join(e) for e in o.listdir())
print("     flujos:", streams)
d = ovba.decompress(o.openstream("VBA/dir").read())
regs, _, _ = dirparse.parse(d)
mods = [kw for _, n, kw in regs if n == "MODULE"]
print("     módulos en dir:", [m["name"].decode() for m in mods])
chk(len(mods) == 9, "9 módulos declarados (ThisWorkbook + Hoja1..7 + modCustodia)")
fuente = open(bas, "rb").read()
src = ovba.decompress(o.openstream("VBA/modCustodia").read())
chk(src == fuente, "el código de modCustodia guardado es IDÉNTICO al .bas (%d bytes)" % len(src))
tw = ovba.decompress(o.openstream("VBA/ThisWorkbook").read()).decode("cp1252")
chk("Private Sub Workbook_Open()" in tw and "modCustodia.AlAbrir" in tw, "ThisWorkbook contiene Workbook_Open -> modCustodia.AlAbrir")
from oletools.olevba import VBA_Parser  # noqa: E402
vp = VBA_Parser(os.path.basename(xlsm), data=open(xlsm, "rb").read())
nombres = [(m[2], len(m[3])) for m in vp.extract_macros()]
print("     olevba (xlsm completo):", nombres)
chk(vp.detect_vba_macros() and any(n[0].startswith("modCustodia") for n in nombres), "olevba detecta y extrae modCustodia desde el .xlsm")

print("4) Lectura con openpyxl (keep_vba)")
from openpyxl import load_workbook  # noqa: E402
wb = load_workbook(xlsm, keep_vba=True)
chk(wb.sheetnames == ["INICIO", "POR ARQUEAR", "CUSTODIA", "INCIDENCIAS", "BAJAS", "GLOBAL", "HISTORIAL BAJAS"], "7 hojas en su orden")
h = wb["HISTORIAL BAJAS"]
chk([h["R5"].value, h["S5"].value, h["T5"].value, h["U5"].value, h["V5"].value, h["W5"].value] ==
    ["F. Ingreso Custodia", "Período ingreso", "Fecha baja", "Período baja", "Motivo", "Observación"], "HISTORIAL BAJAS R5:W5 = ... | Motivo | Observación")
bj = wb["BAJAS"]
dv = bj.data_validations.dataValidation[0]
chk(dv.formula1 == '"COBRO,DEVOLUCIÓN,REFOLIADO,OTRO"' and "U6:U100000" in str(dv.sqref), "BAJAS!U6:U100000 con lista COBRO/DEVOLUCIÓN/REFOLIADO/OTRO")
chk(wb.defined_names.get("FechaCorteGlobal") is not None, "nombre oculto FechaCorteGlobal presente")
ini = wb["INICIO"]
chk((ini["H7"].value, ini["E7"].value, ini["Q10"].value) == (20214, 20258, "CUADRA"), "INICIO: CUSTODIA 20.214 · GLOBAL 20.258 · CUADRA")
print("     INICIO B25:", ini["B25"].value, "| H19:", str(ini["H19"].value)[:70], "…")

print("\nRESULTADO:", "TODO OK" if ok else "HAY FALLAS")
sys.exit(0 if ok else 1)

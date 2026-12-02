"""Verifica el .xlsm armado sin Excel (v5.0). Uso: python3 -W ignore -I verificar_xlsm.py original.xlsx modCustodia.bas salida.xlsm"""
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
chk(len(macros) == 44, f"44 botones con macro asignada ({len(macros)} encontrados)")
fuente = open(bas, "rb").read().decode("cp1252")
faltan = sorted({m for m in macros if not re.search(r"^Public Sub %s\(\)" % m, fuente, re.M)})
chk(not faltan, "cada macro de botón existe como 'Public Sub' en el módulo %s" % (faltan or ""))
vml = "".join(zx.read(n).decode() for n in zx.namelist() if n.endswith(".vml"))
chk(len(re.findall(r"<x:FmlaMacro>", vml)) == 44, "44 botones en los dibujos VML")
dr = "".join(zx.read(n).decode() for n in zx.namelist() if re.match(r"xl/drawings/drawing\d+\.xml", n))
chk(len(re.findall(r'name="Button \d+" hidden="1"', dr)) == 44, "44 botones en los dibujos DrawingML")
ids = re.findall(r'<xdr:cNvPr id="(\d+)" name="Button', dr)
chk(len(ids) == len(set(ids)), "ids de botones únicos en todo el libro")
nct = len(re.findall(r"xl/ctrlProps/ctrlProp\d+\.xml", " ".join(zx.namelist())))
chk(nct == 44, f"44 archivos ctrlProp ({nct})")

print("3) Proyecto VBA (olefile + parser MS-OVBA propio + olevba)")
b = zx.read("xl/vbaProject.bin")
o = olefile.OleFileIO(io.BytesIO(b))
d = ovba.decompress(o.openstream("VBA/dir").read())
regs, _, _ = dirparse.parse(d)
mods = [kw["name"].decode() for _, n, kw in regs if n == "MODULE"]
print("     módulos en dir:", mods)
chk(mods == ["ThisWorkbook"] + ["Hoja%d" % i for i in range(1, 11)] + ["modCustodia"], "12 módulos: ThisWorkbook + Hoja1..10 + modCustodia")
src = ovba.decompress(o.openstream("VBA/modCustodia").read())
chk(src == open(bas, "rb").read(), "el código de modCustodia guardado es IDÉNTICO al .bas (%d bytes)" % len(src))
fuente_bas = open(bas, "rb").read().decode("cp1252")
tr = ovba.decompress(o.openstream("VBA/Hoja8").read()).decode("cp1252")
te = ovba.decompress(o.openstream("VBA/Hoja9").read()).decode("cp1252")
chk("Private Sub Worksheet_Change(ByVal Target As Range)" in tr and "modCustodia.RegistroCambio Target" in tr and re.search(r"^Public Sub RegistroCambio\(", fuente_bas, re.M),
    "hoja REGISTRAR (Hoja8): Worksheet_Change -> modCustodia.RegistroCambio (datos del folio al escribirlo)")
chk("Private Sub Worksheet_Change(ByVal Target As Range)" in te and "modCustodia.EntregaCambio Target" in te and re.search(r"^Public Sub EntregaCambio\(", fuente_bas, re.M),
    "hoja ENTREGAR (Hoja9): Worksheet_Change -> modCustodia.EntregaCambio (busca al escribir)")
chk(".Select" not in re.sub(r"(?m)^\s*'.*$", "", fuente_bas).replace("Foco", "").replace("    If ActiveSheet.Name = ws.Name Then ws.Range(celda).Select", ""),
    "el módulo no usa .Select directo (solo Foco, que no puede fallar)")
tw = ovba.decompress(o.openstream("VBA/ThisWorkbook").read()).decode("cp1252")
chk("Private Sub Workbook_Open()" in tw and "modCustodia.AlAbrir" in tw, "ThisWorkbook contiene Workbook_Open -> modCustodia.AlAbrir")
sheets_cn = re.findall(r'<sheetPr codeName="([^"]+)"', "".join(zx.read("xl/worksheets/sheet%d.xml" % i).decode() for i in range(1, 11)))
chk(sheets_cn == ["Hoja%d" % i for i in range(1, 11)], "codeName de las 10 hojas = Hoja1..Hoja10 (coinciden con los módulos)")
from oletools.olevba import VBA_Parser  # noqa: E402
vp = VBA_Parser(os.path.basename(xlsm), data=open(xlsm, "rb").read())
nombres = [(m[2], len(m[3])) for m in vp.extract_macros()]
chk(vp.detect_vba_macros() and any(n[0].startswith("modCustodia") for n in nombres), "olevba detecta y extrae modCustodia desde el .xlsm")

print("4) Lectura con openpyxl (keep_vba)")
from openpyxl import load_workbook  # noqa: E402
wb = load_workbook(xlsm, keep_vba=True)
chk(wb.sheetnames == ["INICIO", "POR ARQUEAR", "CUSTODIA", "INCIDENCIAS", "BAJAS", "GLOBAL", "HISTORIAL BAJAS", "REGISTRAR", "ENTREGAR", "MOVIMIENTOS"], "10 hojas en su orden (REGISTRAR, ENTREGAR, MOVIMIENTOS al final)")
h = wb["HISTORIAL BAJAS"]
chk([h["V5"].value, h["W5"].value] == ["Motivo", "Observación"], "HISTORIAL BAJAS: ... | Motivo | Observación")
dvb = wb["BAJAS"].data_validations.dataValidation[0]
chk(dvb.formula1 == '"COBRO,DEVOLUCIÓN,PRÓRROGA,CANJE,REFOLIADO,OTRO"', "BAJAS!U: lista COBRO/DEVOLUCIÓN/PRÓRROGA/CANJE/REFOLIADO/OTRO")
chk(wb.defined_names.get("FechaCorteGlobal") is not None, "nombre oculto FechaCorteGlobal presente")
stx = zx.read("xl/styles.xml").decode()
xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", stx, re.S).group(1), re.S)
chk(len(xfs) == 27, "estilos: 27 cellXfs (21 originales + 6 nuevos)")


def editable(sx_txt, ref):
    m = re.search(r'<c r="%s" s="(\d+)"' % ref, sx_txt)
    return bool(m) and 'locked="0"' in xfs[int(m.group(1))]


# --- MOVIMIENTOS (sheet10): bitácora de solo lectura
mov = wb["MOVIMIENTOS"]
sm = zx.read("xl/worksheets/sheet10.xml").decode()
enc = [mov.cell(row=9, column=i).value for i in range(1, 16)]
chk(enc == ["Fecha del documento", "Tipo", "N° documento Garantías", "Folio", "Reemplaza a (folio antiguo)", "RUT del correo (opcional)", "Fecha de retiro",
            "Retira: nombre", "Retira: RUT", "Observación", "Estado", "Aviso", "Documento (emisor · deudor · RUT · monto)", "Frente a la GLOBAL", "Cerrado en"],
    "MOVIMIENTOS: bitácora con encabezado en la fila 9 (A:J = lo registrado · K:O = lo completa la planilla)")
chk([mov.cell(row=5, column=i).value for i in range(1, 11)] == ["Ingresos", "Pendientes de retiro", "Retiradas", "Prórrogas", "Reingresos", "Con error",
                                                                   "GLOBAL: OK", "GLOBAL: por revisar", "GLOBAL: esperados", "Total abiertos"]
    and mov["A4"].value.startswith("ESTE MES") and mov["A7"].value.startswith("Todavía no hay movimientos"), "MOVIMIENTOS: contadores del mes (filas 4 a 7) sobre la bitácora")
chk(mov.freeze_panes == "A10" and mov.protection.sheet and not mov.data_validations.dataValidation, "MOVIMIENTOS: protegida, congelada en la fila 9 y sin validaciones de formulario")
chk('<f ' not in sm, "MOVIMIENTOS: sin fórmulas en la hoja")
col_m = {int(a): int(b2) for a, b2 in re.findall(r'<col min="(\d+)" max="\1" width="[^"]+" style="(\d+)"', sm)}
chk(not any('locked="0"' in xfs[col_m[c]] for c in range(1, 16)) and not any(editable(sm, "%s6" % c) for c in "ABCDEFGHIJ"),
    "MOVIMIENTOS: toda la hoja es de solo lectura (nada editable)")

# --- REGISTRAR (sheet8)
rg = wb["REGISTRAR"]
sr = zx.read("xl/worksheets/sheet8.xml").decode()
chk(rg["A5"].value == "Tipo de correo" and rg["C5"].value.startswith("N° del documento") and rg["E5"].value == "Fecha del correo"
    and [rg.cell(row=9, column=i).value for i in range(1, 11)] == ["Folio", "Reemplaza a (solo prórroga)", "Observación", "Emisor", "Deudor", "RUT", "Monto en pesos", "Estado hoy", "Qué pasará", "Resultado"],
    "REGISTRAR: encabezado (tipo, N°, fecha) y columnas Folio · Reemplaza a · Observación · Emisor · Deudor · RUT · Monto · Estado hoy · Qué pasará · Resultado")
chk(rg.freeze_panes == "A10" and rg.protection.sheet and {"A6:J6", "A7:J7", "A8:J8"} <= {str(r) for r in rg.merged_cells.ranges}, "REGISTRAR: protegida, congelada en la fila 9 y con pista/mensaje a lo ancho")
chk(all(editable(sr, c) for c in ("B5", "D5", "F5", "A10", "B10", "C10", "A209", "B209", "C209")) and not any(editable(sr, c) for c in ("D10", "E10", "F10", "G10", "H10", "I10", "J10", "J209", "A5", "A9")),
    "REGISTRAR: solo se escribe en B5, D5, F5 y en las columnas A:C de la fila 10 a la 209 (D:J las llena la planilla)")
chk(len(rg.data_validations.dataValidation) == 2 and '<f ' not in sr, "REGISTRAR: 2 validaciones (Tipo y fecha) y sin fórmulas")
chk(sr.count("<cfRule") == 5 and 'LEFT($J10,2)="OK"' in sr and 'LEFT($J10,5)="ERROR"' in sr, "REGISTRAR: colores del Resultado (OK verde · AVISO ámbar · ERROR rojo) y campos que no aplican al tipo en gris")

# --- ENTREGAR (sheet9)
et = wb["ENTREGAR"]
se = zx.read("xl/worksheets/sheet9.xml").decode()
chk(et["A5"].value == "RUT, folio o N° de documento" and et["A6"].value == "Retira: nombre" and [et.cell(row=8, column=i).value for i in range(1, 9)] ==
    ["Entregar", "Folio", "Emisor", "Deudor", "RUT", "Monto en pesos", "Documento de Garantías", "Estado"], "ENTREGAR: caja de búsqueda, quién retira y lista de boletas (encabezado fila 8)")
chk(et.freeze_panes == "A9" and et.protection.sheet and {"C5:H5", "G6:H6"} <= {str(r) for r in et.merged_cells.ranges}, "ENTREGAR: protegida, congelada y con mensaje en C5:H5")
chk(all(editable(se, c) for c in ("B5", "B6", "D6", "F6", "A9", "A308")) and not any(editable(se, c) for c in ("B9", "C9", "H9", "A5", "A8", "H308")),
    "ENTREGAR: solo se escribe en la búsqueda (B5), quién retira (B6, D6, F6) y la columna Entregar")
chk(len(et.data_validations.dataValidation) == 2 and '<f ' not in se, "ENTREGAR: 2 validaciones (SÍ/NO y fecha) y sin fórmulas")
dx = re.search(r'<dxfs count="(\d+)"', stx)
nd = len(re.findall(r"<dxf>", stx))
usados = [int(x) for n in zx.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml", n) for x in re.findall(r'dxfId="(\d+)"', zx.read(n).decode())]
chk(int(dx.group(1)) == nd == 15 and max(usados) < nd, "estilos de formato condicional: %s dxf declarados, ids usados 0..%d" % (nd, max(usados)))
for hoja, color in (("sheet8", "FFFFC000"), ("sheet9", "FFFFC000"), ("sheet10", "FF2F5597")):
    chk('<tabColor rgb="%s"/>' % color in zx.read("xl/worksheets/%s.xml" % hoja).decode(), "%s: color de pestaña %s" % (hoja, color))
c3 = zx.read("xl/worksheets/sheet3.xml").decode()
tail = c3[c3.rfind("</sheetData>"):]
chk(tail.count("<cfRule") == 5 and "TODAY()+30" in tail and "TODAY()+60" in tail and "TODAY()+90" in tail,
    "CUSTODIA: colores de vencimiento por fecha (<=30 / 31-60 / 61-90 días; vencidas en gris) y fila de ingresos manuales")
chk(tail.index("<autoFilter") < tail.index("<conditionalFormatting") < tail.index("<pageMargins"), "CUSTODIA: formato condicional en el orden correcto del XML")
ini = wb["INICIO"]
chk((ini["H7"].value, ini["E7"].value, ini["Q10"].value) == (20214, 20258, "CUADRA"), "INICIO: CUSTODIA 20.214 · GLOBAL 20.258 · CUADRA (indicadores intactos)")
mer = [str(r) for r in ini.merged_cells.ranges]
chk("H11:R11" in mer and str(ini["H11"].value).startswith("Aquí se registra el día a día") and "REGISTRAR cuando llega un correo" in str(ini["H11"].value), "INICIO: bloque DÍA A DÍA en H11:R11")
chk("H21:R21" in mer and str(ini["H21"].value).startswith("Aplica a CUSTODIA"), "INICIO: paso 5 CERRAR MES descrito en H21:R21")
chk(ini["B23"].value == "CONSULTAS" and "B23:R23" in mer and ini["B27"].value.startswith("Versión 5.0") and "B27:R27" in mer, "INICIO: filas 21-25 desplazadas a 23-27 (consultas, nota y versión 5.0)")
si1 = zx.read("xl/worksheets/sheet1.xml").decode()
filas = [int(x) for x in re.findall(r'<row r="(\d+)"', si1)]
chk(filas == sorted(set(filas)), "INICIO: filas en orden ascendente y sin repetir (%s)" % filas)
dr1 = zx.read("xl/drawings/drawing1.xml").decode()
anc = re.findall(r"<xdr:from><xdr:col>\d+</xdr:col><xdr:colOff>-?\d+</xdr:colOff><xdr:row>(\d+)</xdr:row>.*?<a:t>([^<]*)</a:t>", dr1, re.S)
filas_b = {t: int(r) for r, t in anc}
chk(filas_b.get("REGISTRAR (llegó un correo)") == 10 and filas_b.get("ENTREGAR (viene un cliente)") == 10 and filas_b.get("BITÁCORA (ver lo registrado)") == 10
    and filas_b.get("5 · CERRAR MES") == 20 and filas_b.get("1 · CARGAR GLOBAL DEL MES") == 12
    and filas_b.get("HISTORIAL BAJAS") == 23 and filas_b.get("BUSCAR FOLIO") == 23, "INICIO: botones en su fila (día a día 11 con 3 botones, pasos 13-21, consultas 24)")
chk(set(macros) >= {"IrRegistrar", "IrEntregar", "IrMovimientos", "RevisarRegistro", "RegistrarLote", "LimpiarRegistro", "BuscarEntrega", "VerPendientes", "LimpiarEntrega",
                    "RegistrarEntrega", "AnularFila", "ResumenMes", "CerrarMes", "CargarGlobal", "ConsolidarArqueo", "ImprimirPorArquear"},
    "macros de botones: registrar, entregar, bitácora, anular, resumen, cerrar mes, pasos 1-4 e impresión")
chk("Color de F.Término" in str(wb["CUSTODIA"]["A2"].value), "CUSTODIA: la descripción explica los colores de vencimiento")

print("\nRESULTADO:", "TODO OK" if ok else "HAY FALLAS")
sys.exit(0 if ok else 1)

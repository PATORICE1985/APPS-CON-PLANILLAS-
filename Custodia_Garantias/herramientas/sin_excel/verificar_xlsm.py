"""Verifica el .xlsm armado sin Excel (v6.5). Uso: python3 -W ignore -I verificar_xlsm.py original.xlsx modCustodia.bas salida.xlsm [carga_inicial.json]
Con el JSON de la carga inicial también comprueba que las hojas CUSTODIA, PARA DEVOLUCIÓN y HISTORIAL BAJAS cuadran con la GLOBAL."""
import html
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

import carga_inicial as ci  # noqa: E402
import inicio_diseno as di  # noqa: E402
import dirparse  # noqa: E402
import ovba  # noqa: E402

orig, bas, xlsm = sys.argv[1:4]
carga_json = sys.argv[4] if len(sys.argv) > 4 else None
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
cambiadas = [n for n in zo.namelist() if n not in zx.namelist() or zo.read(n) != zx.read(n)]
print("     partes modificadas:", cambiadas)
chk("xl/worksheets/sheet6.xml" not in cambiadas, "GLOBAL idéntica byte a byte")
# --- INCIDENCIAS v6.5: los datos A:U (filas 5 a 49) son idénticos a los del original; se agregan V:Z, el destinatario (G4), el color de X y 4 botones
_cel = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)
_so, _sn = zo.read("xl/worksheets/sheet4.xml").decode(), zx.read("xl/worksheets/sheet4.xml").decode()
_co = dict(((c, int(r)), m.group(0)) for m in _cel.finditer(_so) for c, r in [(m.group(1), m.group(2))])
_cn = dict(((c, int(r)), m.group(0)) for m in _cel.finditer(_sn) for c, r in [(m.group(1), m.group(2))] if c <= "U" and len(c) == 1)
chk(all(_cn.get(k) == v for k, v in _co.items() if k[1] >= 5) and len([k for k in _cn if k[1] >= 5]) == len([k for k in _co if k[1] >= 5]),
    "INCIDENCIAS: las %d celdas A:U (filas 5 a 49: encabezado y 44 incidencias) son idénticas al original" % len([k for k in _co if k[1] >= 5]))
_nf = int(re.search(r'<dimension ref="A1:Z(\d+)"/>', _sn).group(1))
_tx = lambda ref: (lambda m: html.unescape(m.group(1)) if m else None)(re.search(r'<c r="%s"[^>]*t="inlineStr"><is><t[^>]*>(.*?)</t></is></c>' % ref, _sn))  # noqa: E731
chk([_tx("%s5" % c) for c in "VWXYZ"] == ["Fundamento (automático; se puede editar)", "Solicitud a Garantías (propuesta; se puede editar)", "¿Lista para enviar?",
                                           "Enviada a Garantías (fecha)", "Respuesta de Garantías"], "INCIDENCIAS: encabezados V5:Z5 (Fundamento · Solicitud · ¿Lista? · Enviada · Respuesta)")
_stx0 = zx.read("xl/styles.xml").decode()
_xf0 = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", _stx0, re.S).group(1), re.S)


def _bloq(sx_txt, ref):                                   # True = celda bloqueada (protegida)
    m_ = re.search(r'<c r="%s" s="(\d+)"' % ref, sx_txt)
    return m_ is not None and 'locked="0"' not in _xf0[int(m_.group(1))]


chk(all(re.search(r'<c r="%s%d" s="\d+"(?:/>| t="inlineStr">)' % (c, r), _sn) for c in "VWXYZ" for r in range(6, _nf + 1)), "INCIDENCIAS: V:Z con formato en las %d filas de datos" % (_nf - 5))
_xs = [_tx("X%d" % r) for r in range(6, _nf + 1)]
chk(all(x_ is None or x_ == "LISTA" or x_.startswith("FALTA") for x_ in _xs) and all(_tx("W%d" % r) for r in range(6, _nf + 1) if _tx("X%d" % r) == "LISTA"),
    "INCIDENCIAS: si viene armada, cada fila LISTA tiene Solicitud y las demás dicen FALTA (%d LISTA · %d FALTA · %d sin armar)" % (_xs.count("LISTA"), sum(1 for x_ in _xs if x_ and x_.startswith("FALTA")), _xs.count(None)))
chk(all(not _bloq(_sn, "%s%d" % (c, r)) for c in "VWYZ" for r in range(6, _nf + 1)) and all(_bloq(_sn, "X%d" % r) for r in range(6, _nf + 1)),
    "INCIDENCIAS: V, W, Y y Z se pueden escribir (hoja protegida); X (resultado de la revisión) queda bloqueada")
chk(_tx("A4") is not None and _tx("A4").startswith("Enviar a") and not _bloq(_sn, "G4") and '<mergeCell ref="G4:K4"/>' in _sn and _bloq(_sn, "A4"),
    "INCIDENCIAS: fila 4 = etiqueta «Enviar a» (A4:F4) y celda editable G4:K4 para el correo de Garantías")
chk('<conditionalFormatting sqref="X6:X100000">' in _sn and 'operator="equal"><formula>"LISTA"</formula>' in _sn and 'LEFT($X6,5)="FALTA"' in _sn,
    "INCIDENCIAS: X en verde si es LISTA y en rojo si comienza con FALTA")
chk('<sheetProtection password="CF57" sheet="1"' in _sn and '<autoFilter ref="A5:Z%d"' % _nf in _sn, "INCIDENCIAS: sigue protegida con la misma clave y el filtro cubre A:Z")
_wpx = []
for mm in re.finditer(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', _sn):
    _wpx += [int(round(float(mm.group(3)) * 7))] * (int(mm.group(2)) - int(mm.group(1)) + 1)
_cum = [sum(_wpx[:i]) for i in range(len(_wpx) + 1)]
_bt = []
for mm in re.finditer(r'macro="\[0\]!(\w+)"><anchor[^>]*><from><xdr:col>(\d+)</xdr:col><xdr:colOff>(\d+)</xdr:colOff>.*?<to><xdr:col>(\d+)</xdr:col><xdr:colOff>(\d+)</xdr:colOff>', _sn):
    _bt.append((mm.group(1), _cum[int(mm.group(2))] + int(mm.group(3)) // 9525, _cum[int(mm.group(4))] + int(mm.group(5)) // 9525))
chk([b_[0] for b_ in _bt] == ["IrInicio", "BuscarFolio", "ArmarFundamentos", "RevisarIncidencias", "PrepararCorreoGarantias", "MarcarEnviadaGarantias"]
    and all(_bt[i][2] <= _bt[i + 1][1] for i in range(len(_bt) - 1)) and all(b_[2] > b_[1] for b_ in _bt),
    "INCIDENCIAS: 6 botones en una sola fila, sin superponerse (%s)" % ", ".join("%s %d-%d px" % b_ for b_ in _bt))
macros = []
for n in zx.namelist():
    if re.match(r"xl/worksheets/sheet\d+\.xml", n):
        macros += re.findall(r'macro="\[0\]!([A-Za-z]+)"', zx.read(n).decode())
NB = 43                                           # controles de formulario (INICIO ya no tiene: v6.1 usa formas con macro; v6.5.4 agrega IMPRIMIR BAJAS)
chk(len(macros) == NB, f"{NB} botones de formulario con macro asignada en las demás hojas ({len(macros)} encontrados)")
fuente = open(bas, "rb").read().decode("cp1252")
faltan = sorted({m for m in macros if not re.search(r"^Public Sub %s\(\)" % m, fuente, re.M)})
chk(not faltan, "cada macro de botón existe como 'Public Sub' en el módulo %s" % (faltan or ""))
vml = "".join(zx.read(n).decode() for n in zx.namelist() if n.endswith(".vml"))
chk(len(re.findall(r"<x:FmlaMacro>", vml)) == NB, f"{NB} botones en los dibujos VML")
dr = "".join(zx.read(n).decode() for n in zx.namelist() if re.match(r"xl/drawings/drawing\d+\.xml", n))
chk(len(re.findall(r'name="Button \d+" hidden="1"', dr)) == NB, f"{NB} botones en los dibujos DrawingML")
ids = re.findall(r'<xdr:cNvPr id="(\d+)" name="Button', dr)
chk(len(ids) == len(set(ids)), "ids de botones únicos en todo el libro")
nct = len(re.findall(r"xl/ctrlProps/ctrlProp\d+\.xml", " ".join(zx.namelist())))
chk(nct == NB, f"{NB} archivos ctrlProp ({nct})")
mal = []
for n in zx.namelist():
    if re.match(r"xl/worksheets/sheet\d+\.xml", n):
        sx_ = zx.read(n).decode()
        rl_ = zx.read("xl/worksheets/_rels/%s.rels" % os.path.basename(n)).decode()
        rid_usados = set(re.findall(r'<control shapeId="\d+" r:id="(rId\d+)"', sx_))
        rid_decl = set(re.findall(r'Id="(rId\d+)"', rl_))
        if not rid_usados <= rid_decl:
            mal.append(n)
        if not rid_usados:                                # hoja sin controles de formulario (INICIO v6.1): no debe quedar VML suelto
            if "legacyDrawing" in sx_ or "vmlDrawing" in rl_:
                mal.append(n + " (VML sobrante)")
            continue
        # cada botón de la hoja debe existir también en su VML y su dibujo (mismo shapeId)
        vm = zx.read("xl/drawings/vmlDrawing%s.vml" % re.search(r"sheet(\d+)", n).group(1)).decode()
        sid = set(re.findall(r'<control shapeId="(\d+)"', sx_))
        if sid != set(re.findall(r'<v:shape id="_x0000_s(\d+)"', vm)):
            mal.append(n + " (VML)")
chk(not mal, "los botones de cada hoja coinciden con sus relaciones y su VML %s" % (mal or ""))

print("3) Proyecto VBA (olefile + parser MS-OVBA propio + olevba)")
b = zx.read("xl/vbaProject.bin")
o = olefile.OleFileIO(io.BytesIO(b))
d = ovba.decompress(o.openstream("VBA/dir").read())
regs, _, _ = dirparse.parse(d)
mods = [kw["name"].decode() for _, n, kw in regs if n == "MODULE"]
print("     módulos en dir:", mods)
chk(mods == ["ThisWorkbook"] + ["Hoja%d" % i for i in range(1, 13)] + ["modCustodia"], "14 módulos: ThisWorkbook + Hoja1..12 + modCustodia")
src = ovba.decompress(o.openstream("VBA/modCustodia").read())
chk(src == open(bas, "rb").read(), "el código de modCustodia guardado es IDÉNTICO al .bas (%d bytes)" % len(src))
fuente_bas = open(bas, "rb").read().decode("cp1252")
t1_ = ovba.decompress(o.openstream("VBA/Hoja1").read()).decode("cp1252")
chk("Worksheet_Change" not in t1_ and "InicioCambio" not in fuente_bas and "EntregarDesdeInicio" not in fuente_bas, "INICIO (Hoja1) ya no tiene evento ni macros de la caja de RUT")
for mod, ev, rut_ in (("Hoja8", "RegistroCambio", "REGISTRAR"), ("Hoja9", "EntregaCambio", "ENTREGAR")):
    t_ = ovba.decompress(o.openstream("VBA/" + mod).read()).decode("cp1252")
    chk("Private Sub Worksheet_Change(ByVal Target As Range)" in t_ and "modCustodia.%s Target" % ev in t_ and re.search(r"^Public Sub %s\(" % ev, fuente_bas, re.M),
        "hoja %s (%s): Worksheet_Change -> modCustodia.%s" % (rut_, mod, ev))
chk(".Select" not in re.sub(r"(?m)^\s*'.*$", "", fuente_bas).replace("Foco", "").replace("    If ActiveSheet.Name = ws.Name Then ws.Range(celda).Select", ""),
    "el módulo no usa .Select directo (solo Foco, que no puede fallar)")
tw = ovba.decompress(o.openstream("VBA/ThisWorkbook").read()).decode("cp1252")
chk("Private Sub Workbook_Open()" in tw and "modCustodia.AlAbrir" in tw, "ThisWorkbook contiene Workbook_Open -> modCustodia.AlAbrir")
sheets_cn = re.findall(r'<sheetPr codeName="([^"]+)"', "".join(zx.read("xl/worksheets/sheet%d.xml" % i).decode() for i in range(1, 13)))
chk(sheets_cn == ["Hoja%d" % i for i in range(1, 13)], "codeName de las 12 hojas = Hoja1..Hoja12 (coinciden con los módulos)")
kvba = dict(re.findall(r'Private Const (K_[A-Z0-9_]+) As String = "([A-Z]+\d+)"', fuente_bas))
chk(kvba == di.DIRECCIONES, "las constantes K_* del módulo (portada) coinciden con las celdas que arma inicio_diseno.py %s" % ({k: (kvba.get(k), v) for k, v in di.DIRECCIONES.items() if kvba.get(k) != v} or ""))
chk('Private Const H_PDEV As String = "PARA DEVOLUCIÓN"' in fuente_bas and 'Private Const H_INF As String = "INFORMES"' in fuente_bas and "K_RUT" not in fuente_bas
    and 'VERSION_MACRO As String = "6.5.6"' in fuente_bas, "el módulo es la v6.5.6 y apunta a las hojas PARA DEVOLUCIÓN e INFORMES")
# --- v6.5 · INCIDENCIAS PARA GARANTÍAS: las constantes del módulo coinciden con el libro y las 4 macros existen
_cv = dict((k, int(v)) for k, v in re.findall(r"Private Const (C_INC_FUND|C_INC_SOLIC|C_INC_LISTA|C_INC_ENVIADA|C_INC_RESP|NC_INC_EXT) As Long = (\d+)", fuente_bas))
chk(_cv == {"C_INC_FUND": 22, "C_INC_SOLIC": 23, "C_INC_LISTA": 24, "C_INC_ENVIADA": 25, "C_INC_RESP": 26, "NC_INC_EXT": 26} and 'Private Const CELDA_PARA As String = "G4"' in fuente_bas,
    "módulo: columnas V..Z (22 a 26) y CELDA_PARA = G4, igual que la hoja INCIDENCIAS armada")
chk(all(re.search(r"^Public Sub %s\(\)" % m_, fuente_bas, re.M) for m_ in ("ArmarFundamentos", "RevisarIncidencias", "PrepararCorreoGarantias", "MarcarEnviadaGarantias"))
    and "If ws.Name = H_INC And nCols < NC_INC_EXT Then nCols = NC_INC_EXT" in fuente_bas and "SendKeys" not in fuente_bas and ".Send" not in re.sub(r"(?m)^\s*'.*$", "", fuente_bas).replace("SendUserFile", ""),
    "módulo: las 4 macros de INCIDENCIAS PARA GARANTÍAS existen, el filtro de INCIDENCIAS cubre A:Z y ninguna macro ENVÍA el correo (solo deja el borrador)")
# --- v6.5.1: el informe a Garantías es por unidades (sin montos), habla de la «Sección Boleta de Garantía» y la SIN DETALLE se trata como «no ha ingresado»
_com = re.sub(r"(?m)^\s*'.*$", "", fuente_bas)
_ini = _com.index("Private Function SolicitudBase"); _fin = _com.index("Public Sub MarcarEnviadaGarantias")
_blq = _com[_ini:_fin]                                            # desde SolicitudBase hasta la macro que arma el correo
_cor = _com.split("Public Sub PrepararCorreoGarantias")[1].split("End Sub")[0]
chk("FmtMiles" not in _cor and "C_MONTO" not in _cor and "Monto" not in _cor and "montoTot" not in _cor and not re.search(r'\$"|"\$', _cor),
    "módulo: el correo a Garantías no suma ni muestra montos (ni en el asunto, ni en las tablas, ni en el Excel adjunto)")
chk("Contabilidad" not in _blq and _blq.count("Sección Boleta de Garantía") >= 4,
    "módulo: los textos del informe dicen «Sección Boleta de Garantía» y no «Contabilidad»")
# --- v6.5.2: en el informe se habla de «documentos en garantía» (hay varias tipologías T en la caja fuerte), no de «boletas»
_sin_sec = _blq.replace("Sección Boleta de Garantía", "")
chk(not re.search(r"[Bb]oleta", _sin_sec) and _blq.count("documento en garantía") + _blq.count("documentos en garantía") >= 6
    and "este documento no fue ubicado" in _blq and "lo mantiene vigente" in _blq,
    "módulo: el informe a Garantías dice «documentos en garantía» (no «boletas») y concuerda en masculino; «Sección Boleta de Garantía» no cambia")
chk("refolia" not in _blq.lower() and "refolia" not in _cor.lower(),
    "módulo: el informe a Garantías no separa ni menciona «posible refoliado» (las «no ha ingresado» van todas juntas)")
chk("sinDet = (clase(r) = 5)" in _com and 'baseT(r) = "NO HA INGRESADO A TESORERIA"' in _com and "completa la columna Incidencia" not in fuente_bas
    and "escribe tú el Fundamento" not in fuente_bas and "Private Const MIN_TEXTO_INC As Long = 15" in fuente_bas and "Private Function TextoVacio(" in fuente_bas,
    "módulo: la SIN DETALLE se informa como «no ha ingresado a Tesorería» (ya no manda a editar la columna R, protegida) y un '.' cuenta como texto vacío")
# --- v6.5.3: el tipo de correo «INGRESO» se ve como «INCORPORACIÓN» (la clave interna sigue siendo INGRESO, así que las filas antiguas se entienden igual)
_m_tc = re.search(r"^Private Function TipoCanon\(.*?^End Function", fuente_bas, re.M | re.S)
_m_td = re.search(r"^Private Function TipoDisplay\(.*?^End Function", fuente_bas, re.M | re.S)
chk(_m_tc and _m_td and 'Case "INGRESO", "INCORPORACION": TipoCanon = "INGRESO"' in _m_tc.group(0) and 'Case "INGRESO": TipoDisplay = "INCORPORACIÓN"' in _m_td.group(0),
    "módulo: TipoCanon entiende INCORPORACIÓN e INGRESO (clave interna INGRESO) y TipoDisplay lo muestra como INCORPORACIÓN")
_m_as = re.search(r"^Private Sub AsegurarTipoIncorporacion\(\).*?^End Sub", fuente_bas, re.M | re.S)
_m_ab = re.search(r"^Public Sub AlAbrir\(\).*?^End Sub", fuente_bas, re.M | re.S)
_tipos_bas = re.search(r'Private Const TIPOS_CORREO As String = "([^"]+)"', fuente_bas)
chk(_m_as and _m_ab and "AsegurarTipoIncorporacion" in _m_ab.group(0) and _tipos_bas and '"' + _tipos_bas.group(1) + '"' == '"INCORPORACIÓN,DEVOLUCIÓN,COBRO,PRÓRROGA,REINGRESO,OTROS"'
    and "Hoja(H_REG)" in _m_as.group(0) and "R_TIPO" in _m_as.group(0) and "Incorporaciones por aplicar" in _m_as.group(0),
    "módulo: AlAbrir actualiza sola la lista de Tipo de REGISTRAR y la tarjeta de MOVIMIENTOS en libros anteriores (TIPOS_CORREO = la lista del libro armado)")
_prompt_dv = re.search(r'\.InputMessage = "([^"]+)"', _m_as.group(0)) if _m_as else None
chk(_prompt_dv and len(_prompt_dv.group(1)) <= 255 and len(_tipos_bas.group(1)) <= 255,
    "módulo: el mensaje de ayuda del tipo cabe en el límite de Excel (255 caracteres), si no Excel «repara» el libro")
# (la rutina AsegurarTipoIncorporacion SÍ nombra «Ingresos por aplicar»: lo compara para reemplazarlo en libros anteriores; se excluye de esta revisión)
_bas_sin_inst = fuente_bas.replace(_m_as.group(0), "") if _m_as else fuente_bas
chk(re.search(r'"Ingresos? (por aplicar|explicados)', _bas_sin_inst) is None and "Tipo (INGRESO /" not in fuente_bas and "INGRESO / DEVOLUCIÓN" not in fuente_bas,
    "módulo: los textos que ve el usuario dicen «incorporación» (no «ingreso») en los tipos de correo")
# --- v6.5.4: IMPRIMIR BAJAS (lista de revisión de las bajas, mismo formato que la lista de arqueo) y su botón en la hoja BAJAS
_ib = re.search(r"^Public Sub ImprimirBajas\(\).*?^End Sub", fuente_bas, re.M | re.S)
chk(_ib and "ClaveOrdenFolio(b(sel(i), C_FOLIO))" in _ib.group(0) and "OrdenarIndices clave, ord, n" in _ib.group(0) and "ReDim datos(1 To n, 1 To 10)" in _ib.group(0)
    and 'cab = Array("Folio", "T", "Docto.", "Emisor", "Deudor garantía", "F. término", "Antecedente en planillas de Garantías"' in _ib.group(0)
    and "Monto" not in _ib.group(0) and "Glosa" not in _ib.group(0) and "SpecialCells(xlCellTypeVisible)" in _ib.group(0) and "BorrarHojaImpresion" in _ib.group(0)
    and "LISTA DE REVISIÓN · BAJAS" in _ib.group(0) and "Revisado por:" in _ib.group(0),
    "módulo: IMPRIMIR BAJAS ordena por folio, respeta los filtros, imprime 10 columnas sin montos y usa la hoja temporal de impresión")
chk(_ib and not re.search(r"wsB\.(Range|Cells)\([^)]*\)\.(Value2|Value|ClearContents|Delete)\s*=?", _ib.group(0).replace("wsB.Range(wsB.Cells(FILA_INI, C_FOLIO), wsB.Cells(u, C_FOLIO)).SpecialCells", "")),
    "módulo: IMPRIMIR BAJAS no escribe ni borra nada en BAJAS (solo lee)")
_ab = re.search(r"^Private Sub AsegurarBotonImprimirBajas\(\).*?^End Sub", fuente_bas, re.M | re.S)
_aa = re.search(r"^Public Sub AlAbrir\(\).*?^End Sub", fuente_bas, re.M | re.S)
chk(_ab and _aa and "AsegurarBotonImprimirBajas" in _aa.group(0) and "Hoja(H_BAJ)" in _ab.group(0) and 'OnAction = "ImprimirBajas"' in _ab.group(0) and "If hay Then Exit Sub" in _ab.group(0),
    "módulo: AlAbrir agrega el botón IMPRIMIR BAJAS en libros anteriores (si ya está, no hace nada)")
_sb = zx.read("xl/worksheets/sheet5.xml").decode()
_wb_ = []
for mm in re.finditer(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', _sb):
    _wb_ += [int(round(float(mm.group(3)) * 7))] * (int(mm.group(2)) - int(mm.group(1)) + 1)
_cb = [sum(_wb_[:i]) for i in range(len(_wb_) + 1)]
_btb = []
for mm in re.finditer(r'macro="\[0\]!(\w+)"><anchor[^>]*><from><xdr:col>(\d+)</xdr:col><xdr:colOff>(\d+)</xdr:colOff>.*?<to><xdr:col>(\d+)</xdr:col><xdr:colOff>(\d+)</xdr:colOff>', _sb):
    _btb.append((mm.group(1), _cb[int(mm.group(2))] + int(mm.group(3)) // 9525, _cb[int(mm.group(4))] + int(mm.group(5)) // 9525))
chk([b_[0] for b_ in _btb] == ["IrInicio", "ProcesarBajas", "BuscarFolio", "ImprimirBajas"] and all(_btb[i][2] <= _btb[i + 1][1] for i in range(len(_btb) - 1)) and all(b_[2] > b_[1] for b_ in _btb),
    "BAJAS: 4 botones en una sola fila, sin superponerse (%s)" % ", ".join("%s %d-%d px" % b_ for b_ in _btb))
# --- v6.5.5: en un libro anterior a la v6.5, las columnas V:Z y los botones de INCIDENCIAS se instalan solos al abrir, con copia de seguridad y comprobación
_ii = re.search(r"^Private Sub InstalarIncidenciasAlAbrir\(\).*?^End Sub", fuente_bas, re.M | re.S)
_aa2 = re.search(r"^Public Sub AlAbrir\(\).*?^End Sub", fuente_bas, re.M | re.S)
_ii_t = _ii.group(0) if _ii else ""
chk(_ii and _aa2 and "InstalarIncidenciasAlAbrir" in _aa2.group(0) and _ii_t.index('Respaldo("antes_instalar_incidencias"') < _ii_t.index("AsegurarColumnasGarantias()")
    and "If Not Respaldo(" in _ii_t and "Txt(antes(r, c)) <> Txt(despues(r, c))" in _ii_t and "las \" & nI & \" incidencias quedaron exactamente iguales" in _ii_t.replace('" & nI & "', '\" & nI & \"'),
    "módulo: AlAbrir instala INCIDENCIAS Garantías solo en libros anteriores: antes guarda copia de seguridad (si falla, no cambia nada) y después compara las incidencias celda por celda")
# --- v6.5.6: el instalador de INCIDENCIAS NO crea formatos condicionales con fórmula (en Excel en español da el error 5, como en la v4.0.1),
#     solo da por instalado el libro si están las columnas Y los 4 botones, y lo que es presentación no detiene la instalación
_ac = re.search(r"^Private Function AsegurarColumnasGarantias\(\).*?^End Function", fuente_bas, re.M | re.S)
_ac_t = _ac.group(0) if _ac else ""
_ci = re.search(r"^Private Function IncidenciasInstaladas\(.*?^End Function", fuente_bas, re.M | re.S)
_ci_t = _ci.group(0) if _ci else ""
chk("FormatConditions" not in re.sub(r"(?m)^\s*'.*$", "", fuente_bas) and "xlExpression" not in re.sub(r"(?m)^\s*'.*$", "", fuente_bas),
    "módulo: ninguna macro crea formatos condicionales con fórmula (dependen del idioma de Excel: error 5 en Excel en español)")
chk(_ci and all(m_ in _ci_t for m_ in ("ArmarFundamentos", "RevisarIncidencias", "PrepararCorreoGarantias", "MarcarEnviadaGarantias", "sh.OnAction"))
    and "IncidenciasInstaladas(ws)" in _ac_t and "IncidenciasInstaladas(ws)" in _ii_t and "IncidenciasInstaladas(Hoja(H_INC))" in fuente_bas,
    "módulo: INCIDENCIAS se da por instalada solo si están los encabezados V5:Z5 Y los 4 botones (una instalación a medias se completa sola)")
chk(_ac_t.index("etapa = \"escribiendo los encabezados V5:Z5\"") < _ac_t.index("etapa = \"escribiendo la fila del destinatario (G4)\"") < _ac_t.index("etapa = \"creando el botón \"")
    < _ac_t.index("FormatoColumnasGarantias ws, nI") < _ac_t.index("AplicarFiltro ws, NC_INC_EXT") and "AnotarAviso" in _ac_t and "TextoAvisosInstal()" in _ii_t,
    "módulo: el instalador hace primero lo esencial (encabezados, G4, botones) y después la presentación, que anota avisos y no detiene la instalación")
_pc = re.search(r"^Private Sub PintarColumnaLista\(.*?^End Sub", fuente_bas, re.M | re.S)
_ar = re.search(r"^Private Sub AplicarRevision\(.*?^End Sub", fuente_bas, re.M | re.S)
chk(_pc and _ar and "RGB(198, 239, 206)" in _pc.group(0) and "RGB(255, 199, 206)" in _pc.group(0) and "PintarColumnaLista wsI, nI" in _ar.group(0)
    and _ar.group(0).index("Value2 = vX") < _ar.group(0).index("PintarColumnaLista wsI, nI"),
    "módulo: REVISAR / ARMAR FUNDAMENTOS pintan la columna X (LISTA verde, FALTA rojo) con formato directo, sin formato condicional por macro")
# --- v6.3 velocidad: las macros del día a día mantienen la pantalla quieta y se restaura SIEMPRE; REGISTRAR solo borra las filas que salen de CUSTODIA
bas_sin_com = re.sub(r"(?m)^\s*'.*$", "", fuente_bas)


def cuerpo(nombre):
    m_ = re.search(r"^(?:Public|Private) (?:Sub|Function) %s\(.*?^End (?:Sub|Function)" % nombre, bas_sin_com, re.M | re.S)
    return m_.group(0) if m_ else ""


ok_env = True
for pub, interno in (("RegistrarLote", "RegistrarLoteInt"), ("RevisarRegistro", "RevisarRegistroInt"), ("RegistrarEntrega", "RegistrarEntregaInt"),
                     ("BuscarEntrega", "ListarEntrega 1"), ("VerPendientes", "ListarEntrega 2")):
    cp = cuerpo(pub)
    ok_env &= bool(cp) and cp.index("ScreenUpdating = False") < cp.index(interno) < cp.rindex("ScreenUpdating = True") and "On Error Resume Next" in cp
chk(ok_env, "REGISTRAR, REVISAR, ENTREGAR y las búsquedas apagan la pantalla al empezar y la encienden SIEMPRE al terminar (envoltorios Public Sub -> Private Sub ...Int)")
ap = cuerpo("AplicarInmediatas")
chk(ap.count("Leer(wsC, NC_CUST)") == 1 and "rapido = (dQC.Count <= MAX_FILAS_BORRAR)" in ap and "BorrarFilasHoja wsC, filas, nF" in ap and "FilaDe(wsC, si, NC_CUST)" in ap
    and re.search(r"Else\s+If nC > 0 Then c = Leer\(wsC, NC_CUST\)", ap) and "MAX_FILAS_BORRAR As Long = 150" in fuente_bas,
    "AplicarInmediatas: sacar pocas boletas borra solo sus filas (no reescribe las ~20.000 de CUSTODIA); la hoja entera solo se lee si salen más de 150")
chk('RespaldoDelDia("antes_registro"' in cuerpo("RegistrarLoteInt") and 'RespaldoDelDia("antes_entrega"' in cuerpo("RegistrarEntregaInt") and "RESPALDO_CADA_REGISTRO As Boolean = False" in fuente_bas
    and all('Respaldo("%s"' % mot in fuente_bas for mot in ("antes_cargar", "antes_consolidar", "antes_bajas", "antes_salidas", "antes_cierre")),
    "respaldo: REGISTRAR y ENTREGAR guardan uno por día de trabajo; CARGAR GLOBAL, CONSOLIDAR, BAJAS y CERRAR MES siguen guardando el suyo cada vez")
# --- v6.4 arqueo: la lista que se imprime sale ordenada por folio, sin Glosa/Ref./Moneda/Monto en pesos; POR ARQUEAR también queda por folio
ip = cuerpo("ImprimirPorArquear")
chk("ClaveOrdenFolio(a(sel(i), C_FOLIO))" in ip and "OrdenarIndices clave, ord, n" in ip and "ri = sel(ord(i))" in ip,
    "IMPRIMIR LISTA ordena SIEMPRE por folio (sea cual sea el orden o el filtro de la hoja)")
chk('cab = Array("Folio", "T", "Docto.", "Emisor", "Deudor garantía", "F. término", "Es", "Alerta", "Resultado" & vbLf & "E / NE", "Observación")' in ip
    and "Monto en pesos" not in ip and "Glosa" not in ip and "Moneda" not in ip and "C_MONTO" not in ip and "ReDim datos(1 To n, 1 To 10)" in ip
    and "datos(i, 2) = a(ri, C_T)" in ip and "Private Const C_T As Long = 2" in fuente_bas
    and 'wsP.Range("A1:J" & n + 1)' in ip and 'wsP.Range("A1:I" & n + 1)' not in ip,
    "la lista impresa trae 10 columnas (Folio, T, Docto., Emisor, Deudor, F. término, Es, Alerta, Resultado, Observación): con la T (tipo de documento del GLOBAL); sin Glosa, Ref., Moneda ni Monto en pesos")
chk("OrdenarMatrizPorFolio arq, nArq, NC_ARQ" in cuerpo("CruzarPorArquear") and "OrdenarMatrizPorFolio rest, nRest, NC_ARQ" in cuerpo("ConsolidarArqueo"),
    "POR ARQUEAR se escribe ordenada por folio al cargar la GLOBAL, al consolidar y al procesar bajas")
oi = cuerpo("OrdenarIndices")
chk("gap < n \\ 3" in oi and "gap = gap * 3 + 1" in oi and "gap = gap \\ 3" in oi and "clave(idx(j - gap)) <= clave(tmp)" in oi
    and 'String$(18, "0")' in cuerpo("ClaveOrdenFolio"), "el ordenador por folio (Shell sort) y su clave numérica de 18 dígitos están completos")
# --- INCIDENCIAS: NO ENCONTRADO sobre una incidencia ya existente la actualiza (no la duplica) y ENCONTRADO la resuelve
ca = cuerpo("ConsolidarArqueo")
chk('inc(idx, C_INC_ESTADO) = "VIGENTE"' in ca and 'inc(idx, C_INC_ESTADO) = "RESUELTA"' in ca and "newI(nNewI, C_INC_ESTADO)" in ca
    and re.search(r'Case "NO ENCONTRADO"\s+If dInc\.Exists\(k\) Then.*?Else.*?nNewI = nNewI \+ 1', ca, re.S) is not None,
    "CONSOLIDAR: NO ENCONTRADO sobre una incidencia existente la actualiza (sin duplicar); solo crea una nueva si el folio no estaba; ENCONTRADO la deja RESUELTA")
ab = cuerpo("AlAbrir")
chk("ScreenUpdating = False" in ab and "ScreenUpdating = True" in ab and "tardaron" in ab, "AlAbrir: protege las hojas con la pantalla quieta y muestra cuánto tardaron las macros de apertura")
from oletools.olevba import VBA_Parser  # noqa: E402
vp = VBA_Parser(os.path.basename(xlsm), data=open(xlsm, "rb").read())
nombres = [(m[2], len(m[3])) for m in vp.extract_macros()]
chk(vp.detect_vba_macros() and any(n[0].startswith("modCustodia") for n in nombres), "olevba detecta y extrae modCustodia desde el .xlsm")

print("4) Lectura con openpyxl (keep_vba)")
from openpyxl import load_workbook  # noqa: E402
wb = load_workbook(xlsm, keep_vba=True)
ORDEN = ["INICIO", "REGISTRAR", "ENTREGAR", "PARA DEVOLUCIÓN", "CUSTODIA", "MOVIMIENTOS", "INFORMES", "POR ARQUEAR", "INCIDENCIAS", "BAJAS", "GLOBAL", "HISTORIAL BAJAS"]
chk(wb.sheetnames == ORDEN, "12 hojas en su orden: lo diario primero (INICIO, REGISTRAR, ENTREGAR, PARA DEVOLUCIÓN, CUSTODIA, MOVIMIENTOS, INFORMES) y el cierre del mes después")
app = zx.read("docProps/app.xml").decode()
chk(re.findall(r"<vt:lpstr>([^<]+)</vt:lpstr>", app)[1:] == ORDEN and "<vt:i4>12</vt:i4>" in app, "docProps/app.xml: 12 hojas en el mismo orden")
wbxml = zx.read("xl/workbook.xml").decode()
dn = re.findall(r'<definedName name="_xlnm\._FilterDatabase" localSheetId="(\d+)" hidden="1">([^<]*)</definedName>', wbxml)
mapa_sheet = dict(re.findall(r'<sheet name="([^"]+)" sheetId="\d+" r:id="(rId\d+)"', wbxml))
rels_wb = zx.read("xl/_rels/workbook.xml.rels").decode()
ruta_de = {nom: "xl/" + re.search(r'Id="%s"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="%s"' % (rid, rid), rels_wb).group(1 if re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels_wb) else 2)
           for nom, rid in mapa_sheet.items()}
bien_f = True
for lid, ref in dn:
    nom = ORDEN[int(lid)]
    sx_ = zx.read(ruta_de[nom]).decode()
    af = re.search(r'<autoFilter ref="([^"]+)"', sx_)
    esperado = ref.split("!")[1].replace("$", "")
    if not af or af.group(1) != esperado or ref.split("!")[0].strip("'") != nom:
        bien_f = False
        print("     filtro inconsistente:", nom, ref, af.group(1) if af else None)
chk(bien_f and len(dn) == 7, "los 7 filtros (CUSTODIA, PARA DEVOLUCIÓN, GLOBAL, HISTORIAL BAJAS, INCIDENCIAS, BAJAS, POR ARQUEAR) coinciden con el autoFiltro de su hoja y con su pestaña")
h = wb["HISTORIAL BAJAS"]
chk([h["T5"].value, h["U5"].value, h["V5"].value, h["W5"].value] == ["Fecha baja", "Período baja", "Motivo", "Observación"], "HISTORIAL BAJAS: ... | Fecha baja | Período baja | Motivo | Observación")
dvb = wb["BAJAS"].data_validations.dataValidation[0]
chk(dvb.formula1 == '"COBRO,DEVOLUCIÓN,PRÓRROGA,CANJE,REFOLIADO,OTRO"', "BAJAS!U: lista COBRO/DEVOLUCIÓN/PRÓRROGA/CANJE/REFOLIADO/OTRO")
chk(wb.defined_names.get("FechaCorteGlobal") is not None, "nombre oculto FechaCorteGlobal presente")
stx = zx.read("xl/styles.xml").decode()
xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", stx, re.S).group(1), re.S)
_, _est = di.construir_estilos(zo.read("xl/styles.xml").decode())
chk(len(xfs) == 30 + len(set(_est.values())) and re.search(r'<cellXfs count="(\d+)"', stx).group(1) == str(len(xfs)), "estilos: %d cellXfs (21 originales + 9 de edición + %d de la portada); el conteo declarado coincide" % (len(xfs), len(set(_est.values()))))
def _cuenta(tag, hijo):
    blk = re.search(r"<%s[^>]*>(.*?)</%s>" % (tag, tag), stx, re.S).group(1)
    return re.search(r'<%s count="(\d+)"' % tag, stx).group(1) == str(len(re.findall(r"<%s[ >/]" % hijo, blk)))
chk(_cuenta("fonts", "font") and _cuenta("fills", "fill") and _cuenta("borders", "border"), "estilos: los conteos declarados de fuentes, rellenos y bordes coinciden con lo que hay")


def editable(sx_txt, ref):
    m = re.search(r'<c r="%s" s="(\d+)"' % ref, sx_txt)
    return bool(m) and 'locked="0"' in xfs[int(m.group(1))]


def hoja_xml(nombre):
    return zx.read(ruta_de[nombre]).decode()


# --- MOVIMIENTOS: bitácora de solo lectura
mov = wb["MOVIMIENTOS"]
sm = hoja_xml("MOVIMIENTOS")
enc = [mov.cell(row=9, column=i).value for i in range(1, 16)]
chk(enc == ["Fecha del documento", "Tipo", "N° documento Garantías", "Folio", "Reemplaza a (folio antiguo)", "RUT del correo (opcional)", "Fecha de retiro",
            "Retira: nombre", "Retira: RUT", "Observación", "Estado", "Aviso", "Documento (emisor · deudor · RUT · monto)", "Frente a la GLOBAL", "Cerrado en"],
    "MOVIMIENTOS: bitácora con encabezado en la fila 9 (A:J = lo registrado · K:O = lo completa la planilla)")
chk([mov.cell(row=5, column=i).value for i in range(1, 11)] == ["Incorporaciones por aplicar", "Reingresos por aplicar", "Prórrogas por aplicar", "Con error", "GLOBAL: OK",
                                                                   "GLOBAL: por revisar", "GLOBAL: esperados", "Total abiertos", "PARA DEVOLUCIÓN (hoy)", "EN CUSTODIA (hoy)"]
    and mov["A4"].value.startswith("ESTE MES") and mov["A7"].value.startswith("Al día"), "MOVIMIENTOS: 10 contadores (fila 5, los que escribe ActualizarLineaMov en la fila 6) y línea de estado")
chk(mov.freeze_panes == "A10" and mov.protection.sheet and not mov.data_validations.dataValidation, "MOVIMIENTOS: protegida, congelada en la fila 9 y sin validaciones de formulario")
chk('<f ' not in sm, "MOVIMIENTOS: sin fórmulas en la hoja")
col_m = {int(a): int(b2) for a, b2 in re.findall(r'<col min="(\d+)" max="\1" width="[^"]+" style="(\d+)"', sm)}
chk(not any('locked="0"' in xfs[col_m[c]] for c in range(1, 16)) and not any(editable(sm, "%s6" % c) for c in "ABCDEFGHIJ"),
    "MOVIMIENTOS: toda la hoja es de solo lectura (nada editable)")
chk('$K10="Para devolución"' in sm and '$K10="Retirada"' in sm and '$K10="ERROR"' in sm, "MOVIMIENTOS: colores del Estado (Para devolución ámbar · Retirada verde · ERROR rojo)")

# --- REGISTRAR
rg = wb["REGISTRAR"]
sr = hoja_xml("REGISTRAR")
chk(rg["A5"].value == "Tipo de correo" and rg["C5"].value.startswith("N° del documento") and rg["E5"].value == "Fecha del correo"
    and [rg.cell(row=9, column=i).value for i in range(1, 11)] == ["Folio", "Reemplaza a (solo prórroga)", "Observación", "Emisor", "Deudor", "RUT", "Monto en pesos", "Estado hoy", "Qué pasará", "Resultado"],
    "REGISTRAR: encabezado (tipo, N°, fecha) y columnas Folio · Reemplaza a · Observación · Emisor · Deudor · RUT · Monto · Estado hoy · Qué pasará · Resultado")
chk(rg.freeze_panes == "A10" and rg.protection.sheet and {"A6:J6", "A7:J7", "A8:J8"} <= {str(r) for r in rg.merged_cells.ranges}, "REGISTRAR: protegida, congelada en la fila 9 y con pista/mensaje a lo ancho")
chk(all(editable(sr, c) for c in ("B5", "D5", "F5", "A10", "B10", "C10", "A209", "B209", "C209")) and not any(editable(sr, c) for c in ("D10", "E10", "F10", "G10", "H10", "I10", "J10", "J209", "A5", "A9")),
    "REGISTRAR: solo se escribe en B5, D5, F5 y en las columnas A:C de la fila 10 a la 209 (D:J las llena la planilla)")
tipos = [v.formula1 for v in rg.data_validations.dataValidation if v.type == "list"]
chk(len(rg.data_validations.dataValidation) == 2 and tipos == ['"INCORPORACIÓN,DEVOLUCIÓN,COBRO,PRÓRROGA,REINGRESO,OTROS"'] and '<f ' not in sr, "REGISTRAR: 2 validaciones (Tipo con INCORPORACIÓN y OTROS, y fecha) y sin fórmulas")
chk(sr.count("<cfRule") == 5 and 'LEFT($J10,2)="OK"' in sr and 'LEFT($J10,5)="ERROR"' in sr, "REGISTRAR: colores del Resultado y campos que no aplican al tipo en gris")

# --- ENTREGAR
et = wb["ENTREGAR"]
se = hoja_xml("ENTREGAR")
chk(et["A5"].value.startswith("RUT del deudor") and et["A6"].value == "Retira: nombre" and et["G6"].value == "En calidad de" and [et.cell(row=8, column=i).value for i in range(1, 9)] ==
    ["Entregar (SÍ / NO)", "Folio", "Emisor", "Deudor", "RUT", "Monto en pesos", "N° de devolución · tipo · fecha del correo", "Estado"],
    "ENTREGAR: búsqueda por RUT, quién retira (nombre, RUT, fecha, en calidad de) y lista de boletas (encabezado fila 8)")
chk(et.freeze_panes == "A9" and et.protection.sheet and {str(r) for r in et.merged_cells.ranges} == {"C5:H5"}, "ENTREGAR: protegida, congelada, mensaje en C5:H5 y ninguna celda de entrada tapada por una combinación")
chk(all(editable(se, c) for c in ("B5", "B6", "D6", "F6", "H6", "A9", "A308")) and not any(editable(se, c) for c in ("B9", "C9", "H9", "A5", "A8", "H308", "G6")),
    "ENTREGAR: solo se escribe en la búsqueda (B5), quién retira (B6, D6, F6, H6) y la columna Entregar")
lv = {str(v.sqref): v.formula1 for v in et.data_validations.dataValidation}
chk(len(et.data_validations.dataValidation) == 3 and lv.get("H6") == '"Titular,Representante legal,Apoderado,Otro"' and '<f ' not in se,
    "ENTREGAR: 3 validaciones (SÍ/NO, fecha y «en calidad de») y sin fórmulas")

# --- PARA DEVOLUCIÓN
pd = wb["PARA DEVOLUCIÓN"]
sp = hoja_xml("PARA DEVOLUCIÓN")
chk([pd.cell(row=5, column=i).value for i in range(18, 25)] == ["F. Ingreso Custodia", "Período ingreso", "Obs. en custodia", "N° de devolución", "Tipo", "Fecha del correo", "Observación"]
    and pd["L5"].value == "Folio" and pd["Q5"].value == "Monto en pesos", "PARA DEVOLUCIÓN: A:T igual que CUSTODIA + N° de devolución · Tipo · Fecha del correo · Observación (24 columnas)")
chk(pd.freeze_panes == "A6" and pd.protection.sheet and '<f ' not in sp and not any(editable(sp, "%s6" % c) for c in "ABCDEFGHIJKLMNOPQRSTUVWX"),
    "PARA DEVOLUCIÓN: protegida, congelada, sin fórmulas y de solo lectura (cambia con REGISTRAR y ENTREGAR)")

# --- INFORMES
inf = wb["INFORMES"]
si_ = hoja_xml("INFORMES")
secs = [inf.cell(row=r, column=1).value for r in (5, 15, 27, 37, 46, 59, 72, 85)]
chk(all(isinstance(x, str) and x[0] in "12345678" for x in secs) and [inf.cell(row=r, column=1).value for r in range(7, 14)] ==
    ["EN CUSTODIA (cajas fuertes)", "PARA DEVOLUCIÓN (archivadores)", "Por ingresar con CERRAR MES", "Incidencias vigentes", "Bajas por confirmar (BAJAS)", "Por arquear (POR ARQUEAR)", "GLOBAL de Contabilidad cargada"],
    "INFORMES: 8 secciones en las filas que escribe ActualizarInformes (7, 17, 29, 39, 48, 61, 74, 87)")
chk(inf.protection.sheet and '<f ' not in si_ and "A2:H2" in {str(r) for r in inf.merged_cells.ranges}, "INFORMES: protegida y sin fórmulas (la llena la macro)")
chk([inf.cell(row=86, column=i).value for i in range(1, 9)] == ["Período", "EN CUSTODIA (boletas)", "EN CUSTODIA (monto)", "PARA DEVOLUCIÓN (boletas)", "Devueltas en el mes",
                                                              "Enviadas a cobro en el mes", "Ingresos del mes", "Incidencias vigentes"], "INFORMES: histórico mensual con las 8 columnas que guarda CerrarMes")

dx = re.search(r'<dxfs count="(\d+)"', stx)
nd = len(re.findall(r"<dxf>", stx))
usados = [int(x) for n in zx.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml", n) for x in re.findall(r'dxfId="(\d+)"', zx.read(n).decode())]
chk(int(dx.group(1)) == nd == 15 and max(usados) < nd, "estilos de formato condicional: %s dxf declarados, ids usados 0..%d" % (nd, max(usados)))
for nom, color in (("REGISTRAR", "FFFFC000"), ("ENTREGAR", "FFFFC000"), ("MOVIMIENTOS", "FF2F5597"), ("PARA DEVOLUCIÓN", "FFED7D31"), ("INFORMES", "FF70AD47")):
    chk('<tabColor rgb="%s"/>' % color in hoja_xml(nom), "%s: color de pestaña %s" % (nom, color))
c3 = hoja_xml("CUSTODIA")
tail = c3[c3.rfind("</sheetData>"):]
chk(tail.count("<cfRule") == 5 and "TODAY()+30" in tail and "TODAY()+60" in tail and "TODAY()+90" in tail,
    "CUSTODIA: colores de vencimiento por fecha (<=30 / 31-60 / 61-90 días; vencidas en gris) y fila de ingresos manuales")
chk(tail.index("<autoFilter") < tail.index("<conditionalFormatting") < tail.index("<pageMargins"), "CUSTODIA: formato condicional en el orden correcto del XML")
# Rangos de formato condicional (con TODAY(), volátil): no más de 40.000 filas en CUSTODIA (hoy ~19.900); antes eran 100.000 y encarecían abrir/filtrar/desplazar
rg_cf = [int(m.split(":")[1].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ")) for m in re.findall(r'<conditionalFormatting sqref="([^"]*)"', tail)]
chk(rg_cf and max(rg_cf) == 40000 and max(rg_cf) >= int(wb["CUSTODIA"].max_row) + 5000, "CUSTODIA: formato condicional acotado a la fila %s (hay %d filas de datos: margen de sobra)" % (max(rg_cf), wb["CUSTODIA"].max_row - 5))
# Límites de Excel para las validaciones de datos: si se pasan, el libro abre «reparado» (se pierden las validaciones de esa hoja) y tarda mucho más
exceso = []
for nom_x in zx.namelist():
    if not re.match(r"xl/worksheets/sheet\d+\.xml$", nom_x):
        continue
    for m_dv in re.finditer(r"<dataValidation ([^>]*)>(.*?)</dataValidation>", zx.read(nom_x).decode(), re.S):
        att = {k: html.unescape(v) for k, v in re.findall(r'(\w+)="([^"]*)"', m_dv.group(1))}
        f1 = html.unescape(re.sub(r"</?formula\d>", "", m_dv.group(2)))
        if len(att.get("prompt", "")) > 255 or len(att.get("error", "")) > 255 or len(att.get("promptTitle", "")) > 32 or len(att.get("errorTitle", "")) > 32 \
                or (att.get("type") == "list" and f1.startswith('"') and len(f1) > 255):
            exceso.append("%s %s (aviso %d, error %d, lista %d)" % (nom_x, att.get("sqref"), len(att.get("prompt", "")), len(att.get("error", "")), len(f1)))
chk(not exceso, "validaciones de datos de las 12 hojas dentro de los límites de Excel (aviso ≤255, error ≤255, títulos ≤32, lista ≤255): sin riesgo de «Registros reparados»" + ("" if not exceso else " ← EXCEDEN: " + "; ".join(exceso)))
for nom in ORDEN:
    sx_ = hoja_xml(nom)
    orden_x = [sx_.find(t) for t in ("<sheetData>", "<sheetProtection", "<autoFilter", "<mergeCells", "<conditionalFormatting", "<dataValidations", "<pageMargins", "<drawing", "<legacyDrawing")]
    pres = [x for x in orden_x if x >= 0]
    if pres != sorted(pres) or "<dataValidations count=\"0\"" in sx_:
        chk(False, "%s: elementos fuera del orden del esquema o dataValidations vacío" % nom)
        break
else:
    chk(True, "las 12 hojas respetan el orden de elementos del esquema (sheetData, protección, filtro, combinadas, formatos, validaciones, márgenes, dibujos) y no tienen validaciones vacías")

# --- INICIO (v6.1)
ini = wb["INICIO"]
mer = [str(r) for r in ini.merged_cells.ranges]
DI = di.DIRECCIONES
chk((ini[DI["K_GLOBAL"]].value, ini[DI["K_INC"]].value, str(ini[DI["K_CUADRA_OK"]].value).strip(" \u2713")) == (20258, 44, "CUADRA"), "INICIO: BASE GLOBAL 20.258 · incidencias 44 · CUADRA")
rot = [str(ini["%s%d" % (c1, di.FILA["tl"])].value) for c1, _ in di.TARJ_COLS]
chk(rot == ["BASE GLOBAL", "EN CUSTODIA", "PARA DEVOLUCIÓN", "SALIDAS REGISTRADAS", "POR ARQUEAR", "INCIDENCIAS VIGENTES", "ALERTAS DE BAJA"],
    "INICIO: 7 tarjetas, con PARA DEVOLUCIÓN y SALIDAS REGISTRADAS junto a EN CUSTODIA (la cuenta se ve completa) %s" % rot)
chk(all("%s%d:%s%d" % (c1, di.FILA[f], c2, di.FILA[f]) in mer for c1, c2 in di.TARJ_COLS for f in ("tl", "tn", "ts")), "INICIO: cada tarjeta es una combinada de 2 columnas (rótulo, cifra y detalle)")
txt_ini = " ".join(str(c.value) for fila in ini.iter_rows() for c in fila if c.value is not None)
chk("viene un cliente" not in txt_ini.lower() and "RUT" not in str(ini["B1"].value or "") and not ini.data_validations.dataValidation,
    "INICIO: sin la barra «¿viene un cliente a retirar?» ni celdas editables")
chk(str(ini["B%d" % di.FILA["bdia"]].value).startswith("DÍA A DÍA") and str(ini["B%d" % di.FILA["barq"]].value).startswith("ARQUEO Y CIERRE DE MES")
    and di.FILA["bdia"] < di.FILA["mov"] < di.FILA["lcons"] < di.FILA["chips"] < di.FILA["barq"] < di.FILA["s1a"], "INICIO: dos zonas separadas: DÍA A DÍA (arriba) y ARQUEO Y CIERRE DE MES (abajo, con sus 5 pasos)")
chk(str(ini[DI["K_PERIODO"]].value) == "Octubre 2026" and str(ini[DI["K_PERIODO_SUB"]].value).startswith("Base inicial"), "INICIO: período de la GLOBAL en la cabecera")
chk(all(str(ini[DI["K_PASO%d" % i]].value).startswith("\u2713  LISTO") for i in range(1, 6)) and str(ini[DI["K_SIG"]].value).startswith("TODO AL DÍA"), "INICIO: pasos en LISTO y «TODO AL DÍA» al partir")
chk(str(ini[DI["K_MOV"]].value).startswith("Al día: nada por aplicar"), "INICIO: línea de la bitácora")
si1 = hoja_xml("INICIO")
filas = [int(x) for x in re.findall(r'<row r="(\d+)"', si1)]
chk(filas == sorted(set(filas)) and len(filas) == len(di.FILAS), "INICIO: %d filas en orden ascendente y sin repetir" % len(filas))
chk("<legacyDrawing" not in si1 and "<controls>" not in si1 and 'objects="1"' in si1 and "<drawing r:id=\"rId1\"/>" in si1, "INICIO: solo dibujo de formas (sin controles de formulario), hoja protegida")
dr1 = zx.read("xl/drawings/drawing1.xml").decode()
macros_f = re.findall(r'<xdr:sp macro="\[0\]!([A-Za-z]+)"', dr1)
chk(sorted(macros_f) == sorted(di.MACROS_BOTONES) and len(macros_f) == 15, "INICIO: 15 botones-forma (3 grandes del día a día · 7 consultas · 5 pasos) con su macro: %s" % sorted(set(di.MACROS_BOTONES) ^ set(macros_f)))
chk(not [m for m in macros_f if not re.search(r"^Public Sub %s\(\)" % m, fuente, re.M)], "INICIO: cada macro de botón existe como 'Public Sub'")
ids_f = re.findall(r'<xdr:cNvPr id="(\d+)"', dr1)
chk(len(ids_f) == len(set(ids_f)) == 15 and "<mc:AlternateContent" not in dr1, "INICIO: formas con id único y sin contenido alternativo")
anc = re.findall(r"<xdr:from><xdr:col>(\d+)</xdr:col><xdr:colOff>(-?\d+)</xdr:colOff><xdr:row>(\d+)</xdr:row><xdr:rowOff>(-?\d+)</xdr:rowOff></xdr:from><xdr:to><xdr:col>(\d+)</xdr:col><xdr:colOff>(-?\d+)</xdr:colOff><xdr:row>(\d+)</xdr:row>", dr1)
chk(len(anc) == 15 and all(0 <= int(c1) <= int(c2) <= len(di.COLS_PX) and int(r2) <= len(di.FILAS) and int(o1) >= 0 and int(ro1) >= 0 for c1, o1, r1, ro1, c2, o2, r2 in anc for ro1 in [ro1]),
    "INICIO: todas las formas caen dentro de la hoja")
# la zona de cada botón: los 3 grandes y las consultas en DÍA A DÍA; los 5 pasos en ARQUEO
fila_de = {m: int(r1) + 1 for m, (c1, o1, r1, ro1, c2, o2, r2) in zip(macros_f, anc)}
chk(all(di.FILA["bdia"] < fila_de[m] < di.FILA["barq"] for m in ("IrRegistrar", "IrEntregar", "IrMovimientos", "IrCustodia", "IrParaDevolucion", "IrHistorial", "IrIncidencias", "IrGlobal", "IrInformes", "BuscarFolio"))
    and all(fila_de[m] > di.FILA["barq"] for m in ("CargarGlobal", "IrPorArquear", "ConsolidarArqueo", "IrBajas", "CerrarMes")), "INICIO: cada botón queda dentro de su zona (día a día / arqueo y cierre)")
chk(set(macros) >= {"RevisarRegistro", "RegistrarLote", "LimpiarRegistro", "BuscarEntrega", "VerPendientes", "LimpiarEntrega", "RegistrarEntrega", "ReimprimirComprobante",
                    "ActualizarInformes", "ImprimirInformes", "AnularFila", "ResumenMes", "ImprimirPorArquear", "ImprimirBajas"},
    "macros de botones de las demás hojas: registrar, entregar (+ comprobante), PARA DEVOLUCIÓN, INFORMES, bitácora e impresión")
chk("Boletas que están HOY" in str(wb["CUSTODIA"]["A2"].value) and "Color de F.Término" in str(wb["CUSTODIA"]["A2"].value), "CUSTODIA: la descripción explica que es lo que hay en las cajas fuertes y los colores de vencimiento")

print("5) Cuadratura de los datos")
textos_o = ci.leer_textos(zo.read("xl/sharedStrings.xml").decode())
textos_x = ci.leer_textos(zx.read("xl/sharedStrings.xml").decode())


def filas_hoja(z, ruta, textos):
    x = z.read(ruta).decode()
    return ci.filas_de(x[x.index("<sheetData>"):], textos)


def folio(v):
    f = v.get("L")
    return ci.txt(f)


cust_o = filas_hoja(zo, "xl/worksheets/sheet3.xml", textos_o)
glob = filas_hoja(zo, "xl/worksheets/sheet6.xml", textos_o)
inc = filas_hoja(zo, "xl/worksheets/sheet4.xml", textos_o)
cust_x = filas_hoja(zx, ruta_de["CUSTODIA"], textos_x)
pdev_x = filas_hoja(zx, ruta_de["PARA DEVOLUCIÓN"], textos_x)
hist_x = filas_hoja(zx, ruta_de["HISTORIAL BAJAS"], textos_x)
F = lambda lst: [folio(v) for v in lst]  # noqa: E731
chk(len(cust_o) == 20214 and len(glob) == 20258 and len(inc) == 44, "original: CUSTODIA 20.214 · GLOBAL 20.258 · INCIDENCIAS 44")
chk(set(F(cust_o)) | set(F(inc)) == set(F(glob)) and len(set(F(cust_o)) & set(F(inc))) == 0, "original: CUSTODIA + INCIDENCIAS = GLOBAL de octubre (folio por folio)")
if carga_json:
    carga = ci.cargar_json(carga_json)
    n_pd, n_hd, n_co = len(carga["pdev"]), len(carga["hist_dev"]), len(carga["cobro"])
    chk(len(cust_x) == 20214 - n_pd - n_hd - n_co and len(pdev_x) == n_pd and len(hist_x) == n_hd + n_co, "carga inicial: CUSTODIA %d · PARA DEVOLUCIÓN %d · HISTORIAL BAJAS %d" % (len(cust_x), len(pdev_x), len(hist_x)))
    sc, sp_, sh = set(F(cust_x)), set(F(pdev_x)), set(F(hist_x))
    chk(len(sc) == len(cust_x) and len(sp_) == len(pdev_x) and len(sh) == len(hist_x) and not (sc & sp_) and not (sc & sh) and not (sp_ & sh), "ningún folio repetido ni en dos hojas a la vez")
    chk(sc | sp_ | sh == set(F(cust_o)), "CUSTODIA + PARA DEVOLUCIÓN + HISTORIAL BAJAS = la CUSTODIA original (nadie se perdió ni apareció)")
    chk(len(sc) + len(sp_) + len(sh) + len(inc) == len(glob), "%d + %d + %d + %d incidencias = %d de la GLOBAL de octubre" % (len(sc), len(sp_), len(sh), len(inc), len(glob)))
    orig_por_folio = {folio(v): v for v in cust_o}
    difieren = [f_ for f_ in sc if orig_por_folio[f_] != next(v for v in cust_x if folio(v) == f_)] if len(sc) < 50 else None
    # comparación completa eficiente: por folio
    mx = {folio(v): v for v in cust_x}
    difieren = [f_ for f_ in sc if mx[f_] != orig_por_folio[f_]]
    chk(not difieren, "CUSTODIA: cada boleta que se queda conserva todos sus datos sin cambios (%d comparadas)" % len(sc))
    px_ = {folio(v): v for v in pdev_x}
    campos_ok = all(all(px_[f_].get(c) == orig_por_folio[f_].get(c) for c in "ABCDEFGHIJKLMNOPQRS") for f_ in sp_)
    chk(campos_ok, "PARA DEVOLUCIÓN: A:S de cada boleta igual a su fila de CUSTODIA")
    chk(all(ci.txt(v.get("U")) != "" and ci.txt(v.get("V")) == "DEVOLUCIÓN" for v in pdev_x) and "802265" in sp_ and ci.txt(px_["802265"].get("U")) == "2416",
        "PARA DEVOLUCIÓN: todas con N° de devolución y tipo DEVOLUCIÓN; el folio 802265 está con N° 2416")
    ruts = [float(v.get("E", 0)) for v in pdev_x]
    chk(ruts == sorted(ruts), "PARA DEVOLUCIÓN: ordenada por RUT del deudor (orden de los archivadores)")
    hx = {folio(v): v for v in hist_x}
    chk(sum(1 for v in hist_x if ci.txt(v.get("V")) == "DEVOLUCIÓN") == n_hd and sum(1 for v in hist_x if ci.txt(v.get("V")) == "COBRO") == n_co
        and all(v.get("T") and ci.txt(v.get("U")) not in ("", "Sin fecha registrada") for v in hist_x if ci.txt(v.get("V")) == "DEVOLUCIÓN")
        and all(ci.txt(v.get("U")) != "" and (v.get("T") or ci.txt(v.get("U")) == "Sin fecha registrada") for v in hist_x),
        "HISTORIAL BAJAS: %d DEVOLUCIÓN (con fecha) y %d COBRO (%d sin fecha en la planilla: queda «Sin fecha registrada», no se inventa)" % (n_hd, n_co, sum(1 for v in hist_x if not v.get("T"))))
    mon = lambda lst: sum(v.get("Q", 0) for v in lst)  # noqa: E731
    chk(abs(mon(cust_o) - (mon(cust_x) + mon(pdev_x) + mon(hist_x))) < 1, "los montos también cuadran: %s original = %s custodia + %s para devolución + %s historial" %
        (ci.miles(mon(cust_o)), ci.miles(mon(cust_x)), ci.miles(mon(pdev_x)), ci.miles(mon(hist_x))))
    chk((ini[DI["K_CUST"]].value, ini[DI["K_PDEV"]].value, ini[DI["K_SAL"]].value, ini[DI["K_CUADRA"]].value) == (len(cust_x), len(pdev_x), len(hist_x),
        "Cuadratura GLOBAL:  20.258  =  %s en CUSTODIA  +  %s para devolución  +  0 por arquear  +  44 incidencias   (+ %d salidas registradas)" % (ci.miles(len(cust_x)), ci.miles(len(pdev_x)), len(hist_x))),
        "INICIO: las tarjetas y la línea de cuadratura muestran las mismas cifras que las hojas")
    chk(ini[DI["K_CUST"]].value + ini[DI["K_PDEV"]].value + ini[DI["K_SAL"]].value + ini[DI["K_ARQ"]].value + ini[DI["K_INC"]].value == ini[DI["K_GLOBAL"]].value,
        "INICIO: las 5 tarjetas suman la BASE GLOBAL: %d + %d + %d + %d + %d = %d" % (ini[DI["K_CUST"]].value, ini[DI["K_PDEV"]].value, ini[DI["K_SAL"]].value, ini[DI["K_ARQ"]].value, ini[DI["K_INC"]].value, ini[DI["K_GLOBAL"]].value))
    chk(ini[DI["K_CUST_SUB"]].value == "$ " + ci.miles(mon(cust_x)), "INICIO: monto EN CUSTODIA = $ %s" % ci.miles(mon(cust_x)))
    n_rut = len({ci.txt(v.get("E")) for v in pdev_x})
    chk(ini[DI["K_PDEV_SUB"]].value == "$ %s · %d RUT" % (ci.miles(mon(pdev_x)), n_rut), "INICIO: PARA DEVOLUCIÓN = $ %s · %d RUT (archivadores)" % (ci.miles(mon(pdev_x)), n_rut))
    chk(inf["D8"].value == "%d RUT distintos" % n_rut, "INFORMES: «%d RUT distintos» coincide con INICIO (se agrupa por RUT)" % n_rut)
    # INFORMES horneado = recalculado
    cif = ci.cifras_informe(cust_x, pdev_x, hist_x, 46326, ci.nombre_mes_hoy(), 44, 20258, "Octubre 2026", "")
    ok_inf = (inf["B7"].value == cif["nC"] and inf["C7"].value == cif["mC"] and inf["B8"].value == cif["nP"] and inf["C8"].value == cif["mP"] and inf["B10"].value == 44 and inf["B13"].value == 20258
              and inf["B25"].value == cif["nC"] and sum(inf.cell(row=r, column=2).value for r in range(29, 36)) == cif["nC"] and sum(inf.cell(row=r, column=2).value for r in range(17, 25)) == cif["nC"]
              and [inf.cell(row=39 + i, column=3).value for i in range(6)] == [m[1] for m in cif["mot"]] and cif["prod_otros"] == 0)
    chk(ok_inf, "INFORMES: cifras iniciales = recalculadas desde las hojas (custodia, para devolución, productos, vencimientos y salidas históricas)")
    top = [inf.cell(row=74 + i, column=2).value for i in range(10)]
    chk(top == sorted(top, reverse=True) and top[0] == max(x[1] for x in cif["rut"]), "INFORMES: los 10 RUT con más boletas PARA DEVOLUCIÓN ordenados de mayor a menor")

print("\nRESULTADO:", "TODO OK" if ok else "HAY FALLAS")
sys.exit(0 if ok else 1)

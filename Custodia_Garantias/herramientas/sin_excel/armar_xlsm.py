"""Arma CONTROL_CUSTODIA_GARANTIAS.xlsm SIN Excel (versión 5.0).

Toma la planilla original (.xlsx) y le agrega: el proyecto VBA (construido según MS-OVBA a partir de un modelo real
creado por Excel), la hoja MOVIMIENTOS (bitácora del día a día), los botones nuevos (IMPRIMIR LISTA, DÍA A DÍA, 5 · CERRAR MES y los
de la bitácora), el bloque «día a día» y el paso 5 en INICIO, los colores de vencimiento en CUSTODIA, el motivo PRÓRROGA y los demás cambios aprobados.
El original NO se modifica. Uso:
    python3 -I armar_xlsm.py original.xlsx modCustodia.bas modelo_vbaProject.bin salida.xlsm
"""
import os
import re
import struct
import sys
import uuid
import zipfile
from xml.etree import ElementTree as ET

QUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, QUI)
sys.path.insert(0, os.path.join(QUI, "..", "pipt", "lib"))
import olefile  # noqa: E402

import cfb  # noqa: E402
import dirparse  # noqa: E402
import ovba  # noqa: E402

VERSION = "5.0"
CORTE_SERIAL = 46326          # 31-10-2026 (base inicial de octubre, según B8 de INICIO)
LISTA_MOTIVOS = '"COBRO,DEVOLUCIÓN,PRÓRROGA,CANJE,REFOLIADO,OTRO"'
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

BASE_WORKBOOK = "0{00020819-0000-0000-C000-000000000046}"
BASE_SHEET = "0{00020820-0000-0000-C000-000000000046}"
THISWB_CODIGO = "Private Sub Workbook_Open()\r\n    modCustodia.AlAbrir\r\nEnd Sub\r\n"
# hoja REGISTRAR: al elegir el tipo muestra su pista y al escribir o pegar folios trae sus datos al instante
EVENTO_REGISTRAR = "Private Sub Worksheet_Change(ByVal Target As Range)\r\n    modCustodia.RegistroCambio Target\r\nEnd Sub\r\n"
# hoja ENTREGAR: al escribir en la caja de búsqueda lista las boletas sin presionar BUSCAR
EVENTO_ENTREGAR = "Private Sub Worksheet_Change(ByVal Target As Range)\r\n    modCustodia.EntregaCambio Target\r\nEnd Sub\r\n"


# ============================================================ utilidades
def attrs_doc(nombre, base):
    return ('Attribute VB_Name = "%s"\r\nAttribute VB_Base = "%s"\r\nAttribute VB_GlobalNameSpace = False\r\n'
            'Attribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n'
            'Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n' % (nombre, base))


def u16(v):
    return struct.pack("<H", v)


def u32(v):
    return struct.pack("<I", v)


def una_vez(s, viejo, nuevo, desc):
    assert s.count(viejo) == 1, f"{desc}: se esperaba 1 coincidencia y hay {s.count(viejo)}"
    return s.replace(viejo, nuevo)


def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def guid():
    return "{%s}" % str(uuid.uuid4()).upper()


def px(ancho_chars):
    return int(round(ancho_chars * 7))


def col_off(widths_px, x):
    """Posición absoluta x (px) -> (índice de columna, desplazamiento en px)."""
    acc = 0
    for i, w in enumerate(widths_px):
        if x < acc + w:
            return i, x - acc
        acc += w
    return len(widths_px) - 1, widths_px[-1] - 1


# ============================================================ botones (Form Controls)
PLANTILLA_DRAWING = (
    '<mc:AlternateContent xmlns:mc="%s"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">'
    '<xdr:twoCellAnchor><xdr:from><xdr:col>@C1@</xdr:col><xdr:colOff>@O1@</xdr:colOff><xdr:row>@R1@</xdr:row><xdr:rowOff>@RO1@</xdr:rowOff></xdr:from>'
    '<xdr:to><xdr:col>@C2@</xdr:col><xdr:colOff>@O2@</xdr:colOff><xdr:row>@R2@</xdr:row><xdr:rowOff>@RO2@</xdr:rowOff></xdr:to>'
    '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="@ID@" name="@NAME@" hidden="1"><a:extLst>'
    '<a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt spid="_x0000_s@ID@"/></a:ext>'
    '<a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="@GUID@"/></a:ext>'
    '</a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="9525"><a:miter lim="800000"/><a:headEnd/><a:tailEnd/></a:ln></xdr:spPr>'
    '<xdr:txBody><a:bodyPr vertOverflow="clip" wrap="square" lIns="27432" tIns="27432" rIns="27432" bIns="27432" anchor="ctr" upright="1"/><a:lstStyle/>'
    '<a:p><a:pPr algn="ctr" rtl="0"><a:defRPr sz="1000"/></a:pPr><a:r><a:rPr lang="es-CL" sz="1100" b="0" i="0" u="none" strike="noStrike" baseline="0">'
    '<a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Calibri"/><a:ea typeface="Calibri"/><a:cs typeface="Calibri"/></a:rPr>'
    '<a:t>@TEXT@</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData fPrintsWithSheet="0"/></xdr:twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent>'
) % NS_MC

PLANTILLA_VML = (
    "<v:shape id=\"_x0000_s@ID@\" type=\"#_x0000_t201\" style='position:absolute;\n"
    "  margin-left:@ML@pt;margin-top:@MT@pt;width:@W@pt;height:@H@pt;z-index:@Z@;\n"
    "  mso-wrap-style:tight' o:button=\"t\" fillcolor=\"buttonFace [67]\" strokecolor=\"windowText [64]\"\n"
    "  o:insetmode=\"auto\">\n"
    "  <v:fill color2=\"buttonFace [67]\" o:detectmouseclick=\"t\"/>\n"
    "  <o:lock v:ext=\"edit\" rotation=\"t\"/>\n"
    "  <v:textbox style='mso-direction-alt:auto' o:singleclick=\"f\">\n"
    "   <div style='text-align:center'><font face=\"Calibri\" size=\"220\"\n"
    "   color=\"#000000\">@TEXT@</font></div>\n"
    "  </v:textbox>\n"
    "  <x:ClientData ObjectType=\"Button\">\n"
    "   <x:Anchor>\n"
    "    @C1@, @O1PX@, @R1@, @RO1PX@, @C2@, @O2PX@, @R2@, @RO2PX@</x:Anchor>\n"
    "   <x:PrintObject>False</x:PrintObject>\n"
    "   <x:AutoFill>False</x:AutoFill>\n"
    "   <x:FmlaMacro>[0]!@MACRO@</x:FmlaMacro>\n"
    "   <x:TextHAlign>Center</x:TextHAlign>\n"
    "   <x:TextVAlign>Center</x:TextVAlign>\n"
    "  </x:ClientData>\n"
    " </v:shape>"
)


class Boton:
    """Un botón de formulario: texto, macro y posición absoluta (px) dentro de una fila de la hoja."""

    def __init__(self, texto, macro, x, ancho, fila, y_top_px, y_bot_px):
        self.texto, self.macro, self.x, self.ancho = texto, macro, x, ancho
        self.fila, self.y1, self.y2 = fila, y_top_px, y_bot_px


def bloques_boton(b, widths_px, shape_id, nombre, rid, z, margin_top_pt):
    """Devuelve (xml_control_sheet, xml_drawing, xml_vml) de un botón."""
    c1, o1 = col_off(widths_px, b.x)
    c2, o2 = col_off(widths_px, b.x + b.ancho)
    emu = lambda p: p * 9525  # noqa: E731
    ctrl = ('<mc:AlternateContent xmlns:mc="%s"><mc:Choice Requires="x14"><control shapeId="%d" r:id="%s" name="%s">'
            '<controlPr defaultSize="0" print="0" autoFill="0" autoPict="0" macro="[0]!%s"><anchor moveWithCells="1" sizeWithCells="1">'
            '<from><xdr:col>%d</xdr:col><xdr:colOff>%d</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>%d</xdr:rowOff></from>'
            '<to><xdr:col>%d</xdr:col><xdr:colOff>%d</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>%d</xdr:rowOff></to>'
            '</anchor></controlPr></control></mc:Choice></mc:AlternateContent>'
            % (NS_MC, shape_id, rid, nombre, b.macro, c1, emu(o1), b.fila, emu(b.y1), c2, emu(o2), b.fila, emu(b.y2)))
    d = (PLANTILLA_DRAWING.replace("@C1@", str(c1)).replace("@O1@", str(emu(o1))).replace("@R1@", str(b.fila)).replace("@RO1@", str(emu(b.y1)))
         .replace("@C2@", str(c2)).replace("@O2@", str(emu(o2))).replace("@R2@", str(b.fila)).replace("@RO2@", str(emu(b.y2)))
         .replace("@ID@", str(shape_id)).replace("@NAME@", nombre).replace("@GUID@", guid()).replace("@TEXT@", esc(b.texto)))
    def pt(v):
        return ("%g" % round(v * 0.75, 2))
    v = (PLANTILLA_VML.replace("@ID@", str(shape_id)).replace("@ML@", pt(b.x)).replace("@MT@", margin_top_pt).replace("@W@", pt(b.ancho))
         .replace("@H@", pt(b.y2 - b.y1)).replace("@Z@", str(z)).replace("@TEXT@", esc(b.texto)).replace("@MACRO@", b.macro)
         .replace("@C1@", str(c1)).replace("@O1PX@", str(o1)).replace("@R1@", str(b.fila)).replace("@RO1PX@", str(b.y1))
         .replace("@C2@", str(c2)).replace("@O2PX@", str(o2)).replace("@R2@", str(b.fila)).replace("@RO2PX@", str(b.y2)))
    return ctrl, d, v


# ============================================================ hojas nuevas (INGRESOS y SALIDAS)
ANCHOS_STD = [6.7109375, 5.7109375, 14.7109375, 24.7109375, 11.7109375, 4.7109375, 32.7109375, 11.7109375, 11.7109375,
              11.7109375, 48.7109375, 10.7109375, 4.7109375, 11.7109375, 13.7109375, 13.7109375, 16.7109375]
HEAD_STD = ["C.F", "T", "Docto.", "Emisor", "R.U.T.", "DV", "Deudor Garantía", "F.Inicio", "F.Término", "C.Costo", "Glosa",
            "Folio", "Es", "Ref.", "Moneda", "Monto Origen", "Monto en pesos"]
# estilos (cellXfs): 3 normal · 4 fecha · 5 #,##0 · 6 #,##0.00 · 7 amarillo editable · 9 encabezado azul · 10 encabezado dorado
# nuevos: 21 fecha editable · 22 #,##0 editable · 23 #,##0.00 editable · 24 texto editable · 25 salida celeste (texto) · 26 salida celeste (#,##0)
XFS_NUEVOS = (
    '<xf numFmtId="164" fontId="12" fillId="5" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyProtection="1"><protection locked="0"/></xf>'
    '<xf numFmtId="3" fontId="12" fillId="5" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyProtection="1"><protection locked="0"/></xf>'
    '<xf numFmtId="4" fontId="12" fillId="5" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyProtection="1"><protection locked="0"/></xf>'
    '<xf numFmtId="49" fontId="12" fillId="5" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyProtection="1"><protection locked="0"/></xf>'
    '<xf numFmtId="0" fontId="12" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1" indent="1"/></xf>'
    '<xf numFmtId="3" fontId="12" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" indent="1"/></xf>'
)
CABECERA_HOJA = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac xr xr2 xr3" '
    'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
    'xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2" xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" '
    'xr:uid="@UID@">'
)


def celda_txt(ref, estilo, texto):
    return '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, estilo, esc(texto))


def letra(i):  # 1 -> A
    return chr(64 + i)


def xml_hoja(codename, titulo, descripcion, cols, validaciones, controles_xml, ncols, x_split=0, nota4=None, cf_xml="", ocultas=(), filas_extra="", ultima_fila=5):
    """cols: lista de (ancho, estilo_col, encabezado, estilo_encabezado). x_split: columnas congeladas a la izquierda."""
    nota4 = nota4 or {}
    s = CABECERA_HOJA.replace("@UID@", guid())
    s += '<sheetPr codeName="%s"/><dimension ref="A1:%s%d"/>' % (codename, letra(ncols), ultima_fila)
    if x_split:
        pane = ('<pane xSplit="%d" ySplit="5" topLeftCell="%s6" activePane="bottomRight" state="frozen"/>'
                '<selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight"/>' % (x_split, letra(x_split + 1)))
    else:
        pane = '<pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/>'
    s += ('<sheetViews><sheetView showGridLines="0" zoomScale="90" zoomScaleNormal="90" workbookViewId="0">%s</sheetView></sheetViews>'
          '<sheetFormatPr baseColWidth="10" defaultColWidth="9.140625" defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols>' % pane)
    for i, (w, est, _, _) in enumerate(cols, start=1):
        s += '<col min="%d" max="%d" width="%s" style="%d"%s customWidth="1"/>' % (i, i, w, est, ' hidden="1"' if i in ocultas else "")
    s += '</cols><sheetData>'

    # filas 1-4: celdas explícitas sin relleno, para que el color de edición de las columnas no invada el título
    def vacias(fila, desde=2):
        out = ""
        for i in range(desde, ncols + 1):
            ref = "%s%d" % (letra(i), fila)
            if fila == 4 and letra(i) in nota4:
                out += celda_txt(ref, 2, nota4[letra(i)])
            else:
                out += '<c r="%s" s="3"/>' % ref
        return out
    s += '<row r="1" spans="1:%d" ht="23.25" x14ac:dyDescent="0.35">%s%s</row>' % (ncols, celda_txt("A1", 8, titulo), vacias(1))
    s += '<row r="2" spans="1:%d" x14ac:dyDescent="0.25">%s%s</row>' % (ncols, celda_txt("A2", 2, descripcion), vacias(2))
    s += '<row r="3" spans="1:%d" ht="30" customHeight="1" x14ac:dyDescent="0.25">%s</row>' % (ncols, vacias(3, 1))
    s += '<row r="4" spans="1:%d" x14ac:dyDescent="0.25">%s</row>' % (ncols, vacias(4, 1))
    s += '<row r="5" spans="1:%d" ht="32.1" customHeight="1" x14ac:dyDescent="0.25">' % ncols
    for i, (_, _, enc, est_enc) in enumerate(cols, start=1):
        s += celda_txt("%s5" % letra(i), est_enc, enc)
    s += '</row>' + filas_extra + '</sheetData>'
    s += '<sheetProtection password="CF57" sheet="1" objects="1" scenarios="1" formatColumns="0" autoFilter="0"/>'
    s += cf_xml
    s += '<dataValidations count="%d">%s</dataValidations>' % (len(validaciones), "".join(validaciones))
    s += '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
    s += '<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>'
    s += ('<mc:AlternateContent xmlns:mc="%s"><mc:Choice Requires="x14"><controls>%s</controls></mc:Choice></mc:AlternateContent></worksheet>'
          % (NS_MC, controles_xml))
    return s


def dv(tipo, sqref, error_titulo, error, formula1, operador=None, estilo=None, prompt_titulo=None, prompt=None):
    a = 'type="%s" ' % tipo
    if estilo:
        a += 'errorStyle="%s" ' % estilo
    if operador:
        a += 'operator="%s" ' % operador
    a += 'allowBlank="1" showErrorMessage="1" '
    if prompt:
        a += 'showInputMessage="1" promptTitle="%s" prompt="%s" ' % (esc(prompt_titulo), esc(prompt))
    a += 'errorTitle="%s" error="%s" sqref="%s"' % (esc(error_titulo), esc(error), sqref)
    return '<dataValidation %s><formula1>%s</formula1></dataValidation>' % (a, esc(formula1) if tipo == "list" else formula1)


LIMITE_FILAS = 6000


TIPOS_MOV = '"INGRESO,DEVOLUCIÓN,COBRO,PRÓRROGA,REINGRESO,OTRA SALIDA"'
MOV_INI_XML = 10          # primera fila de la bitácora en MOVIMIENTOS (arriba: botones y contadores del mes)
REG_INI, REG_MAX = 10, 209     # REGISTRAR: filas de folios
ENT_INI, ENT_MAX = 9, 308      # ENTREGAR: filas de la lista


def celda(ref, estilo, valor=None):
    if valor is None:
        return '<c r="%s" s="%d"/>' % (ref, estilo)
    if isinstance(valor, (int, float)):
        return '<c r="%s" s="%d"><v>%s</v></c>' % (ref, estilo, valor)
    return celda_txt(ref, estilo, valor)


def fila(n, ht, celdas, ncols):
    """celdas: lista de (columna, estilo, valor). ht: alto en puntos o None."""
    ht_attr = ' ht="%s" customHeight="1"' % ht if ht else ""
    return '<row r="%d" spans="1:%d"%s x14ac:dyDescent="0.25">%s</row>' % (n, ncols, ht_attr, "".join(celda("%s%d" % (c, n), e, v) for c, e, v in celdas))


def xml_libre(codename, cols, filas, merges, pane, cf_xml, validaciones, controles_xml, dimension, tab_color=None):
    """Hoja nueva con filas armadas a mano. cols: lista de (ancho, estilo de columna)."""
    s = CABECERA_HOJA.replace("@UID@", guid())
    if tab_color:
        s += '<sheetPr codeName="%s"><tabColor rgb="%s"/></sheetPr><dimension ref="%s"/>' % (codename, tab_color, dimension)
    else:
        s += '<sheetPr codeName="%s"/><dimension ref="%s"/>' % (codename, dimension)
    s += ('<sheetViews><sheetView showGridLines="0" zoomScale="90" zoomScaleNormal="90" workbookViewId="0">%s</sheetView></sheetViews>'
          '<sheetFormatPr baseColWidth="10" defaultColWidth="9.140625" defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols>' % pane)
    for i, (w, est) in enumerate(cols, start=1):
        s += '<col min="%d" max="%d" width="%s" style="%d" customWidth="1"/>' % (i, i, w, est)
    s += '</cols><sheetData>' + filas + '</sheetData>'
    s += '<sheetProtection password="CF57" sheet="1" objects="1" scenarios="1" formatColumns="0" autoFilter="0"/>'
    if merges:
        s += '<mergeCells count="%d">%s</mergeCells>' % (len(merges), "".join('<mergeCell ref="%s"/>' % m for m in merges))
    s += cf_xml
    if validaciones:
        s += '<dataValidations count="%d">%s</dataValidations>' % (len(validaciones), "".join(validaciones))
    s += '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
    s += '<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>'
    s += ('<mc:AlternateContent xmlns:mc="%s"><mc:Choice Requires="x14"><controls>%s</controls></mc:Choice></mc:AlternateContent></worksheet>'
          % (NS_MC, controles_xml))
    return s


def hoja_movimientos(ctrls):
    """MOVIMIENTOS = bitácora de solo lectura. Arriba: botones, contadores del mes (fila 6) y línea de estado (A7); encabezado en la fila 9, datos desde la 10."""
    n = LIMITE_FILAS
    cols = [(14.7109375, 4), (16.7109375, 3), (12.7109375, 3), (11.7109375, 3), (12.7109375, 3), (16.7109375, 3), (13.7109375, 4), (26.7109375, 3),
            (15.7109375, 3), (30.7109375, 3), (24.7109375, 3), (50.7109375, 3), (54.7109375, 3), (52.7109375, 3), (24.7109375, 3)]
    rotulos = ["Fecha del documento", "Tipo", "N° documento Garantías", "Folio", "Reemplaza a (folio antiguo)", "RUT del correo (opcional)", "Fecha de retiro",
               "Retira: nombre", "Retira: RUT", "Observación"]
    contadores = ["Ingresos", "Pendientes de retiro", "Retiradas", "Prórrogas", "Reingresos", "Con error", "GLOBAL: OK", "GLOBAL: por revisar", "GLOBAL: esperados", "Total abiertos"]
    L = "ABCDEFGHIJKLMNO"
    f = ""
    f += fila(1, "23.25", [("A", 8, "MOVIMIENTOS — BITÁCORA DEL MES (solo lectura)")], 15)
    f += fila(2, None, [("A", 2, "Aquí queda lo que registraste: no se escribe a mano. REGISTRAR y ENTREGAR agregan filas; aquí las ves, anulas una fila abierta y sacas el resumen. CUSTODIA no cambia hasta CERRAR MES.")], 15)
    f += fila(3, "30", [], 15)
    f += fila(4, None, [("A", 9, "ESTE MES — movimientos abiertos")] + [(L[i], 9, None) for i in range(1, 10)], 15)
    f += fila(5, "32.1", [(L[i], 10, r) for i, r in enumerate(contadores)], 15)
    f += fila(6, "26", [(L[i], 16, 0) for i in range(10)], 15)
    f += fila(7, "24", [("A", 15, "Todavía no hay movimientos abiertos: usa REGISTRAR cuando llegue un correo de Garantías, o ENTREGAR cuando un cliente venga a retirar.")] + [(L[i], 15, None) for i in range(1, 10)], 15)
    f += fila(8, None, [("A", 17, "BITÁCORA — lo ya registrado (se llena sola; no se escribe aquí)")] + [(L[i], 17, None) for i in range(1, 15)], 15)
    enc = rotulos + ["Estado", "Aviso", "Documento (emisor · deudor · RUT · monto)", "Frente a la GLOBAL", "Cerrado en"]
    f += fila(9, "32.1", [(L[i], 9, r) for i, r in enumerate(enc)], 15)
    merges = ["A4:J4", "A7:J7", "A8:O8"]
    pane = '<pane ySplit="9" topLeftCell="A10" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A10" sqref="A10"/>'
    ini = MOV_INI_XML
    cf = (
        '<conditionalFormatting sqref="N%d:N%d">'
        '<cfRule type="expression" dxfId="12" priority="1"><formula>LEFT($N%d,2)="OK"</formula></cfRule>'
        '<cfRule type="expression" dxfId="7" priority="2"><formula>LEFT($N%d,7)="REVISAR"</formula></cfRule>'
        '<cfRule type="expression" dxfId="13" priority="3"><formula>LEFT($N%d,8)="ESPERADO"</formula></cfRule></conditionalFormatting>'
        '<conditionalFormatting sqref="K%d:L%d">'
        '<cfRule type="expression" dxfId="7" priority="4"><formula>$K%d="ERROR"</formula></cfRule>'
        '<cfRule type="expression" dxfId="13" priority="5"><formula>$K%d="Pendiente de retiro"</formula></cfRule></conditionalFormatting>'
        '<conditionalFormatting sqref="A%d:J%d M%d:N%d"><cfRule type="expression" dxfId="11" priority="6"><formula>$O%d&lt;&gt;""</formula></cfRule></conditionalFormatting>'
        % (ini, n, ini, ini, ini, ini, n, ini, ini, ini, n, ini, n, ini))
    return xml_libre("Hoja10", cols, f, merges, pane, cf, [], ctrls, "A1:O9", tab_color="FF2F5597")


def hoja_entregar(ctrls):
    """ENTREGAR: viene un cliente a retirar. B5 = RUT / folio / N° de documento; B6, D6, F6 = quién retira; lista desde la fila 9 (columna A = Entregar)."""
    cols = [(24.7109375, 3), (26.7109375, 3), (34.7109375, 3), (40.7109375, 3), (16.7109375, 3), (18.7109375, 3), (36.7109375, 3), (56.7109375, 3)]
    f = ""
    f += fila(1, "23.25", [("A", 8, "ENTREGAR — viene un cliente a retirar sus boletas")], 8)
    f += fila(2, None, [("A", 2, "1) Escribe el RUT de la empresa, un folio o el N° de documento y presiona BUSCAR  2) Anota quién retira (nombre, RUT, fecha)  3) Las pendientes vienen marcadas «SÍ»: presiona REGISTRAR ENTREGA. Solo se entregan las que ya tienen devolución registrada.")], 8)
    f += fila(3, "30", [("A", 3, None)], 8)
    f += fila(4, "8", [("A", 3, None)], 8)
    f += fila(5, "24", [("A", 9, "RUT, folio o N° de documento"), ("B", 24, None), ("C", 15, "Escribe el RUT de la empresa, un folio o el N° de documento y presiona BUSCAR.")] + [(c, 15, None) for c in "DEFGH"], 8)
    f += fila(6, "24", [("A", 9, "Retira: nombre"), ("B", 24, None), ("C", 9, "Retira: RUT"), ("D", 24, None), ("E", 9, "Fecha de retiro"), ("F", 21, None),
                        ("G", 15, "Quien retira se anota una sola vez para todas las boletas marcadas."), ("H", 15, None)], 8)
    f += fila(7, "8", [("A", 3, None)], 8)
    enc = ["Entregar", "Folio", "Emisor", "Deudor", "RUT", "Monto en pesos", "Documento de Garantías", "Estado"]
    f += fila(8, "32.1", [("ABCDEFGH"[i], 9, r) for i, r in enumerate(enc)], 8)
    for r in range(ENT_INI, ENT_MAX + 1):
        f += fila(r, None, [("A", 7, None), ("B", 25, None), ("C", 25, None), ("D", 25, None), ("E", 25, None), ("F", 26, None), ("G", 25, None), ("H", 25, None)], 8)
    pane = '<pane ySplit="8" topLeftCell="A9" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B5" sqref="B5"/>'
    vals = [dv("list", "A%d:A%d" % (ENT_INI, ENT_MAX), "Entregar", "Elige SÍ o NO (o déjalo vacío).", '"SÍ,NO"', prompt_titulo="Entregar", prompt="SÍ = se entrega hoy (solo boletas pendientes de retiro)"),
            dv("date", "F6", "Fecha", "Escribe una fecha válida (dd-mm-aaaa).", "36526", operador="greaterThan")]
    cf = ('<conditionalFormatting sqref="H%d:H%d"><cfRule type="expression" dxfId="13" priority="1"><formula>$H%d="Pendiente de retiro"</formula></cfRule></conditionalFormatting>'
          % (ENT_INI, ENT_MAX, ENT_INI))
    return xml_libre("Hoja9", cols, f, ["C5:H5", "G6:H6"], pane, cf, vals, ctrls, "A1:H%d" % ENT_MAX, tab_color="FFFFC000")


def hoja_registrar(ctrls):
    """REGISTRAR: llegó un correo. B5 = tipo, D5 = N° del documento, F5 = fecha del correo; A6 = pista; A7 = mensaje; folios desde la fila 10 (A folio, B reemplaza a, C observación; D:J lo llena la planilla)."""
    cols = [(18.7109375, 3), (18.7109375, 3), (28.7109375, 3), (28.7109375, 3), (36.7109375, 3), (16.7109375, 3), (16.7109375, 3), (34.7109375, 3), (40.7109375, 3), (60.7109375, 3)]
    f = ""
    f += fila(1, "23.25", [("A", 8, "REGISTRAR — llegó un correo de Garantías")], 10)
    f += fila(2, None, [("A", 2, "1) Elige el tipo, anota el N° y la fecha del correo (una sola vez)  2) Escribe o pega los folios (columna A)  3) REVISAR (ver qué pasará) y REGISTRAR LOS OK. Lo que no se pueda registrar queda en la hoja con el motivo.")], 10)
    f += fila(3, "30", [("A", 3, None)], 10)
    f += fila(4, "8", [("A", 3, None)], 10)
    f += fila(5, "26", [("A", 9, "Tipo de correo"), ("B", 7, None), ("C", 9, "N° del documento (Garantías)"), ("D", 24, None), ("E", 9, "Fecha del correo"), ("F", 21, None)], 10)
    f += fila(6, "26", [("A", 15, "Elige el Tipo de correo, anota N° y fecha, y escribe o pega los folios. Luego REVISAR (ver qué pasará) o directamente REGISTRAR LOS OK.")] + [(c, 15, None) for c in "BCDEFGHIJ"], 10)
    f += fila(7, "26", [("A", 15, "Aquí aparece el resultado de cada acción.")] + [(c, 15, None) for c in "BCDEFGHIJ"], 10)
    f += fila(8, None, [("A", 17, "FOLIOS DEL CORREO — escribe o pega la columna FOLIO desde la fila 10 (los datos aparecen al lado)")] + [(c, 17, None) for c in "BCDEFGHIJ"], 10)
    enc = ["Folio", "Reemplaza a (solo prórroga)", "Observación", "Emisor", "Deudor", "RUT", "Monto en pesos", "Estado hoy", "Qué pasará", "Resultado"]
    f += fila(9, "32.1", [("ABCDEFGHIJ"[i], 9, r) for i, r in enumerate(enc)], 10)
    for r in range(REG_INI, REG_MAX + 1):
        f += fila(r, None, [("A", 7, None), ("B", 7, None), ("C", 24, None), ("D", 25, None), ("E", 25, None), ("F", 25, None), ("G", 26, None), ("H", 25, None), ("I", 25, None), ("J", 25, None)], 10)
    pane = '<pane ySplit="9" topLeftCell="A10" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B5" sqref="B5"/>'
    vals = [dv("list", "B5", "Tipo", "Elige un tipo de la lista: INGRESO, DEVOLUCIÓN, COBRO, PRÓRROGA, REINGRESO u OTRA SALIDA.", TIPOS_MOV, prompt_titulo="Tipo de correo",
               prompt="INGRESO: llega a custodia · DEVOLUCIÓN o COBRO: sale (queda pendiente de retiro) · PRÓRROGA: entra el nuevo y el antiguo queda adjunto · REINGRESO: vuelve a custodia"),
            dv("date", "F5", "Fecha", "Escribe una fecha válida (dd-mm-aaaa).", "36526", operador="greaterThan")]
    cf = ('<conditionalFormatting sqref="J%d:J%d">'
          '<cfRule type="expression" dxfId="12" priority="1"><formula>LEFT($J%d,2)="OK"</formula></cfRule>'
          '<cfRule type="expression" dxfId="7" priority="2"><formula>LEFT($J%d,5)="ERROR"</formula></cfRule>'
          '<cfRule type="expression" dxfId="13" priority="3"><formula>LEFT($J%d,5)="AVISO"</formula></cfRule></conditionalFormatting>' % (REG_INI, REG_MAX, REG_INI, REG_INI, REG_INI))
    # campos que no aplican al tipo elegido se atenúan (gris): «Reemplaza a» solo en prórroga, N° no se usa en cobro, reingreso y otra salida
    def atenuar(rango, formula, prioridad):
        return ('<conditionalFormatting sqref="%s"><cfRule type="expression" dxfId="10" priority="%d"><formula>%s</formula></cfRule></conditionalFormatting>'
                % (rango, prioridad, esc(formula)))
    cf += atenuar("B%d:B%d" % (REG_INI, REG_MAX), 'AND($B$5<>"",$B$5<>"PRÓRROGA")', 4)
    cf += atenuar("D5", 'OR($B$5="COBRO",$B$5="REINGRESO",$B$5="OTRA SALIDA")', 5)
    return xml_libre("Hoja8", cols, f, ["A6:J6", "A7:J7", "A8:J8"], pane, cf, vals, ctrls, "A1:J%d" % REG_MAX, tab_color="FFFFC000")


# CUSTODIA: colores según los días que faltan para el vencimiento (F.Término, columna I) y fila verde para los ingresos de los últimos 45 días
CF_CUSTODIA = (
    '<conditionalFormatting sqref="I6:I100000">'
    '<cfRule type="expression" dxfId="7" priority="1"><formula>AND($I6&gt;=TODAY(),$I6&lt;=TODAY()+30)</formula></cfRule>'
    '<cfRule type="expression" dxfId="8" priority="2"><formula>AND($I6&gt;TODAY()+30,$I6&lt;=TODAY()+60)</formula></cfRule>'
    '<cfRule type="expression" dxfId="9" priority="3"><formula>AND($I6&gt;TODAY()+60,$I6&lt;=TODAY()+90)</formula></cfRule>'
    '<cfRule type="expression" dxfId="10" priority="4"><formula>AND($I6&lt;&gt;"",$I6&lt;TODAY())</formula></cfRule></conditionalFormatting>'
    '<conditionalFormatting sqref="A6:T100000"><cfRule type="expression" dxfId="14" priority="5"><formula>AND(OR(LEFT($T6,7)="INGRESO",LEFT($T6,9)="REINGRESO"),$R6&gt;=TODAY()-45)</formula></cfRule></conditionalFormatting>'
)
DXFS_NUEVOS = (
    '<dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>'   # 7  vence <= 30 d / REVISAR / ERROR
    '<dxf><font><color rgb="FF833C0B"/></font><fill><patternFill><bgColor rgb="FFF8CBAD"/></patternFill></fill></dxf>'       # 8  31-60 d
    '<dxf><font><color rgb="FF7F6000"/></font><fill><patternFill><bgColor rgb="FFFFF2CC"/></patternFill></fill></dxf>'       # 9  61-90 d
    '<dxf><font><color rgb="FF7F7F7F"/></font><fill><patternFill><bgColor rgb="FFEDEDED"/></patternFill></fill></dxf>'       # 10 ya vencida (informativo)
    '<dxf><font><color rgb="FF595959"/></font><fill><patternFill><bgColor rgb="FFF2F2F2"/></patternFill></fill></dxf>'       # 11 fila registrada (libro)
    '<dxf><font><b/><color rgb="FF006100"/></font><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf>'   # 12 OK
    '<dxf><font><color rgb="FF9C5700"/></font><fill><patternFill><bgColor rgb="FFFFEB9C"/></patternFill></fill></dxf>'       # 13 ESPERADO
    '<dxf><fill><patternFill><bgColor rgb="FFE2EFDA"/></patternFill></fill></dxf>'                                           # 14 ingreso manual
)


# ============================================================ proyecto VBA
def construir_vba(modelo_bin, modulos):
    """modulos: lista de (nombre, es_documento, bytes_fuente_cp1252). Devuelve bytes de vbaProject.bin."""
    o = olefile.OleFileIO(modelo_bin)
    d_modelo = ovba.decompress(o.openstream("VBA/dir").read())
    _, _, fin_refs = dirparse.parse(d_modelo)[0:3]
    d = bytearray(d_modelo[:fin_refs])
    d += u16(0x0F) + u32(2) + u16(len(modulos)) + u16(0x13) + u32(2) + u16(40410)
    for i, (nombre, es_doc, _) in enumerate(modulos):
        nb, nu = nombre.encode("ascii"), nombre.encode("utf-16-le")
        d += u16(0x19) + u32(len(nb)) + nb + u16(0x47) + u32(len(nu)) + nu
        d += u16(0x1A) + u32(len(nb)) + nb + u16(0x32) + u32(len(nu)) + nu
        d += u16(0x1C) + u32(0) + u16(0x48) + u32(0)
        d += u16(0x31) + u32(4) + u32(0)
        d += u16(0x1E) + u32(4) + u32(0)
        d += u16(0x2C) + u32(2) + u16(0x2000 + 97 * i)
        d += u16(0x22 if es_doc else 0x21) + u32(0)
        d += u16(0x2B) + u32(0)
    d += u16(0x10) + u32(0)
    dir_stream = ovba.compress(bytes(d))

    pm = o.openstream("PROJECT").read().decode("cp1252")
    bloque = re.search(r'Name="VBAProject".*?\[Workspace\]\r\n', pm, re.S).group(0)
    lineas = ['ID="{8D807122-0657-42C8-BC6F-4B5FD08031C9}"']
    for nombre, es_doc, _ in modulos:
        lineas.append(("Document=%s/&H00000000" if es_doc else "Module=%s") % nombre)
    texto = "\r\n".join(lineas) + "\r\n" + bloque
    for nombre, es_doc, _ in modulos:
        texto += ("%s=0, 0, 0, 0, C\r\n" % nombre) if es_doc else ("%s=110, 145, 994, 721, \r\n" % nombre)
    texto += "\r\n"
    wm = b"".join(n.encode("ascii") + b"\x00" + n.encode("utf-16-le") + b"\x00\x00" for n, _, _ in modulos) + b"\x00\x00"
    vba = {"dir": dir_stream, "_VBA_PROJECT": b"\xcc\x61\xff\xff\x00\x00\x00"}
    for nombre, _, fuente in modulos:
        vba[nombre] = ovba.compress(fuente)
    return cfb.build({"PROJECT": texto.encode("cp1252"), "PROJECTwm": wm, "VBA": vba})


# ============================================================ ensamblado
def main(orig, bas, modelo, salida):
    zin = zipfile.ZipFile(orig)
    P = {i.filename: zin.read(i.filename) for i in zin.infolist()}
    orden = [i.filename for i in zin.infolist()]

    def get(n):
        return P[n].decode("utf8")

    def put(n, txt):
        if n not in P:
            orden.append(n)
        P[n] = txt.encode("utf8") if isinstance(txt, str) else txt

    ct = get("[Content_Types].xml")
    wbx = get("xl/workbook.xml")
    rels = get("xl/_rels/workbook.xml.rels")
    ss = get("xl/sharedStrings.xml")
    st = get("xl/styles.xml")

    # ---------- estilos nuevos (celdas editables con formato fecha / número / texto)
    m = re.search(r'<cellXfs count="(\d+)">', st)
    assert m.group(1) == "21"
    st = st.replace(m.group(0), '<cellXfs count="27">', 1)
    st = una_vez(st, "</cellXfs>", XFS_NUEVOS + "</cellXfs>", "xfs nuevos")
    assert '<dxfs count="7">' in st
    st = st.replace('<dxfs count="7">', '<dxfs count="15">', 1)
    st = una_vez(st, "</dxfs>", DXFS_NUEVOS + "</dxfs>", "dxfs nuevos")
    put("xl/styles.xml", st)

    # ---------- hojas existentes: rutas
    hojas = re.findall(r'<sheet name="([^"]+)" sheetId="\d+" r:id="(rId\d+)"', wbx)
    ruta_hoja = {}
    for nombre, rid in hojas:
        t = re.search(r'<Relationship Id="%s"[^>]*Target="([^"]+)"' % rid, rels) or re.search(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="%s"' % rid, rels)
        ruta_hoja[nombre] = "xl/" + t.group(1)

    def rels_de(ruta):
        base, nom = os.path.split(ruta)
        return "%s/_rels/%s.rels" % (base, nom)

    def objetivos(ruta):
        rl = get(rels_de(ruta))
        return dict((t, d) for _, t, d in re.findall(r'<Relationship Id="(rId\d+)" Type="[^"]*/(drawing|vmlDrawing)" Target="\.\./drawings/([^"]+)"', rl))

    ctrl_n = [24]          # siguiente número de ctrlProp (1..23 ya existen)

    def nueva_ctrlprop(rels_txt, rid, ct_txt):
        n = ctrl_n[0]
        ctrl_n[0] += 1
        nom = "xl/ctrlProps/ctrlProp%d.xml" % n
        put(nom, P["xl/ctrlProps/ctrlProp1.xml"])
        rels_txt = una_vez(rels_txt, "</Relationships>",
                           '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp" Target="../ctrlProps/ctrlProp%d.xml"/></Relationships>' % (rid, n),
                           "rel ctrlProp")
        ct_txt = una_vez(ct_txt, "</Types>", '<Override PartName="/%s" ContentType="application/vnd.ms-excel.controlproperties+xml"/></Types>' % nom, "ct ctrlProp")
        return rels_txt, ct_txt

    def agregar_botones(nombre_hoja, botones, widths_px, id_inicial, rid_inicial, nombre_inicial, z_inicial, margin_top):
        nonlocal ct
        ruta = ruta_hoja[nombre_hoja]
        t = objetivos(ruta)
        sx, dx, vx = get(ruta), get("xl/drawings/" + t["drawing"]), get("xl/drawings/" + t["vmlDrawing"])
        rl = get(rels_de(ruta))
        ctrls = dibujos = vmls = ""
        for i, b in enumerate(botones):
            rid = "rId%d" % (rid_inicial + i)
            c, d, v = bloques_boton(b, widths_px, id_inicial + i, "Button %d" % (nombre_inicial + i), rid, z_inicial + i, margin_top)
            ctrls += c
            dibujos += d
            vmls += v
            rl, ct = nueva_ctrlprop(rl, rid, ct)
        sx = una_vez(sx, "</controls>", ctrls + "</controls>", "controls " + nombre_hoja)
        dx = una_vez(dx, "</xdr:wsDr>", dibujos + "</xdr:wsDr>", "drawing " + nombre_hoja)
        vx = una_vez(vx, "</xml>", vmls + "</xml>", "vml " + nombre_hoja)
        put(ruta, sx)
        put("xl/drawings/" + t["drawing"], dx)
        put("xl/drawings/" + t["vmlDrawing"], vx)
        put(rels_de(ruta), rl)

    # ---------- POR ARQUEAR: botón IMPRIMIR LISTA
    w2 = [px(w) for w in ANCHOS_STD + [40.7109375, 16.7109375, 30.7109375]]
    agregar_botones("POR ARQUEAR", [Boton("IMPRIMIR LISTA", "ImprimirPorArquear", 452, 142, 2, 4, 36)], w2, 2052, 6, 4, 4, "41.25")

    # ---------- INICIO: bloque DÍA A DÍA (fila 11), paso 5 CERRAR MES (fila 21) y desplazamiento de las filas 21..25 en 2 filas
    w1 = [px(w) for w in (2.7109375, 13.28515625, 13.28515625, 2.7109375, 13.28515625, 13.28515625, 2.7109375, 13.28515625, 13.28515625, 2.7109375,
                           13.28515625, 13.28515625, 2.7109375, 13.28515625, 13.28515625, 2.7109375, 13.28515625, 13.28515625)]
    ti = objetivos(ruta_hoja["INICIO"])
    s1 = get(ruta_hoja["INICIO"])
    for viejo_f in (25, 24, 23, 22, 21):                          # de abajo hacia arriba para no pisar filas
        s1 = re.sub(r'<row r="%d"' % viejo_f, '<row r="%d"' % (viejo_f + 2), s1)
        s1 = re.sub(r'(<c r="[A-Z]+)%d"' % viejo_f, r'\g<1>%d"' % (viejo_f + 2), s1)
    s1 = una_vez(s1, '<dimension ref="B2:R25"/>', '<dimension ref="B2:R27"/>', "dim inicio")
    desc11 = ("Aquí se registra el día a día: REGISTRAR cuando llega un correo de Garantías · ENTREGAR cuando un cliente viene a retirar · "
              "BITÁCORA para ver lo registrado. CUSTODIA no cambia hasta CERRAR MES (paso 5).")
    desc21 = ("Aplica a CUSTODIA los movimientos del día a día que ya son firmes (ingresos, retiradas, prórrogas, reingresos), resuelve las incidencias que "
              "llegaron y archiva esas filas. Lo pendiente de retiro o posterior al corte queda abierto para el mes siguiente. Antes se guarda un respaldo.")
    def fila_paso(n, texto):
        return ('<row r="%d" spans="2:18" ht="44.1" customHeight="1" x14ac:dyDescent="0.25">' % n + celda_txt("H%d" % n, 18, texto) +
                "".join('<c r="%s%d" s="18"/>' % (letra(i), n) for i in range(9, 19)) + "</row>")
    def fila_estado(n, texto, estilo=2, ht=None):
        ht_attr = ' ht="%s" customHeight="1"' % ht if ht else ""
        return ('<row r="%d" spans="2:18"%s x14ac:dyDescent="0.25">' % (n, ht_attr) + celda_txt("B%d" % n, estilo, texto) +
                "".join('<c r="%s%d" s="%d"/>' % (letra(i), n, estilo) for i in range(3, 19)) + "</row>")
    txt_est = "Se actualiza solo: aquí verás si este paso está LISTO o PENDIENTE."
    txt_sig = "SIGUIENTE PASO:  se actualiza solo según lo que hagas. Registra los correos en REGISTRAR y, cuando llegue la GLOBAL de Contabilidad, presiona «1 · CARGAR GLOBAL DEL MES»."
    s1 = una_vez(s1, '<row r="10" ', fila_estado(9, txt_sig, 15, "26") + '<row r="10" ', "fila 9")
    s1 = una_vez(s1, '<row r="12" ', fila_paso(11, desc11) + '<row r="12" ', "fila 11")
    s1 = una_vez(s1, '<row r="15" ', fila_estado(14, txt_est) + '<row r="15" ', "fila 14")
    s1 = una_vez(s1, '<row r="17" ', fila_estado(16, txt_est) + '<row r="17" ', "fila 16")
    s1 = una_vez(s1, '<row r="19" ', fila_estado(18, txt_est) + '<row r="19" ', "fila 18")
    s1 = una_vez(s1, '<row r="23" ', fila_estado(20, txt_est) + fila_paso(21, desc21) + fila_estado(22, txt_est) + '<row r="23" ', "fila 21")
    for viejo_m, nuevo_m in (("B21:R21", "B23:R23"), ("B24:R24", "B26:R26"), ("B25:R25", "B27:R27")):
        s1 = una_vez(s1, '<mergeCell ref="%s"/>' % viejo_m, '<mergeCell ref="%s"/>' % nuevo_m, "merge " + viejo_m)
    s1 = una_vez(s1, '<mergeCells count="28">', '<mergeCells count="36"><mergeCell ref="H11:R11"/><mergeCell ref="H21:R21"/>' +
                 "".join('<mergeCell ref="B%d:R%d"/>' % (f, f) for f in (9, 14, 16, 18, 20, 22)), "merges inicio")
    s1 = s1.replace("<xdr:row>21</xdr:row>", "<xdr:row>23</xdr:row>")          # botones de consulta: bajan 2 filas
    put(ruta_hoja["INICIO"], s1)
    dx1 = get("xl/drawings/" + ti["drawing"]).replace("<xdr:row>21</xdr:row>", "<xdr:row>23</xdr:row>")
    put("xl/drawings/" + ti["drawing"], dx1)
    vx1 = get("xl/drawings/" + ti["vmlDrawing"])
    vx1 = re.sub(r"(<x:Anchor>\s*\d+, \d+, )21(, \d+, \d+, \d+, )21(, \d+</x:Anchor>)", r"\g<1>23\g<2>23\g<3>", vx1)
    cont = [0]
    def ajusta(mt):                                                      # solo orientativo: Excel recalcula desde el ancla
        cont[0] += 1
        return "margin-top:%gpt" % round(float(mt.group(1)) + (29.1 if cont[0] <= 4 else 88.2), 2)
    vx1 = re.sub(r"margin-top:([\d.]+)pt", ajusta, vx1, count=9)
    put("xl/drawings/" + ti["vmlDrawing"], vx1)
    agregar_botones("INICIO", [Boton("REGISTRAR (llegó un correo)", "IrRegistrar", 21, 107, 10, 6, 52), Boton("ENTREGAR (viene un cliente)", "IrEntregar", 134, 107, 10, 6, 52),
                               Boton("BITÁCORA (ver lo registrado)", "IrMovimientos", 247, 104, 10, 6, 52)], w1, 1034, 12, 10, 10, "206.25")
    agregar_botones("INICIO", [Boton("5 · CERRAR MES", "CerrarMes", 21, 330, 20, 6, 52)], w1, 1037, 15, 13, 13, "499.35")

    # ---------- hoja nueva MOVIMIENTOS (sheet8)
    def bot(texto, macro, x, ancho, fila_idx, y1, y2, mt="41.25"):
        b = Boton(texto, macro, x, ancho, fila_idx, y1, y2)
        b.mt = mt
        return b

    w_mov = [px(c) for c in (14.7109375, 16.7109375, 12.7109375, 11.7109375, 12.7109375, 16.7109375, 13.7109375, 26.7109375, 15.7109375, 30.7109375, 24.7109375, 50.7109375, 54.7109375, 52.7109375, 24.7109375)]
    w_ent = [px(c) for c in (24.7109375, 26.7109375, 34.7109375, 40.7109375, 16.7109375, 18.7109375, 36.7109375, 56.7109375)]
    w_reg = [px(c) for c in (18.7109375, 18.7109375, 28.7109375, 28.7109375, 36.7109375, 16.7109375, 16.7109375, 34.7109375, 40.7109375, 60.7109375)]
    nuevas = [
        ("REGISTRAR", 8, 101, "Hoja8", w_reg, hoja_registrar,
         [bot("← INICIO", "IrInicio", 4, 110, 2, 4, 36), bot("REVISAR", "RevisarRegistro", 118, 110, 2, 4, 36),
          bot("REGISTRAR LOS OK", "RegistrarLote", 232, 190, 2, 4, 36), bot("LIMPIAR", "LimpiarRegistro", 428, 100, 2, 4, 36),
          bot("VER BITÁCORA", "IrMovimientos", 534, 130, 2, 4, 36)]),
        ("ENTREGAR", 9, 102, "Hoja9", w_ent, hoja_entregar,
         [bot("← INICIO", "IrInicio", 4, 110, 2, 4, 36), bot("BUSCAR", "BuscarEntrega", 118, 100, 2, 4, 36), bot("VER TODAS LAS PENDIENTES", "VerPendientes", 224, 220, 2, 4, 36),
          bot("REGISTRAR ENTREGA", "RegistrarEntrega", 450, 180, 2, 4, 36), bot("LIMPIAR", "LimpiarEntrega", 636, 100, 2, 4, 36)]),
        ("MOVIMIENTOS", 10, 103, "Hoja10", w_mov, hoja_movimientos,
         [bot("← INICIO", "IrInicio", 4, 110, 2, 4, 36), bot("REGISTRAR", "IrRegistrar", 118, 110, 2, 4, 36), bot("ENTREGAR", "IrEntregar", 232, 110, 2, 4, 36),
          bot("BUSCAR FOLIO", "BuscarFolio", 346, 110, 2, 4, 36), bot("ANULAR FILA", "AnularFila", 462, 110, 2, 4, 36), bot("RESUMEN DEL MES", "ResumenMes", 578, 140, 2, 4, 36)]),
    ]
    app = get("docProps/app.xml")
    for nombre, n, rid_wb, code, widths, constructor, botones in nuevas:
        id0 = n * 1024 + 1
        rl = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
              '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing%d.vml"/>'
              '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing%d.xml"/></Relationships>' % (n, n))
        ctrls = dibujos = vmls = ""
        for i, b in enumerate(botones):
            rid = "rId%d" % (3 + i)
            c, d, v = bloques_boton(b, widths, id0 + i, "Button %d" % (i + 1), rid, i + 1, b.mt)
            ctrls += c
            dibujos += d
            vmls += v
            rl, ct = nueva_ctrlprop(rl, rid, ct)
        put("xl/worksheets/sheet%d.xml" % n, constructor(ctrls))
        put("xl/worksheets/_rels/sheet%d.xml.rels" % n, rl)
        put("xl/drawings/drawing%d.xml" % n,
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">%s</xdr:wsDr>' % dibujos)
        cab_vml = re.match(r"(.*?)(?=<v:shape id=)", get("xl/drawings/vmlDrawing2.vml"), re.S).group(1).replace('data="2"', 'data="%d"' % n)
        put("xl/drawings/vmlDrawing%d.vml" % n, cab_vml + vmls + "</xml>")
        ct = una_vez(ct, "</Types>", '<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                     '<Override PartName="/xl/drawings/drawing%d.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>' % (n, n), "ct hoja")
        rels = una_vez(rels, "</Relationships>", '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                       'Target="worksheets/sheet%d.xml"/></Relationships>' % (rid_wb, n), "rels hoja")
        wbx = una_vez(wbx, "</sheets>", '<sheet name="%s" sheetId="%d" r:id="rId%d"/></sheets>' % (nombre, n, rid_wb), "sheets")
        ruta_hoja[nombre] = "xl/worksheets/sheet%d.xml" % n
        app = una_vez(app, "</vt:vector></TitlesOfParts>", "<vt:lpstr>%s</vt:lpstr></vt:vector></TitlesOfParts>" % nombre, "app titles")
    app = una_vez(app, "<vt:i4>7</vt:i4>", "<vt:i4>10</vt:i4>", "app count")
    app = una_vez(app, '<vt:vector size="7" baseType="lpstr">', '<vt:vector size="10" baseType="lpstr">', "app size")
    put("docProps/app.xml", app)

    # ---------- libro: nombre oculto de la fecha de corte; filtro de HISTORIAL (A5:W6)
    wbx = una_vez(wbx, "'HISTORIAL BAJAS'!$A$5:$V$6", "'HISTORIAL BAJAS'!$A$5:$W$6", "filtro hist")
    wbx = una_vez(wbx, "</definedNames>", '<definedName name="FechaCorteGlobal" hidden="1">%d</definedName></definedNames>' % CORTE_SERIAL, "nombre corte")

    # ---------- textos compartidos
    m = re.search(r'<sst [^>]*count="(\d+)" uniqueCount="(\d+)"', ss)
    cnt, uniq = int(m.group(1)), int(m.group(2))
    nuevo_idx = uniq
    ss = ss.replace(m.group(0), m.group(0).replace('count="%d"' % cnt, 'count="%d"' % (cnt + 1)).replace('uniqueCount="%d"' % uniq, 'uniqueCount="%d"' % (uniq + 1)), 1)
    ss = una_vez(ss, "</sst>", "<si><t>Motivo</t></si></sst>", "ss motivo")
    reemplazos = [
        (">Contabilidad ya no informa estos documentos. Confirma si fueron devueltos o hechos efectivos, marca DAR DE BAJA y presiona PROCESAR BAJAS.<",
         ">QUÉ HACER AQUÍ:  1) Confirma por qué salió cada boleta (Contabilidad ya no la informa y la bitácora no la explica)  ·  2) Elige el motivo en la columna ACCIÓN: COBRO, DEVOLUCIÓN, PRÓRROGA, CANJE, REFOLIADO u OTRO (OTRO y CANJE piden Observación)  ·  3) Presiona PROCESAR BAJAS, solo con las que ya confirmaste.<", "bajas A2"),
        (">Documentos que salieron de CUSTODIA (devueltos o hechos efectivos), con fecha y período de la baja.<",
         ">Documentos que salieron de CUSTODIA, con fecha, período, motivo y observación (quién retiró, N° de documento) de la baja.<", "hist A2"),
        (">Documentos que están en CUSTODIA pero Contabilidad ya no informa (devueltos o hechos efectivos). Marca DAR DE BAJA y presiona PROCESAR BAJAS dentro de la hoja.<",
         ">Documentos que están en CUSTODIA, Contabilidad ya no informa y la bitácora no explica. Elige el motivo en ACCIÓN y presiona PROCESAR BAJAS dentro de la hoja.<", "inicio H19"),
        (">Folios de la GLOBAL que no se encontraron en el arqueo. Cada mes vuelven a POR ARQUEAR marcados como INCIDENCIA PREVIA.<",
         ">Aquí no se escribe: se llena sola en CONSOLIDAR ARQUEO (NO ENCONTRADO). Cada mes vuelven a POR ARQUEAR como INCIDENCIA PREVIA y quedan RESUELTA cuando la boleta llega (ingreso en la bitácora o ENCONTRADO).<", "incid A2"),
        (">Las hojas están protegidas: todo se opera con los botones. Antes de consolidar o dar de baja se guarda un respaldo en la carpeta \"Respaldos\", junto a este archivo.<",
         ">COLORES: AMARILLO = lo escribes tú · AZUL o BLANCO = lo llena la planilla · VERDE = OK · ROJO = error o revisar · ÁMBAR = pendiente · Hojas protegidas: todo con botones, con respaldo automático<", "inicio footer"),
        (">Versión 1.0 · diciembre 2026 · Tesorería SERVIU RM<", ">Versión %s · diciembre 2026 · Tesorería SERVIU RM<" % VERSION, "inicio B25"),
        (">FLUJO MENSUAL — sigue los pasos en orden<", ">FIN DE MES — sigue los pasos en orden (el día a día se registra arriba: REGISTRAR y ENTREGAR)<", "inicio B12"),
        (">Documentos verificados físicamente en las cajas. Solo crece con CONSOLIDAR ARQUEO y solo se rebaja con PROCESAR BAJAS.<",
         ">Base maestra de las boletas en custodia. Cambia solo con CONSOLIDAR ARQUEO, PROCESAR BAJAS y CERRAR MES (el día a día se anota en REGISTRAR y ENTREGAR). Color de F.Término: rojo vence en 30 días o menos · naranja 31 a 60 · amarillo 61 a 90 · gris ya vencida (informativo).<", "custodia A2"),
        (">Documentos de la GLOBAL que no están en CUSTODIA. Marca la columna amarilla RESULTADO y luego presiona CONSOLIDAR ARQUEO.<",
         ">QUÉ HACER AQUÍ:  1) IMPRIMIR LISTA y busca cada documento en las cajas  ·  2) En la columna amarilla RESULTADO elige ENCONTRADO o NO ENCONTRADO (puedes hacerlo por partes)  ·  3) Vuelve a INICIO y presiona 3 · CONSOLIDAR ARQUEO.   Alerta: INCIDENCIA PREVIA = ya se buscó antes y no estaba · POSIBLE REFOLIADO = mismo N° de documento y RUT que otro folio ya en CUSTODIA.<", "arq A2"),
    ]
    for viejo, nuevo, d in reemplazos:
        ss = una_vez(ss, viejo, nuevo, d)

    # ---------- HISTORIAL BAJAS: columna V = Motivo; Observación pasa a W
    h = get(ruta_hoja["HISTORIAL BAJAS"])
    h = una_vez(h, '<c r="V5" s="9" t="s"><v>46</v></c>', '<c r="V5" s="9" t="s"><v>%d</v></c><c r="W5" s="9" t="s"><v>46</v></c>' % nuevo_idx, "hist V5")
    h = una_vez(h, '<col min="22" max="22" width="30.7109375" style="3" customWidth="1"/>',
                '<col min="22" max="22" width="16.7109375" style="3" customWidth="1"/><col min="23" max="23" width="30.7109375" style="3" customWidth="1"/>', "hist cols")
    h = una_vez(h, '<dimension ref="A1:V5"/>', '<dimension ref="A1:W5"/>', "hist dim")
    h = una_vez(h, '<autoFilter ref="A5:V6"', '<autoFilter ref="A5:W6"', "hist filtro")
    h = h.replace('spans="1:22"', 'spans="1:23"')
    put(ruta_hoja["HISTORIAL BAJAS"], h)

    # ---------- BAJAS: lista de motivos y formato condicional
    b = get(ruta_hoja["BAJAS"])
    b = una_vez(b, 'error="Usa la lista: DAR DE BAJA (o deja vacío)" promptTitle="Acción" prompt="Elige DAR DE BAJA solo si el documento fue devuelto o hecho efectivo"',
                'error="Usa la lista: COBRO, DEVOLUCIÓN, CANJE, REFOLIADO u OTRO (o deja vacío)" promptTitle="Motivo de la baja" prompt="Elige el motivo solo si ya lo confirmaste. OTRO y CANJE exigen Observación."', "bajas msg")
    b = una_vez(b, '<formula1>"DAR DE BAJA"</formula1>', "<formula1>%s</formula1>" % LISTA_MOTIVOS, "bajas lista")
    b = una_vez(b, '<cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"DAR DE BAJA"</formula></cfRule>',
                '<cfRule type="cellIs" dxfId="0" priority="1" operator="notEqual"><formula>""</formula></cfRule>', "bajas cf")
    put(ruta_hoja["BAJAS"], b)

    # ---------- CUSTODIA: colores de vencimiento (solo se agrega el formato condicional; los datos no cambian)
    c3 = get(ruta_hoja["CUSTODIA"])
    c3 = una_vez(c3, '<pageMargins left="0.7"', CF_CUSTODIA + '<pageMargins left="0.7"', "cf custodia")
    put(ruta_hoja["CUSTODIA"], c3)

    put("xl/sharedStrings.xml", ss)
    put("xl/workbook.xml", wbx)
    put("xl/_rels/workbook.xml.rels", rels)

    # ---------- tipos de contenido y relación del proyecto VBA
    ct = una_vez(ct, '<Default Extension="xml" ContentType="application/xml"/>',
                 '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default Extension="xml" ContentType="application/xml"/>', "ct bin")
    ct = una_vez(ct, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml", "ct macro")
    put("[Content_Types].xml", ct)
    rels = get("xl/_rels/workbook.xml.rels")
    rels = una_vez(rels, "</Relationships>", '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>', "rels vba")
    put("xl/_rels/workbook.xml.rels", rels)

    # ---------- proyecto VBA: un módulo de documento por hoja (según su codeName) + ThisWorkbook + modCustodia
    modulos = [("ThisWorkbook", True, (attrs_doc("ThisWorkbook", BASE_WORKBOOK) + THISWB_CODIGO).encode("cp1252"))]
    for nombre, ruta in ruta_hoja.items():
        code = re.search(r'<sheetPr codeName="([^"]+)"', get(ruta)).group(1)
        evento = {"REGISTRAR": EVENTO_REGISTRAR, "ENTREGAR": EVENTO_ENTREGAR}.get(nombre, "")
        modulos.append((code, True, (attrs_doc(code, BASE_SHEET) + evento).encode("cp1252")))
    modulos.append(("modCustodia", False, open(bas, "rb").read()))
    put("xl/vbaProject.bin", construir_vba(modelo, modulos))
    print("hojas:", {n: re.search(r'<sheetPr codeName="([^"]+)"', get(r)).group(1) for n, r in ruta_hoja.items()})
    print("módulos VBA:", [m[0] for m in modulos])

    # ---------- bien formado
    for nombre in P:
        if nombre.endswith((".xml", ".rels", ".vml")):
            ET.fromstring(P[nombre])
    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
        for nombre in orden:
            zout.writestr(nombre, P[nombre])
    print("escrito:", salida)


if __name__ == "__main__":
    main(*sys.argv[1:5])

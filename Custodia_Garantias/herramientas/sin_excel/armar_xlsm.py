"""Arma CONTROL_CUSTODIA_GARANTIAS.xlsm SIN Excel (experimental).

Toma la planilla original (.xlsx), le inyecta un proyecto VBA (vbaProject.bin) construido según MS-OVBA a partir
de un modelo real creado por Excel, y aplica los cambios de estructura aprobados.
El original NO se modifica. Uso:
    python3 armar_xlsm.py original.xlsx modCustodia.bas modelo_vbaProject.bin salida.xlsm
"""
import io
import re
import struct
import sys
import zipfile
from xml.etree import ElementTree as ET

import os
QUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, QUI)
sys.path.insert(0, os.path.join(QUI, "..", "pipt", "lib"))
import olefile  # noqa: E402

import cfb  # noqa: E402
import dirparse  # noqa: E402
import ovba  # noqa: E402

CORTE_SERIAL = 46326          # 31-10-2026 (base inicial de octubre, según B8 de INICIO)
LISTA_MOTIVOS = '"COBRO,DEVOLUCIÓN,REFOLIADO,OTRO"'

BASE_WORKBOOK = "0{00020819-0000-0000-C000-000000000046}"
BASE_SHEET = "0{00020820-0000-0000-C000-000000000046}"
THISWB_CODIGO = ("Private Sub Workbook_Open()\r\n    modCustodia.AlAbrir\r\nEnd Sub\r\n")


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


def construir_vba(modelo_bin, modulos):
    """modulos: lista de (nombre, es_documento, bytes_fuente_cp1252). Devuelve bytes de vbaProject.bin."""
    o = olefile.OleFileIO(modelo_bin)
    d_modelo = ovba.decompress(o.openstream("VBA/dir").read())
    _, _, fin_refs = dirparse.parse(d_modelo)[0:3]
    cookie_proyecto = 40410
    d = bytearray(d_modelo[:fin_refs])
    d += u16(0x0F) + u32(2) + u16(len(modulos)) + u16(0x13) + u32(2) + u16(cookie_proyecto)
    for i, (nombre, es_doc, _) in enumerate(modulos):
        nb, nu = nombre.encode("ascii"), nombre.encode("utf-16-le")
        d += u16(0x19) + u32(len(nb)) + nb + u16(0x47) + u32(len(nu)) + nu
        d += u16(0x1A) + u32(len(nb)) + nb + u16(0x32) + u32(len(nu)) + nu
        d += u16(0x1C) + u32(0) + u16(0x48) + u32(0)
        d += u16(0x31) + u32(4) + u32(0)                 # sin caché de rendimiento: Excel recompila desde el código
        d += u16(0x1E) + u32(4) + u32(0)
        d += u16(0x2C) + u32(2) + u16(0x2000 + 97 * i)
        d += u16(0x22 if es_doc else 0x21) + u32(0)
        d += u16(0x2B) + u32(0)
    d += u16(0x10) + u32(0)
    dir_stream = ovba.compress(bytes(d))

    # --- PROJECT (texto) reutilizando ID/CMG/DPB/GC del modelo (dependen del ID)
    pm = o.openstream("PROJECT").read().decode("cp1252")
    bloque = re.search(r'Name="VBAProject".*?\[Workspace\]\r\n', pm, re.S).group(0)
    lineas = ['ID="{8D807122-0657-42C8-BC6F-4B5FD08031C9}"']
    for nombre, es_doc, _ in modulos:
        lineas.append(("Document=%s/&H00000000" if es_doc else "Module=%s") % nombre)
    texto = "\r\n".join(lineas) + "\r\n" + bloque
    for nombre, es_doc, _ in modulos:
        texto += ("%s=0, 0, 0, 0, C\r\n" % nombre) if es_doc else ("%s=110, 145, 994, 721, \r\n" % nombre)
    texto += "\r\n"
    project = texto.encode("cp1252")

    wm = b"".join(n.encode("ascii") + b"\x00" + n.encode("utf-16-le") + b"\x00\x00" for n, _, _ in modulos) + b"\x00\x00"
    vba = {"dir": dir_stream, "_VBA_PROJECT": b"\xcc\x61\xff\xff\x00\x00\x00"}
    for nombre, _, fuente in modulos:
        vba[nombre] = ovba.compress(fuente)
    return cfb.build({"PROJECT": project, "PROJECTwm": wm, "VBA": vba})


def main(orig, bas, modelo, salida):
    zin = zipfile.ZipFile(orig)
    partes = {i.filename: zin.read(i.filename) for i in zin.infolist()}
    orden = [i.filename for i in zin.infolist()]

    # ---------- nombres de código de las hojas (Hoja1..Hoja7)
    wbx = partes["xl/workbook.xml"].decode("utf8")
    rels = partes["xl/_rels/workbook.xml.rels"].decode("utf8")
    hojas = re.findall(r'<sheet name="([^"]+)" sheetId="\d+" r:id="(rId\d+)"', wbx)
    codigos = {}
    for nombre, rid in hojas:
        destino = re.search(r'<Relationship Id="%s"[^>]*Target="([^"]+)"' % rid, rels) or \
            re.search(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="%s"' % rid, rels)
        ruta = "xl/" + destino.group(1)
        codigos[nombre] = (ruta, re.search(r'<sheetPr codeName="([^"]+)"', partes[ruta].decode("utf8")).group(1))
    print("hojas y codeName:", {n: c for n, (r, c) in codigos.items()})

    # ---------- proyecto VBA
    fuente_bas = open(bas, "rb").read()
    modulos = [("ThisWorkbook", True, (attrs_doc("ThisWorkbook", BASE_WORKBOOK) + THISWB_CODIGO).encode("cp1252"))]
    for nombre, (ruta, code) in codigos.items():
        modulos.append((code, True, attrs_doc(code, BASE_SHEET).encode("cp1252")))
    modulos.append(("modCustodia", False, fuente_bas))
    bin_vba = construir_vba(modelo, modulos)
    print("vbaProject.bin:", len(bin_vba), "bytes;", len(modulos), "módulos")

    # ---------- [Content_Types].xml y relaciones
    ct = partes["[Content_Types].xml"].decode("utf8")
    ct = una_vez(ct, '<Default Extension="xml" ContentType="application/xml"/>',
                 '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default Extension="xml" ContentType="application/xml"/>', "ct bin")
    ct = una_vez(ct, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                 "application/vnd.ms-excel.sheet.macroEnabled.main+xml", "ct macro")
    partes["[Content_Types].xml"] = ct.encode("utf8")
    rels = una_vez(rels, "</Relationships>",
                   '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>', "rels")
    partes["xl/_rels/workbook.xml.rels"] = rels.encode("utf8")
    partes["xl/vbaProject.bin"] = bin_vba
    orden.append("xl/vbaProject.bin")

    # ---------- workbook.xml: nombre oculto de la fecha de corte y filtro de HISTORIAL (A5:W6)
    wbx = una_vez(wbx, "'HISTORIAL BAJAS'!$A$5:$V$6", "'HISTORIAL BAJAS'!$A$5:$W$6", "filtro hist")
    wbx = una_vez(wbx, "</definedNames>", '<definedName name="FechaCorteGlobal" hidden="1">%d</definedName></definedNames>' % CORTE_SERIAL, "nombre corte")
    partes["xl/workbook.xml"] = wbx.encode("utf8")

    # ---------- textos compartidos
    ss = partes["xl/sharedStrings.xml"].decode("utf8")
    m = re.search(r'<sst [^>]*count="(\d+)" uniqueCount="(\d+)"', ss)
    cnt, uniq = int(m.group(1)), int(m.group(2))
    nuevo_idx = uniq                                   # índice de "Motivo"
    ss = ss.replace(m.group(0), m.group(0).replace('count="%d"' % cnt, 'count="%d"' % (cnt + 1)).replace('uniqueCount="%d"' % uniq, 'uniqueCount="%d"' % (uniq + 1)), 1)
    ss = una_vez(ss, "</sst>", "<si><t>Motivo</t></si></sst>", "ss motivo")
    ss = una_vez(ss, ">Contabilidad ya no informa estos documentos. Confirma si fueron devueltos o hechos efectivos, marca DAR DE BAJA y presiona PROCESAR BAJAS.<",
                 ">Contabilidad ya no informa estos documentos. Confirma el motivo (COBRO, DEVOLUCIÓN, REFOLIADO u OTRO), elígelo en la columna ACCIÓN y presiona PROCESAR BAJAS.<", "bajas A2")
    ss = una_vez(ss, ">Documentos que salieron de CUSTODIA (devueltos o hechos efectivos), con fecha y período de la baja.<",
                 ">Documentos que salieron de CUSTODIA, con fecha, período y motivo de la baja (COBRO, DEVOLUCIÓN, REFOLIADO u OTRO).<", "hist A2")
    ss = una_vez(ss, ">Documentos que están en CUSTODIA pero Contabilidad ya no informa (devueltos o hechos efectivos). Marca DAR DE BAJA y presiona PROCESAR BAJAS dentro de la hoja.<",
                 ">Documentos que están en CUSTODIA pero Contabilidad ya no informa. Elige el motivo en ACCIÓN (COBRO, DEVOLUCIÓN, REFOLIADO u OTRO) y presiona PROCESAR BAJAS dentro de la hoja.<", "inicio H19")
    ss = una_vez(ss, ">Versión 1.0 · diciembre 2026 · Tesorería SERVIU RM<", ">Versión 2.0 · diciembre 2026 · Tesorería SERVIU RM<", "inicio B25")
    partes["xl/sharedStrings.xml"] = ss.encode("utf8")

    # ---------- HISTORIAL BAJAS: columna V = Motivo; Observación pasa a W
    ruta_h = codigos["HISTORIAL BAJAS"][0]
    h = partes[ruta_h].decode("utf8")
    h = una_vez(h, '<c r="V5" s="9" t="s"><v>46</v></c>', '<c r="V5" s="9" t="s"><v>%d</v></c><c r="W5" s="9" t="s"><v>46</v></c>' % nuevo_idx, "hist V5")
    h = una_vez(h, '<col min="22" max="22" width="30.7109375" style="3" customWidth="1"/>',
                '<col min="22" max="22" width="16.7109375" style="3" customWidth="1"/><col min="23" max="23" width="30.7109375" style="3" customWidth="1"/>', "hist cols")
    h = una_vez(h, '<dimension ref="A1:V5"/>', '<dimension ref="A1:W5"/>', "hist dim")
    h = una_vez(h, '<autoFilter ref="A5:V6"', '<autoFilter ref="A5:W6"', "hist filtro")
    h = h.replace('spans="1:22"', 'spans="1:23"')
    partes[ruta_h] = h.encode("utf8")

    # ---------- BAJAS: lista de motivos y formato condicional
    ruta_b = codigos["BAJAS"][0]
    b = partes[ruta_b].decode("utf8")
    b = una_vez(b, 'error="Usa la lista: DAR DE BAJA (o deja vacío)" promptTitle="Acción" prompt="Elige DAR DE BAJA solo si el documento fue devuelto o hecho efectivo"',
                'error="Usa la lista: COBRO, DEVOLUCIÓN, REFOLIADO u OTRO (o deja vacío)" promptTitle="Motivo de la baja" prompt="Elige el motivo solo si ya lo confirmaste. OTRO exige Observación."', "bajas msg")
    b = una_vez(b, '<formula1>"DAR DE BAJA"</formula1>', "<formula1>%s</formula1>" % LISTA_MOTIVOS, "bajas lista")
    b = una_vez(b, '<cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"DAR DE BAJA"</formula></cfRule>',
                '<cfRule type="cellIs" dxfId="0" priority="1" operator="notEqual"><formula>""</formula></cfRule>', "bajas cf")
    partes[ruta_b] = b.encode("utf8")

    # ---------- bien formado
    for nombre in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels", "xl/workbook.xml", "xl/sharedStrings.xml", ruta_h, ruta_b):
        ET.fromstring(partes[nombre])

    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
        for nombre in orden:
            zout.writestr(nombre, partes[nombre])
    print("escrito:", salida)


if __name__ == "__main__":
    main(*sys.argv[1:5])

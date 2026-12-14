"""Actualiza SOLO las macros de un libro .xlsm que ya está en uso (con sus datos), sin Excel y sin tocar ninguna hoja.
Es lo mismo que el MANUAL §7 (quitar e importar modCustodia.bas), pero hecho sobre una copia del archivo.

Uso:  python3 -W ignore -I actualizar_macros.py  libro_en_uso.xlsm  ../../salida/src/modCustodia.bas  modelo_vbaProject.bin  libro_actualizado.xlsm

- Reemplaza únicamente xl/vbaProject.bin (ThisWorkbook + un módulo por hoja según su codeName + modCustodia). Todas las demás partes del
  archivo (hojas, datos, estilos, botones, filtros, claves de protección) quedan BYTE A BYTE iguales; se comprueba al terminar.
- Los módulos de hoja REGISTRAR y ENTREGAR conservan su evento (al escribir folios traen sus datos).
- Las columnas y botones que la versión nueva necesite en un libro anterior los instala el propio libro al abrirse (AlAbrir), con copia de
  seguridad previa; este script no modifica ninguna hoja.
"""
import io
import os
import re
import sys
import zipfile

QUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, QUI)
import olefile  # noqa: E402
import ovba  # noqa: E402
from armar_xlsm import (BASE_SHEET, BASE_WORKBOOK, EVENTO_ENTREGAR, EVENTO_REGISTRAR, THISWB_CODIGO, attrs_doc, construir_vba)  # noqa: E402


def hojas(z):
    """[(nombre de la hoja, ruta del xml, codeName)] en el orden del libro."""
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    out = []
    for nombre, rid in re.findall(r'<sheet name="([^"]+)" sheetId="\d+"[^>]*r:id="(rId\d+)"', wb):
        t = re.search(r'<Relationship [^>]*Id="%s"[^>]*Target="([^"]+)"' % rid, rels) or re.search(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="%s"' % rid, rels)
        ruta = "xl/" + t.group(1).lstrip("/").replace("xl/", "", 1)
        code = re.search(r'<sheetPr codeName="([^"]+)"', z.read(ruta).decode("utf-8")).group(1)
        out.append((nombre.replace("&amp;", "&"), ruta, code))
    return out


def main(entrada, bas, modelo, salida):
    zin = zipfile.ZipFile(entrada)
    if "xl/vbaProject.bin" not in zin.namelist():
        sys.exit("El archivo no tiene macros (xl/vbaProject.bin).")
    wb = zin.read("xl/workbook.xml").decode("utf-8")
    assert 'workbookPr codeName="ThisWorkbook"' in wb, "el libro no usa ThisWorkbook como codeName"
    fuente = open(bas, "rb").read()
    ver = re.search(rb'VERSION_MACRO As String = "([^"]+)"', fuente).group(1).decode()
    modulos = [("ThisWorkbook", True, (attrs_doc("ThisWorkbook", BASE_WORKBOOK) + THISWB_CODIGO).encode("cp1252"))]
    cn = {}
    for nombre, _, code in hojas(zin):
        cn[nombre] = code
        evento = {"REGISTRAR": EVENTO_REGISTRAR, "ENTREGAR": EVENTO_ENTREGAR}.get(nombre, "")
        modulos.append((code, True, (attrs_doc(code, BASE_SHEET) + evento).encode("cp1252")))
    assert len({m[0] for m in modulos}) == len(modulos), "codeName repetido"
    modulos.append(("modCustodia", False, fuente))
    nuevo = construir_vba(modelo, modulos)

    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            datos = nuevo if it.filename == "xl/vbaProject.bin" else zin.read(it.filename)
            zout.writestr(it, datos, compress_type=zipfile.ZIP_DEFLATED)

    # --- comprobación: lo único distinto es el proyecto VBA, y este trae lo que corresponde
    a, b = zipfile.ZipFile(entrada), zipfile.ZipFile(salida)
    assert a.namelist() == b.namelist(), "cambió la lista de partes del archivo"
    dist = [n for n in a.namelist() if a.read(n) != b.read(n)]
    assert dist == ["xl/vbaProject.bin"], "se modificó algo más que el proyecto VBA: %s" % dist
    o = olefile.OleFileIO(io.BytesIO(b.read("xl/vbaProject.bin")))
    for nombre, _, src in modulos:
        assert ovba.decompress(o.openstream("VBA/" + nombre).read()) == src, "el módulo %s no quedó igual a su fuente" % nombre
    print("Macros actualizadas a la versión %s · hojas y datos sin cambios (%d partes idénticas; solo difiere xl/vbaProject.bin)" % (ver, len(a.namelist()) - 1))
    print("codeName por hoja:", cn)


if __name__ == "__main__":
    if len(sys.argv) != 5:
        sys.exit(__doc__)
    main(*sys.argv[1:5])

"""Precarga la columna Observación (V) de la hoja BAJAS de un libro .xlsm con un texto por folio (por ejemplo, el antecedente que se
encontró en las planillas de Garantías), SIN Excel y sin tocar nada más.

Uso:   python3 -I -W ignore prellenar_bajas.py  entrada.xlsm  salida.xlsm  observaciones.json  [--sobrescribir]

  observaciones.json   {"790332": "PRÓRROGA D.2466 · 10-11-2026 · folio nuevo 819114", "812382": "..."}   (folio -> texto)

- Solo escribe celdas V de filas de BAJAS cuyo folio (columna L) esté en el JSON. No toca ACCIÓN (U), ni las demás hojas, ni los macros:
  el resto del archivo queda byte a byte igual (como prellenar_incidencias.py).
- Si la celda V ya tiene texto, la RESPETA (no la pisa) y la informa, salvo que se pida --sobrescribir.
- El JSON contiene datos del libro: no se versiona (solo se entrega al usuario).
"""
import html
import json
import re
import sys
import zipfile

COL_FOLIO, COL_OBS = "L", "V"


def hoja_bajas(z):
    """Ruta (dentro del zip) de la hoja BAJAS, según workbook.xml y sus relaciones."""
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    m = re.search(r'<sheet [^>]*name="BAJAS"[^>]*r:id="(rId\d+)"', wb)
    if not m:
        sys.exit("El libro no tiene la hoja BAJAS.")
    t = re.search(r'<Relationship [^>]*Id="%s"[^>]*Target="([^"]+)"' % m.group(1), rels)
    if not t:
        t = re.search(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="%s"' % m.group(1), rels)
    return "xl/" + t.group(1).lstrip("/").replace("xl/", "", 1)


def estilo_columna(xml, letras):
    """Estilo por defecto de la columna (el que tendría la celda si el usuario escribiera ahí: en BAJAS, la celda de captura desbloqueada y amarilla)."""
    n = col_num(letras)
    for m in re.finditer(r'<col min="(\d+)" max="(\d+)"[^>]*?style="(\d+)"', xml):
        if int(m.group(1)) <= n <= int(m.group(2)):
            return ' s="%s"' % m.group(3)
    return ""


def col_num(letras):
    n = 0
    for ch in letras:
        n = n * 26 + ord(ch) - 64
    return n


def aplicar(xml, obs, sobrescribir=False):
    """Devuelve (xml nuevo, escritas, respetadas, sin_folio) sobre el XML de la hoja BAJAS."""
    escritas, respetadas, vistos = [], [], set()
    cV = col_num(COL_OBS)
    estilo = estilo_columna(xml, COL_OBS)

    def fila(m):
        cuerpo = m.group(0)
        nfila = int(m.group(1))
        if nfila < 6:
            return cuerpo
        mf = re.search(r'<c r="%s%d"[^>]*>\s*<v>([^<]+)</v>' % (COL_FOLIO, nfila), cuerpo)
        if not mf:
            return cuerpo
        folio = str(int(float(mf.group(1))))
        if folio not in obs:
            return cuerpo
        vistos.add(folio)
        celdas = list(re.finditer(r'<c r="([A-Z]+)%d"[^>]*?(?:/>|>.*?</c>)' % nfila, cuerpo, re.S))
        existente = next((c for c in celdas if c.group(1) == COL_OBS), None)
        if existente and ("<v>" in existente.group(0) or "<is>" in existente.group(0)) and not sobrescribir:
            respetadas.append(folio)
            return cuerpo
        nueva = '<c r="%s%d"%s t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (COL_OBS, nfila, estilo, html.escape(obs[folio], quote=False))
        if existente:
            cuerpo = cuerpo.replace(existente.group(0), nueva, 1)
        else:
            despues = [c for c in celdas if col_num(c.group(1)) > cV]
            if despues:
                cuerpo = cuerpo.replace(despues[0].group(0), nueva + despues[0].group(0), 1)
            else:
                cuerpo = cuerpo[:cuerpo.rindex("</row>")] + nueva + "</row>"
        cuerpo = re.sub(r'(<row r="%d"[^>]*?) spans="[^"]*"' % nfila, r'\1 spans="1:22"', cuerpo, count=1)      # solo es una pista de lectura
        escritas.append(folio)
        return cuerpo

    nuevo = re.sub(r'<row r="(\d+)"[^>]*>.*?</row>', fila, xml, flags=re.S)
    return nuevo, escritas, respetadas, sorted(set(obs) - vistos)


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    sobrescribir = "--sobrescribir" in sys.argv
    entrada, salida, ruta_json = args[:3]
    obs = {str(int(k)): str(v) for k, v in json.load(open(ruta_json, encoding="utf-8")).items()}
    zin = zipfile.ZipFile(entrada)
    ruta = hoja_bajas(zin)
    xml, escritas, respetadas, sin_folio = aplicar(zin.read(ruta).decode("utf-8"), obs, sobrescribir)
    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            datos = xml.encode("utf-8") if it.filename == ruta else zin.read(it.filename)
            zout.writestr(it, datos, compress_type=zipfile.ZIP_DEFLATED)
    print("Observaciones escritas: %d · respetadas (ya tenían texto): %d · folios del JSON que no están en BAJAS: %d" % (len(escritas), len(respetadas), len(sin_folio)))
    if respetadas:
        print("  respetadas:", ", ".join(respetadas))
    if sin_folio:
        print("  sin fila en BAJAS:", ", ".join(sin_folio))


if __name__ == "__main__":
    main()

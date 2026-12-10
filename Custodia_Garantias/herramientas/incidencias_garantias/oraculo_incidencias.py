"""Oráculo de «INCIDENCIAS PARA GARANTÍAS» (v6.5): replica en Python las reglas de modCustodia.bas
(CalcularIncidencias / FundamentoTexto / SolicitudBase / PrepararCorreoGarantias) para comprobarlas con datos reales
y para generar la vista previa del informe, sin Excel. Solo lectura.

Uso: python3 -I -W ignore oraculo_incidencias.py libro.xlsm global_mes.xlsx salida_dir [periodo] [corte dd-mm-yyyy]
  libro.xlsm      libro de control (hojas CUSTODIA, PARA DEVOLUCIÓN, HISTORIAL BAJAS, INCIDENCIAS)
  global_mes.xlsx BASE GLOBAL del mes (primera hoja; encabezados en la fila 1)
Escribe salida_dir/informe_garantias.html y salida_dir/resumen.json. Los datos reales NO se versionan.
"""
import collections
import datetime as dt
import html
import json
import os
import sys

from openpyxl import load_workbook


def txt(v):
    return "" if v is None else str(v).strip()


def key_folio(v):
    """Réplica de KeyFolio(): números enteros sin decimales; texto en mayúsculas."""
    s = txt(v)
    if not s:
        return ""
    try:
        f = float(s)
        if f == int(f) and abs(f) < 2147483647:
            return str(int(f))
        return s
    except ValueError:
        return s.upper()


def key_doc(docto, rut):
    d, r = key_folio(docto), key_folio(rut)
    return d + "|" + r if d and r else ""


def clase_incidencia(base):
    s = base.strip().upper()
    if s == "" or "SIN DETALLE" in s:
        return 5
    if "NO HA INGRESADO" in s:
        return 1
    if "ENDOSAD" in s:
        return 2
    if "EFECTIV" in s and "HECH" in s:
        return 3
    if "GLOBAL" in s and "APARECE COMO" in s:
        return 4
    if s == "NO ENCONTRADO EN ARQUEO":
        return 6
    return 0


def frase_normal(s):
    """Réplica de FraseNormal(): quita el « -» final, deja mayúscula inicial y después de «. », y repone tildes y GLOBAL en las palabras de siempre."""
    s = s.strip()
    while s and s[-1] in "- ":
        s = s[:-1]
    if not s:
        return "Sin detalle informado"      # incidencia sin texto: se nombra igual que las «SIN DETALLE INFORMADO»
    s = s[:1].upper() + s[1:].lower()
    for i in range(len(s) - 2):
        if s[i:i + 2] == ". ":
            s = s[:i + 2] + s[i + 2].upper() + s[i + 3:]
    for a, b in (("tesoreria", "Tesorería"), ("informacion", "información"), ("devolucion", "devolución")):
        s = s.replace(a, b)
    s = s.replace(" global ", " GLOBAL ")
    if s.endswith(" global"):
        s = s[:-7] + " GLOBAL"
    return s


def solicitud_base(clase):
    """Réplica de SolicitudBase(): lo que se pide a Garantías según el tipo de incidencia."""
    if clase in (1, 6):
        return ("Confirmar si Garantías recibió este documento y, de ser así, indicar fecha y destino (entrega a Tesorería, devolución u otro). "
                "Si no fue recibido, regularizar su estado con la Sección Boleta de Garantía.")
    if clase == 2:
        return "Regularizar con la Sección Boleta de Garantía el estado del documento en la BASE GLOBAL, de modo que coincida con el registro de Tesorería (endosada para devolución)."
    if clase == 3:
        return "Confirmar el cobro (fecha y documento de respaldo) y regularizar con la Sección Boleta de Garantía su baja en la BASE GLOBAL."
    if clase == 4:
        return "Corregir con la Sección Boleta de Garantía la clasificación del documento en la BASE GLOBAL, según el registro de Tesorería."
    return "Revisar el caso e informar a Tesorería su estado, para regularizarlo."


def periodo_texto(per):
    """Réplica de PeriodoTexto(): "Octubre 2026" -> "octubre de 2026"."""
    per = per.strip()
    if " " in per:
        mes, anio = per.split(" ", 1)
        if anio.replace(".", "", 1).isdigit():
            return mes.lower() + " de " + anio
    return per


def fundamento_texto(folio, clase, base, resto, per_global, per_det, per_rev, sin_detalle=False):
    """Réplica de FundamentoTexto(): solo hechos que el libro puede comprobar."""
    s = "A la fecha, la BASE GLOBAL de la Sección Boleta de Garantía" + (" (%s)" % periodo_texto(per_global) if per_global else "") + " informa el folio %s como documento en garantía vigente." % folio
    if clase in (1, 6):
        s += " En el arqueo físico" + (" de %s" % periodo_texto(per_rev) if per_rev else "") + " no fue ubicado en las cajas de Tesorería."
    s += " Revisado en los controles de Tesorería, no figura en CUSTODIA, PARA DEVOLUCIÓN ni HISTORIAL BAJAS."
    if clase != 6 and not sin_detalle:
        s += " Incidencia registrada" + (" desde %s" % periodo_texto(per_det) if per_det else "") + ": «%s»." % frase_normal(base)
    elif per_det:
        s += " Incidencia registrada desde %s." % periodo_texto(per_det)
    if resto:
        s += " Observaciones de arqueos: %s." % resto
    return s



def miles(x):
    return "{:,.0f}".format(x).replace(",", ".")


def cargar(libro, glob):
    wb = load_workbook(libro, read_only=True, data_only=True)

    def filas(nombre, n):
        return [tuple(r[:n]) for r in wb[nombre].iter_rows(min_row=6, values_only=True) if r[11] is not None]
    cust, inc = filas("CUSTODIA", 20), filas("INCIDENCIAS", 21)
    pdev = filas("PARA DEVOLUCIÓN", 24) if "PARA DEVOLUCIÓN" in wb.sheetnames else []
    hist = filas("HISTORIAL BAJAS", 23)
    wg = load_workbook(glob, read_only=True)
    g = {key_folio(r[11]) for r in list(wg[wg.sheetnames[0]].iter_rows(values_only=True))[1:] if r[11] is not None}
    return cust, inc, pdev, hist, g


def calcular(cust, inc, pdev, hist, g, per_global):
    """Réplica de CalcularIncidencias(): una dict por incidencia con clase, fundamento, solicitud y 'falta'.
    Una incidencia SIN DETALLE (clase 5) se trata como «no ha ingresado a Tesorería» (clase 1), igual que en el módulo."""
    dC = {key_folio(r[11]) for r in cust}
    dP = {key_folio(r[11]) for r in pdev}
    dH = {key_folio(r[11]) for r in hist}
    out = []
    for r in inc:
        d = {"r": r, "vigente": txt(r[20]).upper() == "VIGENTE"}
        if d["vigente"]:
            k = key_folio(r[11])
            det = txt(r[17])
            if " | " in det:
                base, resto = det.split(" | ", 1)
                base, resto = base.strip(), resto.replace(" | ", "; ").strip()
            else:
                base, resto = det, ""
            clase = clase_incidencia(base)
            sin_detalle = clase == 5
            if sin_detalle:
                clase, base = 1, "NO HA INGRESADO A TESORERIA"
            falta = ""
            if not k:
                falta = "FALTA: la fila no tiene folio"
            elif k in dC:
                falta = "FALTA: el folio ya está en CUSTODIA (la incidencia debería quedar RESUELTA)"
            elif k in dP:
                falta = "FALTA: el folio ya está en PARA DEVOLUCIÓN (revisa si la incidencia queda RESUELTA)"
            elif k in dH:
                falta = "FALTA: el folio ya está en HISTORIAL BAJAS (revisa si la incidencia queda RESUELTA)"
            elif k not in g:
                falta = "FALTA: la GLOBAL cargada ya no informa este folio (revisa si se cierra la incidencia)"
            d.update(clase=clase, base=base, resto=resto, falta=falta, sin_detalle=sin_detalle,
                     fund=fundamento_texto(txt(r[11]), clase, base, resto, per_global, txt(r[18]), txt(r[19]), sin_detalle),
                     solic=solicitud_base(clase))
        out.append(d)
    return out


# ------------------------------------------------------------------ revisión (réplica de AplicarRevision)
MIN_TEXTO_INC = 15      # un Fundamento o una Solicitud escritos tienen al menos 15 letras (un "." cuenta como vacío)


def texto_vacio(s):
    return len(txt(s)) < MIN_TEXTO_INC


def estado_x(d):
    """Lo que dice la columna X de una incidencia VIGENTE ("LISTA" o "FALTA: ...")."""
    if d["falta"]:
        return d["falta"]
    if texto_vacio(d["fund"]):
        return "FALTA: presiona ARMAR FUNDAMENTOS"
    if texto_vacio(d["solic"]):
        return "FALTA: escribe la Solicitud a Garantías (columna W)"
    return "LISTA"


# ------------------------------------------------------------------ informe (réplica de PrepararCorreoGarantias)
RANGO = {1: "1", 6: "2", 2: "3", 3: "4", 4: "5", 0: "6"}
BD = "border:1px solid #BFBFBF;padding:3px 6px;"
TH = 'bgcolor="#F2F2F2" style="background:#F2F2F2;color:#222222;font-weight:bold;%s"' % BD
TD = 'style="%s"' % BD


def e(s):
    return html.escape(str(s), quote=False)


def verificado(clase, per_global, base, per_arqueo, n):
    """Réplica de VerificadoHtml(): un párrafo corrido con lo que se verificó en la sección."""
    uno = n == 1
    s = ""
    if clase in (1, 6):
        s = "En el arqueo físico" + (" de %s" % e(periodo_texto(per_arqueo)) if per_arqueo else "") + (" este documento no fue ubicado" if uno else " estos documentos no fueron ubicados") + " en las cajas de Tesorería. "
    s += ("Al emitir este informe, la BASE GLOBAL de la Sección Boleta de Garantía" + (" (%s)" % e(periodo_texto(per_global)) if per_global else "")
          + (" lo mantiene vigente" if uno else " los mantiene vigentes") + " y " + ("no figura" if uno else "no figuran") + " en CUSTODIA, PARA DEVOLUCIÓN ni HISTORIAL BAJAS de Tesorería.")
    if clase != 6:
        s += " Registro de Tesorería: «%s»." % e(frase_normal(base))
    return s


def informe(items, per_inf, per_global, corte, hoy, para=""):
    """items: incidencias LISTAS, visibles y del arqueo per_inf. per_global = GLOBAL cargada hoy. Devuelve (asunto, html).
    El informe es de unidades (documentos en garantía por folio): no suma ni muestra montos."""
    n = len(items)
    per_txt = periodo_texto(per_inf)
    grupos = collections.OrderedDict()
    orden = sorted(items, key=lambda it: (RANGO[it["clase"]], frase_normal(it["base"]),
                                          "0" + str(int(key_folio(it["r"][11]))).rjust(18, "0") if key_folio(it["r"][11]).isdigit() else "1" + key_folio(it["r"][11])))
    for it in orden:
        grupos.setdefault((RANGO[it["clase"]], frase_normal(it["base"])), []).append(it)
    asunto = "Informe de incidencias del arqueo%s · %d %s" % (" de " + per_txt if per_inf else "", n, "documento en garantía" if n == 1 else "documentos en garantía")
    h = ['<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#222222">']
    h.append('<p style="margin:0 0 2px;font-size:14pt;font-weight:bold;color:#1F3864">Informe de incidencias del arqueo%s</p>' % (" de " + e(per_txt) if per_inf else ""))
    h.append('<p style="margin:0 0 12px;padding-bottom:6px;font-size:10pt;color:#595959;border-bottom:1px solid #1F3864">Tesorería SERVIU Metropolitano · Emitido el %s</p>' % hoy)
    h.append('<p style="margin:0 0 8px">Estimados:</p>')
    h.append('<p style="margin:0 0 8px">Junto con saludar, informamos los documentos en garantía con incidencia detectada en el arqueo físico%s, contrastado con la BASE GLOBAL de la Sección Boleta de Garantía%s. '
             '%s. A continuación se indica, por situación, qué se verificó y qué se solicita a Garantías.</p>'
             % ((" de " + e(per_txt)) if per_inf else "", (" (corte al %s)" % corte) if corte else "", "En total es 1 documento en garantía" if n == 1 else "En total son %d documentos en garantía" % n))
    h.append('<p style="margin:10px 0 4px;font-weight:bold;color:#1F3864">1. Resumen</p>')
    h.append('<table cellpadding="0" cellspacing="0" width="100%%" style="border-collapse:collapse;font-size:10pt">'
             '<tr><th %s align="left">Situación</th><th %s align="center">Documentos</th><th %s align="left">Qué se solicita a Garantías</th></tr>' % (TH, TH, TH))
    for (rk, sit), lst in grupos.items():
        nombre = sit
        h.append('<tr valign="top"><td %s>%s</td><td %s align="center">%d</td><td %s>%s</td></tr>' % (TD, e(nombre), TD, len(lst), TD, e(lst[0]["solic"])))
    h.append('<tr><td %s><b>Total</b></td><td %s align="center"><b>%d</b></td><td %s></td></tr></table>' % (TD, TD, n, TD))
    h.append('<p style="margin:16px 0 4px;font-weight:bold;color:#1F3864">2. Detalle por situación</p>')
    for i, ((rk, sit), lst) in enumerate(grupos.items(), 1):
        it0 = lst[0]
        nombre = sit
        h.append('<p style="margin:10px 0 3px"><b>2.%d  %s</b> · %d %s</p>' % (i, e(nombre), len(lst), "documento en garantía" if len(lst) == 1 else "documentos en garantía"))
        h.append('<p style="margin:0 0 3px"><i>Verificación:</i> %s</p>' % verificado(it0["clase"], per_global, it0["base"], per_inf, len(lst)))
        h.append('<p style="margin:0 0 6px"><i>Solicitud:</i> %s</p>' % e(it0["solic"]))
        antes = []                      # la columna «Antecedentes» solo sale si algún folio de la sección tiene algo que anotar
        for it in lst:
            ant = []
            if it["resto"]:
                ant.append("Obs. de arqueos: %s." % it["resto"])
            if it["solic"] != it0["solic"]:
                ant.append("Solicitud específica: %s" % it["solic"])
            antes.append(" ".join(ant))
        hay_ant = any(antes)
        h.append('<table cellpadding="0" cellspacing="0" width="100%%" style="border-collapse:collapse;font-size:9pt">'
                 '<tr><th %s align="center">N°</th><th %s align="center">Folio</th><th %s align="center">T</th><th %s align="left">Docto.</th><th %s align="left">Emisor</th>'
                 '<th %s align="left">Deudor garantía</th><th %s align="center">F. término</th>%s</tr>'
                 % ((TH,) * 7 + (('<th %s align="left">Antecedentes</th>' % TH) if hay_ant else "",)))
        for j, it in enumerate(lst, 1):
            r = it["r"]
            ft = r[8]
            h.append('<tr valign="top"><td %s align="center">%d</td><td %s align="center"><b>%s</b></td><td %s align="center">%s</td><td %s>%s</td><td %s>%s</td><td %s>%s</td>'
                     '<td %s align="center" nowrap>%s</td>%s</tr>'
                     % (TD, j, TD, e(txt(r[11])), TD, e(txt(r[1])), TD, e(txt(r[2])), TD, e(txt(r[3])), TD, e(txt(r[6])), TD,
                        ft.strftime("%d-%m-%Y") if isinstance(ft, dt.datetime) else "",
                        ("<td %s>%s</td>" % (TD, e(antes[j - 1]) if antes[j - 1] else "—")) if hay_ant else ""))
        h.append("</table>")
    h.append('<p style="margin:16px 0 4px;font-weight:bold;color:#1F3864">3. Respuesta solicitada</p><p style="margin:0 0 10px">'
             'Agradeceremos responder por folio, indicando fecha y antecedente de respaldo. El detalle de cada documento, con su fundamento, va en el Excel adjunto.</p>'
             '<p style="margin:0">Saludos cordiales,<br>Tesorería SERVIU Metropolitano</p></div>')
    return asunto, "\n".join(h)



MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]


def clave_periodo(per):
    """Réplica de ClavePeriodo(): "Octubre 2026" -> 202610 (0 si no se puede interpretar)."""
    s = per.upper()
    for i, m in enumerate(MESES):
        if m in s:
            for k in range(len(s) - 3):
                if s[k:k + 4].isdigit() and s[k:k + 2] == "20":
                    return int(s[k:k + 4]) * 100 + i + 1
            return 0
    return 0


def elegir_para_informe(listas, per_pedido=None):
    """Réplica de ElegirParaInforme(): un informe es de UN arqueo (Período detectado). Sin per_pedido toma el más antiguo. Devuelve (per_inf, items, otros)."""
    pers = sorted({txt(d["r"][18]) for d in listas}, key=clave_periodo)
    if not pers:
        return "", [], 0
    per = per_pedido if per_pedido in pers else pers[0]
    sel = [d for d in listas if txt(d["r"][18]) == per]
    return per, sel, len(listas) - len(sel)


if __name__ == "__main__":
    libro, glob, salida = sys.argv[1:4]
    periodo = sys.argv[4] if len(sys.argv) > 4 else "Noviembre 2026"      # BASE GLOBAL cargada hoy (la del mes que se está arqueando)
    corte = sys.argv[5] if len(sys.argv) > 5 else "30-11-2026"
    os.makedirs(salida, exist_ok=True)
    cust, inc, pdev, hist, g = cargar(libro, glob)
    calc = calcular(cust, inc, pdev, hist, g, periodo)
    vig = [d for d in calc if d["vigente"]]
    listas = [d for d in vig if estado_x(d) == "LISTA"]
    per_inf, items, otros = elegir_para_informe(listas)
    asunto, cuerpo = informe(items, per_inf, periodo, corte, "10-12-2026")
    open(os.path.join(salida, "informe_garantias.html"), "w", encoding="utf-8").write(
        '<!doctype html><meta charset="utf-8"><body style="margin:0;background:#fff"><div style="width:860px;padding:16px">' + cuerpo + "</div></body>")
    res = {"asunto": asunto, "arqueo_del_informe": per_inf, "otros_arqueos_fuera": otros, "vigentes": len(vig), "listas": len(listas), "con_falta": [(txt(d["r"][11]), estado_x(d)) for d in vig if estado_x(d) != "LISTA"],
           "por_clase": collections.Counter(d["clase"] for d in vig),
           "fund_ejemplo": {txt(d["r"][11]): d["fund"] for d in vig[:6]}}
    json.dump(res, open(os.path.join(salida, "resumen.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    print(asunto); print("arqueo del informe:", per_inf, "· de otros arqueos (fuera):", otros); print("vigentes", len(vig), "listas", len(listas), "con falta", res["con_falta"], dict(res["por_clase"]))

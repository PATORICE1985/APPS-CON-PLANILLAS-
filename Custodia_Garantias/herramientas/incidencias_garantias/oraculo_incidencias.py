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
    for a, b in (("tesoreria", "tesorería"), ("informacion", "información"), ("devolucion", "devolución")):
        s = s.replace(a, b)
    s = s.replace(" global ", " GLOBAL ")
    if s.endswith(" global"):
        s = s[:-7] + " GLOBAL"
    return s


def solicitud_base(clase, refol):
    if clase in (1, 6):
        if refol:
            return ("Confirmar si el folio informado y el folio que está en CUSTODIA corresponden al mismo documento (cambio de folio), "
                    "para dar de baja el que corresponda.")
        return ("Confirmar si Garantías recibió este documento y, de ser así, indicar fecha y destino (entrega a Tesorería, devolución u otro). "
                "Si no fue recibido, regularizar su estado con Contabilidad.")
    if clase == 2:
        return "Regularizar con Contabilidad el estado del documento en la GLOBAL, de modo que coincida con el registro de Tesorería (endosada para devolución)."
    if clase == 3:
        return "Confirmar el cobro (fecha y documento de respaldo) y regularizar con Contabilidad su baja en la GLOBAL."
    if clase == 4:
        return "Corregir con Contabilidad la clasificación del documento en la GLOBAL, según el registro de Tesorería."
    if clase == 5:
        return ""
    return "Revisar el caso e informar a Tesorería su estado, para regularizarlo."


def fundamento_texto(folio, clase, base, resto, per_global, per_det, per_rev, texto_refol):
    if clase == 5:
        return ""
    s = "A la fecha, la BASE GLOBAL de Contabilidad" + (" (%s)" % per_global if per_global else "") + " informa el folio %s como documento vigente." % folio
    if clase in (1, 6):
        s += " En el arqueo físico" + (" de %s" % per_rev if per_rev else "") + " no fue ubicado en las cajas de Tesorería."
    s += " Revisado en los controles de Tesorería, no figura en CUSTODIA, PARA DEVOLUCIÓN ni HISTORIAL BAJAS"
    if texto_refol:
        s += ", pero SÍ existe en CUSTODIA %s con el mismo N° de documento y RUT (posible refoliado)." % texto_refol
    else:
        s += ", y no existe otro folio en custodia con el mismo N° de documento y RUT (refoliado descartado)."
    if clase != 6:
        s += " Incidencia registrada" + (" desde %s" % per_det if per_det else "") + ": «%s»." % frase_normal(base)
    elif per_det:
        s += " Incidencia registrada desde %s." % per_det
    if resto:
        s += " Observaciones de arqueos: %s." % resto
    return s


def miles(x):
    return "{:,.0f}".format(x).replace(",", ".")


def leer_manual(wb):
    """{folio: (Fundamento, Solicitud)} tal como están hoy en las columnas V y W de INCIDENCIAS."""
    m = {}
    for r in wb["INCIDENCIAS"].iter_rows(min_row=6, max_col=23, values_only=True):
        if r[11] is not None:
            m[key_folio(r[11])] = (txt(r[21]) if len(r) > 21 else "", txt(r[22]) if len(r) > 22 else "")
    return m


def cargar(libro, glob):
    wb = load_workbook(libro, read_only=True, data_only=True)

    def filas(nombre, n):
        return [tuple(r[:n]) for r in wb[nombre].iter_rows(min_row=6, values_only=True) if r[11] is not None]
    cust, inc = filas("CUSTODIA", 20), filas("INCIDENCIAS", 21)
    pdev = filas("PARA DEVOLUCIÓN", 24) if "PARA DEVOLUCIÓN" in wb.sheetnames else []
    hist = filas("HISTORIAL BAJAS", 23)
    manual = leer_manual(wb)
    wg = load_workbook(glob, read_only=True)
    g = {key_folio(r[11]) for r in list(wg[wg.sheetnames[0]].iter_rows(values_only=True))[1:] if r[11] is not None}
    return cust, inc, pdev, hist, g, manual


def calcular(cust, inc, pdev, hist, g, per_global, manual=None):
    """Réplica de CalcularIncidencias(): una dict por incidencia con clase, fundamento, solicitud, refoliado y 'falta'.
    manual = {folio: (Fundamento, Solicitud)} con lo que la persona escribió en V y W; solo se usa en las SIN DETALLE (clase 5), que no se arman solas."""
    manual = manual or {}
    dC = {key_folio(r[11]) for r in cust}
    dP = {key_folio(r[11]) for r in pdev}
    dH = {key_folio(r[11]) for r in hist}
    dDoc = collections.defaultdict(list)
    for r in cust:
        kd = key_doc(r[2], r[4])
        if kd:
            dDoc[kd].append(txt(r[11]))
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
            fol = dDoc.get(key_doc(r[2], r[4]), [])
            texto_refol = ""
            if fol:
                texto_refol = ("el folio " if len(fol) == 1 else "los folios ") + ", ".join(fol[:3]) + (", ..." if len(fol) > 3 else "")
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
            fund = fundamento_texto(txt(r[11]), clase, base, resto, per_global, txt(r[18]), txt(r[19]), texto_refol)
            solic = solicitud_base(clase, bool(fol))
            if clase == 5:                                  # SIN DETALLE: el texto lo escribe la persona (columnas V y W)
                fund, solic = manual.get(k, ("", ""))
            d.update(clase=clase, base=base, resto=resto, refol=bool(fol), texto_refol=texto_refol, folios_refol=fol, falta=falta, fund=fund, solic=solic)
        out.append(d)
    return out


MIN_TEXTO_INC = 15      # un Fundamento o una Solicitud escritos tienen al menos 15 letras (un "." cuenta como vacío)


def texto_vacio(s):
    return len(txt(s)) < MIN_TEXTO_INC


def estado_x(d):
    """Réplica de AplicarRevision(): lo que dice la columna X de una incidencia VIGENTE ("LISTA" o "FALTA: ...")."""
    if d["falta"]:
        return d["falta"]
    v, w = texto_vacio(d["fund"]), texto_vacio(d["solic"])
    if d["clase"] == 5:
        if v and w:
            return "FALTA: sin detalle; escribe tú el Fundamento (V) y la Solicitud (W)"
        if v:
            return "FALTA: sin detalle; escribe tú el Fundamento (columna V)"
        if w:
            return "FALTA: sin detalle; escribe tú la Solicitud (columna W)"
        return "LISTA"
    if v:
        return "FALTA: presiona ARMAR FUNDAMENTOS"
    if w:
        return "FALTA: escribe la Solicitud a Garantías (columna W)"
    return "LISTA"


# ------------------------------------------------------------------ informe (réplica de PrepararCorreoGarantias)
RANGO = {1: "1", 6: "2", 2: "3", 3: "4", 4: "5", 5: "6", 0: "6"}
TH = 'bgcolor="#1F3864" style="background:#1F3864;color:#FFFFFF;font-weight:bold"'


def e(s):
    return html.escape(str(s), quote=False)


def verificado(clase, refol, per_global, base, per_arqueo):
    b = []
    if clase in (1, 6):
        b.append("En el arqueo físico%s no fueron ubicados en las cajas de Tesorería." % (" de %s" % per_arqueo if per_arqueo else ""))
    b.append("Al emitir este informe, la BASE GLOBAL de Contabilidad%s los informa como documentos vigentes." % (" (%s)" % per_global if per_global else ""))
    b.append("No figuran en CUSTODIA, PARA DEVOLUCIÓN ni HISTORIAL BAJAS de Tesorería.")
    if clase in (1, 6):
        b.append("Cada uno tiene en CUSTODIA otro folio con el mismo N° de documento y RUT (posible refoliado), indicado en la tabla."
                 if refol else "No existe otro folio en custodia con el mismo N° de documento y RUT (refoliado descartado).")
    if clase != 6:
        b.append("Registro de Tesorería: «%s»." % frase_normal(base))
    return b


def informe(items, per_inf, per_global, corte, hoy, para=""):
    """items: incidencias LISTAS, visibles y del arqueo per_inf. per_global = GLOBAL cargada hoy. Devuelve (asunto, html)."""
    monto_tot = sum(float(it["r"][16] or 0) for it in items)
    n = len(items)
    grupos = collections.OrderedDict()
    orden = sorted(items, key=lambda it: (RANGO[it["clase"]], "1" if it["refol"] else "0", frase_normal(it["base"]),
                                          "0" + str(int(key_folio(it["r"][11]))).rjust(18, "0") if key_folio(it["r"][11]).isdigit() else "1" + key_folio(it["r"][11])))
    for it in orden:
        grupos.setdefault((RANGO[it["clase"]], it["refol"], frase_normal(it["base"])), []).append(it)
    asunto = "Informe de incidencias del arqueo%s · %d %s · $%s" % (" de " + per_inf if per_inf else "", n, "documento" if n == 1 else "documentos", miles(monto_tot))
    nref = sum(1 for it in items if it["refol"])
    h = ['<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#1d2433">']
    h.append('<table width="100%%" cellpadding="10" cellspacing="0" border="0"><tr><td bgcolor="#1F3864" style="background:#1F3864;color:#FFFFFF">'
             '<span style="font-size:16pt;font-weight:bold">INFORME DE INCIDENCIAS DEL ARQUEO%s</span><br>'
             '<span style="font-size:10pt">Tesorería SERVIU Metropolitano · Para: Garantías · Verificado con la BASE GLOBAL al %s · Emitido el %s</span></td></tr></table>'
             % (e(" · " + per_inf.upper()) if per_inf else "", corte, hoy))
    h.append('<h3 style="color:#1F3864;margin:16px 0 4px">1. Resumen</h3>')
    h.append('<p style="margin:0 0 8px">Estimados: en el arqueo físico%s, contrastado con la BASE GLOBAL de Contabilidad, quedaron '
             '<b>%d %s con incidencia</b> por un total de <b>$%s</b>. Más abajo se indica, por situación, qué se verificó y qué se solicita a Garantías.%s</p>'
             % ((" de <b>%s</b>" % e(per_inf)) if per_inf else "", n, "documento" if n == 1 else "documentos", miles(monto_tot),
                (" De ellos, <b>%d</b> tienen en CUSTODIA otro folio con el mismo N° de documento y RUT (posible refoliado)." % nref) if nref else ""))
    h.append('<table border="1" cellpadding="5" cellspacing="0" width="100%%" style="border-collapse:collapse;font-size:10pt;border:1px solid #8a94a8">'
             '<tr><th %s align="left">Situación</th><th %s>Documentos</th><th %s>Monto en pesos</th><th %s align="left">Qué se solicita a Garantías</th></tr>' % (TH, TH, TH, TH))
    for (rk, refol, sit), lst in grupos.items():
        it0 = lst[0]
        nombre = sit + (" · con posible refoliado" if refol else "")
        h.append('<tr valign="top"><td>%s</td><td align="right">%d</td><td align="right">$%s</td><td>%s</td></tr>'
                 % (e(nombre), len(lst), miles(sum(float(x["r"][16] or 0) for x in lst)), e(it0["solic"])))
    h.append('<tr><td><b>Total</b></td><td align="right"><b>%d</b></td><td align="right"><b>$%s</b></td><td></td></tr></table>' % (n, miles(monto_tot)))
    h.append('<h3 style="color:#1F3864;margin:18px 0 4px">2. Detalle por situación</h3>')
    for i, ((rk, refol, sit), lst) in enumerate(grupos.items(), 1):
        it0 = lst[0]
        nombre = sit + (" · con posible refoliado" if refol else "")
        h.append('<h4 style="color:#1F3864;margin:12px 0 2px">2.%d  %s — %d %s · $%s</h4>' % (
            i, e(nombre), len(lst), "documento" if len(lst) == 1 else "documentos", miles(sum(float(x["r"][16] or 0) for x in lst))))
        h.append('<p style="margin:2px 0"><b>Qué se verificó</b></p><ul style="margin:0 0 4px">%s</ul>' % "".join("<li>%s</li>" % e(b) for b in verificado(it0["clase"], refol, per_global, it0["base"], per_inf)))
        h.append('<p style="margin:2px 0 6px"><b>Qué se solicita:</b> %s</p>' % e(it0["solic"]))
        h.append('<table border="1" cellpadding="4" cellspacing="0" width="100%%" style="border-collapse:collapse;font-size:9pt;border:1px solid #8a94a8">'
                 '<tr><th %s>N°</th><th %s>Folio</th><th %s>T</th><th %s align="left">Docto.</th><th %s align="left">Emisor</th><th %s align="left">Deudor garantía</th>'
                 '<th %s>F. término</th><th %s>Monto en pesos</th><th %s align="left">Antecedentes del documento</th></tr>' % ((TH,) * 9))
        for j, it in enumerate(lst, 1):
            r = it["r"]
            ant = []
            if it["clase"] == 5:                              # SIN DETALLE: el fundamento lo escribió la persona en la columna V
                ant.append("Fundamento: %s" % it["fund"])
            if it["refol"]:
                ant.append("En CUSTODIA: %s." % it["texto_refol"])
            if it["resto"]:
                ant.append("Obs. de arqueos: %s." % it["resto"])
            if it["solic"] != it0["solic"]:
                ant.append("Solicitud específica: %s" % it["solic"])
            ft = r[8]
            h.append('<tr valign="top"><td align="center">%d</td><td align="center"><b>%s</b></td><td align="center">%s</td><td>%s</td><td>%s</td><td>%s</td><td align="center" nowrap>%s</td><td align="right">$%s</td><td>%s</td></tr>'
                     % (j, e(txt(r[11])), e(txt(r[1])), e(txt(r[2])), e(txt(r[3])), e(txt(r[6])), ft.strftime("%d-%m-%Y") if isinstance(ft, dt.datetime) else "",
                        miles(float(r[16] or 0)), e(" ".join(ant)) if ant else "—"))
        h.append("</table>")
    h.append('<h3 style="color:#1F3864;margin:18px 0 4px">3. Respuesta</h3><p style="margin:0">Solicitamos responder por folio, indicando fecha y antecedente de respaldo. '
             'El detalle completo de cada documento (con su fundamento) va en el Excel adjunto.</p><p>Saludos cordiales,<br>Tesorería SERVIU Metropolitano</p></div>')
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
    cust, inc, pdev, hist, g, manual = cargar(libro, glob)
    calc = calcular(cust, inc, pdev, hist, g, periodo, manual)
    vig = [d for d in calc if d["vigente"]]
    listas = [d for d in vig if estado_x(d) == "LISTA"]
    per_inf, items, otros = elegir_para_informe(listas)
    asunto, cuerpo = informe(items, per_inf, periodo, corte, "10-12-2026")
    open(os.path.join(salida, "informe_garantias.html"), "w", encoding="utf-8").write(
        '<!doctype html><meta charset="utf-8"><body style="margin:0;background:#fff"><div style="width:860px;padding:16px">' + cuerpo + "</div></body>")
    res = {"asunto": asunto, "arqueo_del_informe": per_inf, "otros_arqueos_fuera": otros, "vigentes": len(vig), "listas": len(listas), "con_falta": [(txt(d["r"][11]), estado_x(d)) for d in vig if estado_x(d) != "LISTA"],
           "por_clase": collections.Counter(d["clase"] for d in vig), "refoliado": sum(1 for d in vig if d["refol"]),
           "fund_ejemplo": {txt(d["r"][11]): d["fund"] for d in vig[:6]}}
    json.dump(res, open(os.path.join(salida, "resumen.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    print(asunto); print("arqueo del informe:", per_inf, "· de otros arqueos (fuera):", otros); print("vigentes", len(vig), "listas", len(listas), "con falta", res["con_falta"], "refoliado", res["refoliado"], dict(res["por_clase"]))

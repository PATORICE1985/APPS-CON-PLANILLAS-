"""Genera el HTML de la «Estructura final y flujo mensual» desde cifras.json (calculadas con los datos reales). Uso: python3 -I generar.py cifras.json salida.html"""
import json, sys
c = json.load(open(sys.argv[1], encoding="utf-8"))
F = lambda v: format(v, ",").replace(",", ".")
M = lambda v: "$ " + F(round(v / 1e6)) + " millones"
CSS = """
@page{size:297mm 210mm;margin:0}*{box-sizing:border-box}html,body{margin:0;padding:0;background:#fff;font-family:Carlito,Calibri,'Segoe UI',Arial,sans-serif;color:#1F2A44}
.p{width:297mm;height:210mm;page-break-after:always;overflow:hidden;position:relative;padding:0 12mm}
.top{margin:0 -12mm 4mm;background:#1F3864;color:#fff;padding:3mm 12mm 2.5mm}.top h1{margin:0;font-size:19pt}.top div{font-size:9.5pt;color:#D9E2F3;margin-top:.5mm}
.ft{position:absolute;bottom:3mm;left:12mm;right:12mm;font-size:8pt;color:#7F7F7F;display:flex;justify-content:space-between}
h2{font-size:11.5pt;margin:2.2mm 0 1.2mm;color:#1F3864}
.row{display:flex;gap:4mm;align-items:stretch}.row>div{flex:1}
.box{border:1.6px solid #2F5597;background:#EEF3FB;border-radius:3mm;padding:2.4mm 3.4mm;font-size:9.4pt;line-height:1.25}
.box h3{margin:0 0 1mm;font-size:12.5pt;color:#1F3864}.big{font-size:17pt;font-weight:700;color:#1F3864;margin:1mm 0}
.verde{background:#E2EFDA;border-color:#70AD47}.amb{background:#FFF2CC;border-color:#BF9000}.rojo{background:#FFC7CE;border-color:#C00000}.gris{background:#F2F2F2;border-color:#A6A6A6}.you{background:#FFF9D6;border-color:#D6B656}
.ar{align-self:center;font-size:16pt;color:#44546A;flex:0 0 5mm;text-align:center}
.tag{display:inline-block;background:#375623;color:#fff;border-radius:2mm;padding:.2mm 1.8mm;font-size:8pt;font-weight:700}
table{border-collapse:collapse;width:100%;font-size:9.2pt}th{background:#1F3864;color:#fff;padding:1.6mm 2mm;text-align:left}td{border:1px solid #C9D3E6;padding:1mm 2mm;vertical-align:top}
.eq{font-size:14pt;font-weight:700;color:#1F3864;text-align:center;padding:2mm}.small{font-size:9pt;color:#44546A}
ol{margin:1mm 0 0 5mm;padding:0}li{margin:1mm 0}
.st{border-left:5px solid #2F5597;background:#F7F9FC;padding:2mm 3mm;margin:2mm 0;font-size:10pt;border-radius:0 2mm 2mm 0}.st b{color:#1F3864}.st.n{border-left-color:#375623;background:#E2EFDA}
"""
html = f"""<!doctype html><html lang="es"><head><meta charset="utf-8"><style>{CSS}</style></head><body>
<div class="p"><div class="top"><h1>ESTRUCTURA FINAL (v2) — dónde puede estar una boleta</h1>
<div>Propuesta para tu aprobación (todavía no construida). Cifras reales: CUSTODIA de octubre + 6 planillas de Garantías (2019-2026) + GLOBAL de noviembre. <b>La GLOBAL manda.</b></div></div>
<h2>Los cuatro lugares</h2>
<div class="row">
 <div class="box"><h3>EN CUSTODIA · cajas fuertes</h3><div class="big">{F(c['custodia_antes'])} → {F(c['custodia_despues'])}</div>
 Lo que la GLOBAL informa (certificado). Aquí queda anotado también el <b>N° de documento de devolución</b> de las que lo tienen.</div>
 <div class="ar">▶</div>
 <div class="box verde"><h3>PARA DEVOLUCIÓN · archivadores <span class="tag">HOJA NUEVA</span></h3><div class="big">0 → {F(c['para_dev'])}</div>
 Fuera de la caja, ordenadas por <b>RUT del deudor</b>: {c['n_rut']} RUT (hasta {c['max_por_rut']} boletas en un RUT). Se entregan <b>todas juntas</b>. Incluye la boleta <b>antigua</b> de una prórroga. {M(c['monto_para_dev'])}.</div>
 <div class="ar">▶</div>
 <div class="box gris"><h3>HISTORIAL BAJAS · ya salió</h3><div class="big">0 → {F(c['historial'])}</div>
 Retiradas, con N° de devolución, <b>quién retiró</b> y cuándo ({c['historial_tipos'].get('DEVOLUCIÓN',0)} devolución · {c['historial_tipos'].get('COBRO',0)} cobro · {c['historial_tipos'].get('PRÓRROGA',0)} prórroga). {M(c['monto_hist'])}.</div>
</div>
<div class="row" style="margin-top:3mm">
 <div class="box amb"><h3>COBRO y OTROS · salidas puntuales</h3>Hoy hay <b>{c['cobro_puntual']}</b> en cobro. Se sacan a pedido (cobro: se avisa a Garantías por correo; otros: solo una observación). Si no se cobran, <b>REINGRESAN</b>: vuelven a EN CUSTODIA y no aparecen como «para devolución».</div>
 <div class="box"><h3>Se quedan en CUSTODIA · {c['quedan_global']}</h3>Tienen N° en las planillas, pero la GLOBAL las informa (vienen certificadas): siguen en las cajas con su N° anotado hasta que Contabilidad las rebaje.</div>
 <div class="box rojo"><h3>Por verificar · {c['por_verificar']}</h3>N° dudoso y la GLOBAL ya no las informa: deberían estar fuera de custodia. Se miran físicamente (incluye el folio 802265).</div></div>
<h2>Cuadra con Contabilidad (GLOBAL de noviembre = {F(c['global_nov'])} folios)</h2>
<table><tr><th style="width:56%">La GLOBAL de noviembre se compone de…</th><th>Antes</th><th>Después</th></tr>
<tr><td>En CUSTODIA y en la GLOBAL</td><td>19.798</td><td><b>{F(c['custodia_en_global_despues'])}</b></td></tr>
<tr><td>En la GLOBAL y no en CUSTODIA (POR ARQUEAR, antes de la bitácora)</td><td>{F(c['por_arquear'])}</td><td><b>{F(c['por_arquear'])}</b></td></tr>
<tr><td><b>Suma</b></td><td><b>20.351</b></td><td><b>{F(c['custodia_en_global_despues']+c['por_arquear'])}</b></td></tr>
<tr><td>BAJAS (CUSTODIA que la GLOBAL ya no informa) — solo quedan las que no tienen N° o no están en las planillas</td><td>{F(c['bajas_antes'])}</td><td><b>{F(c['bajas_despues'])}</b></td></tr></table>
<div class="ft"><span>Control de Custodia de Garantías · Tesorería SERVIU Metropolitano</span><span>Estructura final prevista v2 · 1 de 2</span></div></div>

<div class="p"><div class="top"><h1>FLUJO (v2) — devolver a un cliente y cerrar el mes</h1><div>Lo nuevo está marcado en verde. Lo demás funciona como hoy.</div></div>
<div class="st n"><b>Desde INICIO — devolución a un cliente:</b> escribes el <b>RUT</b> → aparece todo lo <b>PARA DEVOLUCIÓN</b> de ese RUT, marcado → anotas quién retira (nombre, RUT y <b>en calidad de</b>: titular, representante o apoderado con poder) → <b>imprime el comprobante</b> para firmar (queda archivado) → las boletas quedan <b>RETIRADAS</b>.</div>
<div class="row">
<div><h2>Durante el mes</h2>
<div class="st n"><b>1 · Llega el correo de devolución</b> con su N°: sacas la boleta de la caja fuerte y la dejas en el archivador (físico). <b>REGISTRAR</b> → PARA DEVOLUCIÓN. El N° queda anotado en CUSTODIA.</div>
<div class="st n"><b>2 · Prórroga:</b> la boleta <b>nueva</b> entra a CUSTODIA vigente; la <b>antigua</b> sale de custodia y queda PARA DEVOLUCIÓN («reemplazada por folio …»), disponible cuando la persona venga. La prórroga queda archivada con la nueva.</div>
<div class="st n"><b>3 · Cobro y otros</b> (solicitudes puntuales): salen a pedido. Cobro: correo a Garantías «listo para retiro»; ~la mitad vuelve como <b>REINGRESO</b> y regresa a EN CUSTODIA. Otros: solo una observación.</div>
<div class="st"><b>4 · Ingresos y reingresos:</b> igual que hoy, en REGISTRAR. CUSTODIA no se toca en el mes.</div></div>
<div><h2>A fin de mes (con la GLOBAL ya rebajada)</h2>
<div class="st"><b>1 · CARGAR GLOBAL:</b> <b>la GLOBAL manda</b>: lo que viene certificado queda EN CUSTODIA; lo que no viene debe estar fuera (PARA DEVOLUCIÓN o COBRO). Lo registrado no aparece como baja.</div>
<div class="st"><b>2 · ARQUEAR</b> y <b>3 · CONSOLIDAR ARQUEO:</b> igual que hoy.</div>
<div class="st"><b>4 · REVISAR BAJAS:</b> quedan solo las anomalías (no viene en la GLOBAL y no hay devolución ni cobro registrado). Su N° se busca en las planillas de Garantías.</div>
<div class="st n"><b>5 · CERRAR MES:</b> lo registrado como devolución <b>sale de CUSTODIA a PARA DEVOLUCIÓN</b>; lo retirado <b>pasa a HISTORIAL</b>; los reingresos vuelven a CUSTODIA. Ahí cuadras con el informe de Contabilidad.</div></div></div>
<h2>Una sola vez: la carga inicial</h2>
<div class="box amb">Con las planillas de Garantías: <b>{F(c['para_dev'])}</b> boletas pasan a PARA DEVOLUCIÓN, <b>{c['cobro_puntual']}</b> a cobro, <b>{F(c['historial'])}</b> a HISTORIAL (CUSTODIA {F(c['custodia_antes'])} → {F(c['custodia_despues'])}; BAJAS {F(c['bajas_antes'])} → {F(c['bajas_despues'])}). A todas se les anota su N° de devolución. Quedan <b>{c['quedan_global']}</b> en CUSTODIA (la GLOBAL las informa) y <b>{c['por_verificar']}</b> por verificar.</div>
<div class="ft"><span>Control de Custodia de Garantías · Tesorería SERVIU Metropolitano</span><span>Estructura final prevista v2 · 2 de 2</span></div></div>
</body></html>"""
open(sys.argv[2], "w", encoding="utf-8").write(html)
print("ok")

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
<div class="p"><div class="top"><h1>ESTRUCTURA FINAL — custodia, archivadores e historial</h1>
<div>Propuesta para tu aprobación (todavía no construida). Cifras reales: CUSTODIA de octubre + planillas de Garantías + GLOBAL de noviembre. Regla: coincide → sale; no coincide → se queda.</div></div>
<h2>Los tres lugares donde puede estar una boleta</h2>
<div class="row">
 <div class="box"><h3>CUSTODIA · cajas fuertes</h3><div class="big">{F(c['custodia_antes'])} → {F(c['custodia_despues'])}</div>
 Lo que está físicamente en las cajas fuertes y Contabilidad informa. Sale de aquí todo lo que pasa a devolución. Quedan <b>{c['quedan']}</b> folios por revisar (el cruce no es confiable).</div>
 <div class="ar">▶</div>
 <div class="box verde"><h3>ENDOSADOS · archivadores <span class="tag">HOJA NUEVA</span></h3><div class="big">0 → {F(c['listos'])}</div>
 Estado <b>ENDOSADO LISTO PARA DEVOLUCIÓN</b>, fuera de la caja, firmada por la jefatura. Enumerados por <b>N° de devolución</b> ({c['n_listos']} N°, del {c['n_min']} al {c['n_max']}; hasta {c['mayor_n']} boletas en un mismo N°). Equivalen a {M(c['monto_listos'])}.</div>
 <div class="ar">▶</div>
 <div class="box gris"><h3>HISTORIAL BAJAS · ya salió</h3><div class="big">0 → {F(c['retiradas'])}</div>
 Devoluciones ya retiradas, con <b>N° de devolución, quién retiró y cuándo</b>. Hoy hay {F(c['retiradas'])} que Garantías ya registra como retiradas (nov-dic 2026) y siguen en tu CUSTODIA ({M(c['monto_ret'])}).</div>
</div>
<div class="small" style="margin:1.5mm 0">Camino normal: CUSTODIA → (al cerrar el mes, con su N°) → ENDOSADOS → (cuando el cliente retira) → HISTORIAL. Las {F(c['retiradas'])} ya retiradas pasan de CUSTODIA directo a HISTORIAL.</div>

<h2>Cuadra con Contabilidad (GLOBAL de noviembre = {F(c['global_nov'])} folios)</h2>
<table><tr><th style="width:52%">La GLOBAL de noviembre se compone de…</th><th>Antes</th><th>Después</th></tr>
<tr><td>En CUSTODIA y en la GLOBAL</td><td>19.798</td><td><b>{F(c['custodia_en_global_despues'])}</b></td></tr>
<tr><td>Endosados / retirados que la GLOBAL aún informa (Contabilidad debe rebajarlos) — lista de control</td><td>—</td><td><b>{F(c['aun'])}</b></td></tr>
<tr><td>En la GLOBAL y no en CUSTODIA (POR ARQUEAR, antes de la bitácora)</td><td>{F(c['por_arquear'])}</td><td><b>{F(c['por_arquear'])}</b></td></tr>
<tr><td><b>Suma</b></td><td><b>20.351</b></td><td><b>{F(c['custodia_en_global_despues']+c['aun']+c['por_arquear'])}</b></td></tr>
<tr><td>BAJAS (CUSTODIA que la GLOBAL ya no informa; quedan las que no tienen N° o no están en las planillas)</td><td>{F(c['bajas_antes'])}</td><td><b>{F(c['bajas_despues'])}</b></td></tr></table>

<h2>Hojas de la planilla</h2>
<table><tr><th style="width:17%">Hoja</th><th>Qué es</th></tr>
<tr><td><b>REGISTRAR</b> · <b>ENTREGAR</b></td><td>Día a día: llegó un correo (con su N°) · viene un cliente. Una devolución registrada queda <b>ENDOSADO LISTO PARA DEVOLUCIÓN</b>.</td></tr>
<tr><td><b>ENDOSADOS</b> <span class="tag">nueva</span></td><td>Lo que está en los archivadores. N° de devolución · folio · datos de la boleta · tipo (devolución, cobro, prórroga) · «Contabilidad aún lo informa» · N° de archivador (opcional).</td></tr>
<tr><td>CUSTODIA · HISTORIAL BAJAS</td><td>Cajas fuertes · lo que ya salió (HISTORIAL suma el N° de devolución).</td></tr>
<tr><td>MOVIMIENTOS · GLOBAL · POR ARQUEAR · BAJAS · INCIDENCIAS</td><td>Igual que hoy (bitácora del mes, base de Contabilidad y los pasos del fin de mes).</td></tr></table>
<div class="ft"><span>Control de Custodia de Garantías · Tesorería SERVIU Metropolitano</span><span>Estructura final prevista · 1 de 2</span></div></div>

<div class="p"><div class="top"><h1>FLUJO MENSUAL — cómo queda tu mes</h1><div>Lo nuevo está marcado en verde. Lo demás funciona como hoy.</div></div>
<div class="row">
<div><h2>Durante el mes (día a día)</h2>
<div class="st n"><b>1 · Llega el correo de devolución</b> de Garantías, con su N°. Tesorería desarchiva la boleta, la jefatura la firma y queda en el archivador, fuera de la caja fuerte. <b>(físico)</b></div>
<div class="st n"><b>2 · REGISTRAR:</b> Tipo DEVOLUCIÓN + N° + folios. La boleta queda <b>ENDOSADO LISTO PARA DEVOLUCIÓN</b>. Contabilidad la rebaja de la GLOBAL antes de enviarla.</div>
<div class="st n"><b>3 · ENTREGAR</b> cuando viene el cliente: buscas por N°, folio o RUT, anotas quién retira (nombre, RUT, fecha) y queda <b>RETIRADA</b>.</div>
<div class="st"><b>4 · Ingresos, cobros, prórrogas y reingresos:</b> igual que hoy, en REGISTRAR. CUSTODIA no se toca en el mes: todo queda en la bitácora.</div>
<div class="st"><b>5 · Boletas sin N°</b> (las antiguas): no se pueden endosar hasta tener su N°; quedan en BAJAS marcadas «sin N° de devolución (por regularizar)».</div></div>
<div><h2>A fin de mes (con la GLOBAL ya rebajada)</h2>
<div class="st"><b>1 · CARGAR GLOBAL:</b> cruza con CUSTODIA <b>y con ENDOSADOS</b>. Lo registrado como devolución queda explicado y no aparece como baja. <span class="tag">NUEVO</span> lista «endosados que Contabilidad aún informa».</div>
<div class="st"><b>2 · ARQUEAR:</b> se busca en las cajas solo lo que Contabilidad informa y no está en CUSTODIA.</div>
<div class="st"><b>3 · CONSOLIDAR ARQUEO.</b></div>
<div class="st"><b>4 · REVISAR BAJAS:</b> quedan solo las <b>anomalías</b>: salió de la GLOBAL y no hay devolución registrada. Su N° se busca en la planilla de Garantías.</div>
<div class="st n"><b>5 · CERRAR MES:</b> los endosados del mes <b>salen de CUSTODIA y pasan a ENDOSADOS</b>; las retiradas <b>salen de ENDOSADOS a HISTORIAL BAJAS</b> con su N°, quién y cuándo. Lo que sigue en el archivador queda abierto para el mes siguiente.</div></div></div>
<h2>Cuadratura de tres vías</h2>
<div class="row">
<div class="box"><h3>Contabilidad</h3>GLOBAL = CUSTODIA (cajas) + endosados que aún informa + por arquear.</div>
<div class="box"><h3>Físico: cajas fuertes</h3>Lo que hay en las cajas = CUSTODIA.</div>
<div class="box verde"><h3>Físico: archivadores</h3>Lo que hay en los archivadores = ENDOSADOS. Se revisa por N° de devolución.</div></div>
<h2>Una sola vez: la carga inicial</h2>
<div class="box amb">Con las planillas de Garantías se pasan a ENDOSADOS las <b>{F(c['listos'])}</b> boletas listas para devolución y a HISTORIAL las <b>{F(c['retiradas'])}</b> ya retiradas (CUSTODIA {F(c['custodia_antes'])} → {F(c['custodia_despues'])}); quedan <b>{c['quedan']}</b> por revisar. Con las planillas de 2023 y 2024 se suman las que hoy no calzan.</div>
<div class="ft"><span>Control de Custodia de Garantías · Tesorería SERVIU Metropolitano</span><span>Estructura final prevista · 2 de 2</span></div></div>
</body></html>"""
open(sys.argv[2], "w", encoding="utf-8").write(html)
print("ok")

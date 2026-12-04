"""Flujo simple para el equipo (Control de Custodia de Garantías v6.3): 3 páginas A4 horizontales.
Genera flujo_simple.html; luego:  node render.js flujo_simple.html SALIDA FLUJO_SIMPLE_PARA_EL_EQUIPO.pdf
Todo el contenido sale de lo que hace la planilla v6.3 (ver salida/MANUAL.md); no lleva datos reales."""
import sys

CSS = """
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'Segoe UI',Calibri,Arial,sans-serif;color:#1F2937;background:#fff}
.p{width:297mm;height:210mm;padding:11mm 13mm 9mm;position:relative;overflow:hidden;page-break-after:always;background:#fff}
.p:last-child{page-break-after:auto}
h1{font-size:26.2px;color:#1F3864;letter-spacing:.2px}
.sub{font-size:14.2px;color:#4B5563;margin:3px 0 10px}
.pie{position:absolute;left:13mm;right:13mm;bottom:6mm;font-size:11.1px;color:#6B7280;display:flex;justify-content:space-between;border-top:1px solid #E5E7EB;padding-top:4px}
.lugares{display:flex;align-items:stretch;gap:0;margin-top:6px}
.lug{flex:1;border-radius:12px;padding:12px 14px;border:2.5px solid}
.lug h2{font-size:20.0px;margin-bottom:2px}
.lug .q{font-size:13.1px;font-weight:600;margin-bottom:6px;opacity:.9}
.lug ul{margin-left:16px;font-size:13.1px;line-height:1.42}
.c1{background:#EAF2FB;border-color:#2F5597;color:#1F3864}
.c2{background:#FFF4DB;border-color:#C98A00;color:#7A5200}
.c3{background:#EEF0F3;border-color:#6B7280;color:#374151}
.flecha{width:112px;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;font-size:12.1px;line-height:1.25;padding:0 4px}
.flecha b{display:block;font-size:13.1px;color:#1F3864}
.flecha .ar{font-size:31.5px;line-height:1;color:#1F3864;margin:3px 0}
.fila2{display:flex;gap:12px;margin-top:11px}
.caja{border:1.5px solid #D1D5DB;border-radius:10px;padding:9px 12px;font-size:13.1px;line-height:1.42;background:#FAFAFA}
.caja h3{font-size:14.7px;color:#1F3864;margin-bottom:3px}
.reg{background:#FDEDEE;border-color:#C0392B}
.reg h3{color:#9B1C1C}
.ok{background:#E8F5E9;border-color:#2E7D32}.ok h3{color:#1B5E20}
.btn{display:inline-block;background:#1F3864;color:#fff;border-radius:6px;padding:1px 8px;font-size:12.1px;font-weight:700;white-space:nowrap}
.btn.am{background:#C98A00}
.inp{display:inline-block;background:#FFF2B3;border:1px solid #D4B106;border-radius:4px;padding:0 6px;font-size:12.1px}
.cols{display:flex;gap:16px;margin-top:6px}
.col{flex:1}
.cab{border-radius:10px 10px 0 0;color:#fff;padding:7px 12px;font-size:16.8px;font-weight:700}
.cab small{display:block;font-weight:400;font-size:12.6px;opacity:.95}
.az{background:#2F5597}.na{background:#C98A00}.ve{background:#2E7D32}
.pasos{border:2px solid;border-top:none;border-radius:0 0 10px 10px;padding:8px 10px 6px}
.paso{display:flex;gap:9px;margin-bottom:7px;font-size:13.7px;line-height:1.35}
.n{flex:0 0 25px;height:25px;border-radius:50%;background:#1F3864;color:#fff;font-weight:700;display:flex;align-items:center;justify-content:center;font-size:14.2px}
table{border-collapse:collapse;width:100%;font-size:12.6px;margin-top:4px}
td,th{border:1px solid #D1D5DB;padding:4px 7px;text-align:left;vertical-align:top;line-height:1.3}
th{background:#1F3864;color:#fff;font-size:12.1px}
tr:nth-child(even) td{background:#F5F7FA}
.tag{display:inline-block;padding:0 7px;border-radius:9px;font-weight:700;font-size:11.5px;color:#fff}
.t1{background:#2F5597}.t2{background:#C98A00}.t3{background:#6B7280}
.cinta{display:flex;align-items:stretch;gap:0;margin-top:6px}
.cinta .s{flex:1;background:#EAF2FB;border:2px solid #2F5597;padding:8px 9px;font-size:13.1px;line-height:1.35;border-radius:10px;position:relative}
.cinta .s .tit{display:block;font-size:15.7px;font-weight:700;color:#1F3864;margin-bottom:4px}
.cinta .f{flex:0 0 22px;display:flex;align-items:center;justify-content:center;font-size:21.0px;color:#1F3864;font-weight:700}
.mapa{display:flex;gap:14px;margin-top:4px}
.mapa .g{flex:1}.mapa .gt{font-size:12.1px;font-weight:700;color:#4B5563;margin-bottom:4px;text-transform:uppercase;letter-spacing:.3px}
.h{display:inline-block;border-radius:6px;padding:3px 9px;margin:0 5px 5px 0;font-size:12.6px;font-weight:700;color:#fff}
.h.am{background:#C98A00}.h.az2{background:#2F5597}.h.gr{background:#6B7280}
.regla{font-size:14.2px;line-height:1.4;margin:5px 0}
.regla b{color:#9B1C1C}
"""

def pagina1():
    return """
<div class="p">
 <h1>1 · LA IDEA: cada boleta está en UN solo lugar</h1>
 <div class="sub">Control de Custodia de Garantías · Tesorería SERVIU Metropolitano</div>
 <div class="lugares">
  <div class="lug c1"><h2>EN CUSTODIA</h2><div class="q">Las cajas fuertes</div>
    <ul><li>Lo que físicamente está guardado</li><li>Se cuenta contra la GLOBAL de Contabilidad</li><li>Hoja: <b>CUSTODIA</b></li></ul></div>
  <div class="flecha"><b>Llega correo de DEVOLUCIÓN</b><span class="ar">➜</span>la boleta sale <u>ese mismo día</u></div>
  <div class="lug c2"><h2>PARA DEVOLUCIÓN</h2><div class="q">Archivadores, ordenados por RUT</div>
    <ul><li>Ya no está en las cajas; espera al cliente</li><li>Se entrega <b>todo junto</b> por RUT</li><li>Hoja: <b>PARA DEVOLUCIÓN</b></li></ul></div>
  <div class="flecha"><b>Viene el cliente</b><span class="ar">➜</span>ENTREGAR + comprobante firmado</div>
  <div class="lug c3"><h2>HISTORIAL BAJAS</h2><div class="q">Ya salió de custodia</div>
    <ul><li>Motivo, fecha, quién retiró y en calidad de qué</li><li>Queda el registro de cada salida</li><li>Hoja: <b>HISTORIAL BAJAS</b></li></ul></div>
 </div>

 <div class="fila2">
  <div class="caja" style="flex:1"><h3>Otras entradas y salidas</h3>
   <table>
    <tr><th style="width:21%">Llega este correo</th><th style="width:30%">La boleta…</th><th>Cuándo</th></tr>
    <tr><td><span class="tag t1">INGRESO</span></td><td>entra a <b>CUSTODIA</b></td><td>Al <b>CERRAR MES</b> (con los datos de la GLOBAL)</td></tr>
    <tr><td><span class="tag t3">COBRO</span></td><td>pasa a <b>HISTORIAL BAJAS</b> (motivo COBRO)</td><td>Apenas lo registras</td></tr>
    <tr><td><span class="tag t3">OTROS</span></td><td>pasa a <b>HISTORIAL BAJAS</b> (la observación es obligatoria)</td><td>Apenas lo registras</td></tr>
    <tr><td><span class="tag t2">PRÓRROGA</span></td><td>la <b>antigua</b> sale PARA DEVOLUCIÓN; la <b>nueva</b> entra a CUSTODIA</td><td>La antigua ya; la nueva al CERRAR MES</td></tr>
    <tr><td><span class="tag t1">REINGRESO</span></td><td>vuelve a <b>CUSTODIA</b> (también sirve para corregir un error)</td><td>Desde PARA DEVOLUCIÓN: ya · desde el historial: al CERRAR MES</td></tr>
   </table></div>
  <div style="flex:0 0 330px;display:flex;flex-direction:column;gap:9px">
   <div class="caja reg"><h3>REGLA DE ORO</h3>
    <div style="font-size:14.7px;line-height:1.4">Una boleta sale de custodia <b>solo cuando llega el correo de Garantías</b> y se registra en la planilla.<br><br><b>La GLOBAL manda:</b> si Contabilidad y la planilla no coinciden, se revisa en el cierre del mes.</div></div>
   <div class="caja ok"><h3>Siempre cuadra</h3>
    <div style="font-size:13.7px;line-height:1.4">CUSTODIA + PARA DEVOLUCIÓN + salidas registradas + POR ARQUEAR + incidencias = <b>GLOBAL</b> (INICIO lo muestra con las tarjetas y el sello <b>CUADRA</b> en verde).</div></div>
  </div>
 </div>
 <div class="caja" style="margin-top:12px"><h3>Las hojas del libro, en el orden de las pestañas</h3>
  <div class="mapa">
   <div class="g"><div class="gt">Trabajo diario</div><span class="h am">INICIO</span><span class="h am">REGISTRAR</span><span class="h am">ENTREGAR</span></div>
   <div class="g"><div class="gt">Dónde están las boletas</div><span class="h az2">PARA DEVOLUCIÓN</span><span class="h az2">CUSTODIA</span><span class="h az2">HISTORIAL BAJAS</span></div>
   <div class="g"><div class="gt">Consultar</div><span class="h gr">MOVIMIENTOS</span><span class="h gr">INFORMES</span></div>
   <div class="g"><div class="gt">Cruce de fin de mes</div><span class="h gr">POR ARQUEAR</span><span class="h gr">INCIDENCIAS</span><span class="h gr">BAJAS</span><span class="h gr">GLOBAL</span></div>
  </div></div>
 <div class="pie"><span>Control de Custodia de Garantías · v6.1</span><span>Página 1 de 3</span></div>
</div>"""

def pagina2():
    return """
<div class="p">
 <h1>2 · EL DÍA A DÍA: dos situaciones, dos pantallas</h1>
 <div class="sub">Todo se hace con los botones de <b>INICIO</b> (zona <b>DÍA A DÍA</b>). Las celdas amarillas, dentro de REGISTRAR y ENTREGAR, son las que escribes tú.</div>
 <div class="cols">
  <div class="col">
   <div class="cab az">📧 LLEGÓ UN CORREO DE GARANTÍAS<small>Botón <span class="btn" style="background:#fff;color:#1F3864">REGISTRAR</span> de INICIO</small></div>
   <div class="pasos" style="border-color:#2F5597">
    <div class="paso"><span class="n">1</span><div>Elige el <b>Tipo</b> (ingreso, devolución, cobro, prórroga, reingreso u otros). Anota el <b>N° del documento</b> y la <b>fecha del correo</b> <u>una sola vez</u>.</div></div>
    <div class="paso"><span class="n">2</span><div><b>Pega o escribe los folios</b> en la columna A. Al lado aparecen emisor, deudor, RUT y monto.</div></div>
    <div class="paso"><span class="n">3</span><div>Presiona <span class="btn">REVISAR</span>: cada fila dice <b>qué pasará</b> y si está <b style="color:#1B5E20">OK</b>, tiene un <b style="color:#C98A00">AVISO</b> o un <b style="color:#9B1C1C">ERROR</b>. No guarda nada.</div></div>
    <div class="paso"><span class="n">4</span><div>Presiona <span class="btn">REGISTRAR LOS OK</span> y confirma. Las filas con error <b>quedan en la hoja con su motivo</b>: las corriges y repites.</div></div>
    <div style="font-size:13.1px;background:#EAF2FB;border-radius:8px;padding:6px 9px;margin-top:3px">✔ La boleta cambia de lugar <b>ahora</b> (excepto ingresos y prórroga nueva: al cerrar el mes).</div>
   </div>
  </div>
  <div class="col">
   <div class="cab na">🧑 ENTREGAR BOLETAS AL CLIENTE<small>Botón <span class="btn" style="background:#fff;color:#7A5200">ENTREGAR</span> de INICIO</small></div>
   <div class="pasos" style="border-color:#C98A00">
    <div class="paso"><span class="n" style="background:#C98A00">1</span><div>En ENTREGAR escribe el <b>RUT del deudor</b> <span class="inp">76.123.456-7</span> y presiona <span class="btn am">BUSCAR</span>. (También sirve un folio o el N° de devolución.) <i>RUT de ejemplo.</i></div></div>
    <div class="paso"><span class="n" style="background:#C98A00">2</span><div>Aparece <b>todo lo que ese RUT tiene PARA DEVOLUCIÓN, ya marcado «SÍ»</b>. Cambia a <b>NO</b> lo que no se lleva.</div></div>
    <div class="paso"><span class="n" style="background:#C98A00">3</span><div>Anota <b>quién retira</b> (nombre y RUT), <b>en calidad de</b> (titular, representante legal, apoderado) y la fecha (propone «hoy»).</div></div>
    <div class="paso"><span class="n" style="background:#C98A00">4</span><div>Presiona <span class="btn am">REGISTRAR ENTREGA</span> y confirma. <b>Imprime el comprobante</b>, que firma quien retira.</div></div>
    <div style="font-size:13.1px;background:#FFF4DB;border-radius:8px;padding:6px 9px;margin-top:3px">✔ Las boletas pasan a <b>HISTORIAL BAJAS</b> con quién retiró y cuándo. ¿Se perdió el comprobante? <span class="btn am">REIMPRIMIR COMPROBANTE</span>.</div>
    <div style="font-size:13.1px;background:#FDEDEE;border-radius:8px;padding:6px 9px;margin-top:6px">¿Dice <b>«No hay boletas PARA DEVOLUCIÓN con el RUT…»</b>? Falta registrar el correo de devolución en REGISTRAR. <b>Sin correo no se entrega.</b></div>
   </div>
  </div>
 </div>

 <div class="fila2" style="margin-top:12px">
  <div class="caja" style="flex:1"><h3>Si te equivocas</h3>
   <table>
    <tr><th>Qué pasó</th><th>Qué haces</th></tr>
    <tr><td>Registré una <b>devolución, cobro u otros</b> que no era</td><td>Registra un <span class="tag t1">REINGRESO</span> del folio: vuelve a CUSTODIA (desde PARA DEVOLUCIÓN, al instante; desde el historial, al CERRAR MES).</td></tr>
    <tr><td>Registré un <b>ingreso</b> equivocado (aún no cierro el mes)</td><td>En MOVIMIENTOS, clic en la fila y <span class="btn">ANULAR FILA</span>.</td></tr>
    <tr><td>No sé <b>dónde está</b> un folio</td><td><span class="btn">BUSCAR FOLIO</span> (está en todas las hojas): dice en cuál está y su estado.</td></tr>
   </table></div>
  <div class="caja" style="flex:0 0 330px"><h3>Colores de la planilla</h3>
   <div style="font-size:13.1px;line-height:1.6"><span class="inp">AMARILLO</span> lo escribes tú<br>
   <span style="background:#E8F0FA;padding:0 6px;border-radius:4px">AZUL / BLANCO</span> lo llena la planilla<br>
   <b style="color:#1B5E20">VERDE</b> OK · <b style="color:#9B1C1C">ROJO</b> error o revisar · <b style="color:#C98A00">ÁMBAR</b> pendiente</div></div>
 </div>
 <div class="pie"><span>Control de Custodia de Garantías · v6.1</span><span>Página 2 de 3</span></div>
</div>"""

def pagina3():
    return """
<div class="p">
 <h1>3 · FIN DE MES: cinco pasos, siempre en orden</h1>
 <div class="sub">Cuando llega la GLOBAL de Contabilidad. En la zona <b>ARQUEO Y CIERRE DE MES</b> de INICIO, junto a cada botón, aparece si su paso está <b>LISTO</b> o <b>PENDIENTE</b>; arriba dice cuál es el <b>SIGUIENTE PASO</b>.</div>
 <div class="cinta">
  <div class="s"><span class="tit">1 · CARGAR GLOBAL</span>Elige el Excel de Contabilidad e indica el período. Se cruza por folio y arma solo la lista <b>POR ARQUEAR</b>.</div><div class="f">➜</div>
  <div class="s"><span class="tit">2 · ARQUEAR</span>En las cajas, marca cada documento: <b>ENCONTRADO</b> o <b>NO ENCONTRADO</b>. Se puede hacer por partes (IMPRIMIR LISTA).</div><div class="f">➜</div>
  <div class="s"><span class="tit">3 · CONSOLIDAR</span>Los encontrados pasan a CUSTODIA; los no encontrados quedan en <b>INCIDENCIAS</b>.</div><div class="f">➜</div>
  <div class="s"><span class="tit">4 · REVISAR BAJAS</span>Lo que Contabilidad ya no informa y ningún correo explica: eliges el motivo y <b>PROCESAR BAJAS</b>.</div><div class="f">➜</div>
  <div class="s" style="background:#E8F5E9;border-color:#2E7D32"><span class="tit" style="color:#1B5E20">5 · CERRAR MES</span>Entran los ingresos y prórrogas nuevas; se guarda la <b>foto mensual</b> de las cifras.</div>
 </div>
 <div class="regla" style="margin-top:8px">🛡 Antes de cargar, consolidar, dar de baja o cerrar —y en el primer registro o entrega del día— la planilla guarda sola una <b>copia de respaldo</b> (carpeta <i>Respaldos</i>). Si no puede, <b>no sigue</b>.</div>

 <div class="fila2">
  <div class="caja" style="flex:1.1"><h3>📊 INFORMES (botón en INICIO)</h3>
   <table>
    <tr><th>Qué necesitas</th><th>Dónde está</th></tr>
    <tr><td>Cuántas boletas y qué monto hay en custodia; por producto</td><td>INFORMES · bloques 1 y 2</td></tr>
    <tr><td>Qué vence (vencidas, 30, 60, 90, 180 días…)</td><td>INFORMES · bloque 3</td></tr>
    <tr><td>Cuánto se devolvió, cobró, prorrogó (mes y total)</td><td>INFORMES · bloque 4</td></tr>
    <tr><td>Qué hay PARA DEVOLUCIÓN, por RUT</td><td>Hoja PARA DEVOLUCIÓN · INFORMES bloque 7</td></tr>
    <tr><td>Boletas enviadas a cobro y devueltas</td><td>HISTORIAL BAJAS (filtra por motivo)</td></tr>
    <tr><td>Incidencias (no encontradas)</td><td>Hoja INCIDENCIAS</td></tr>
    <tr><td>Cómo evoluciona mes a mes</td><td>INFORMES · bloque 8 (se guarda al CERRAR MES)</td></tr>
   </table>
   <div style="font-size:12.6px;margin-top:5px"><span class="btn">ACTUALIZAR INFORMES</span> recalcula con los datos de hoy · <span class="btn">IMPRIMIR</span> saca la hoja.</div></div>
  <div style="flex:0 0 300px;display:flex;flex-direction:column;gap:9px">
   <div class="caja reg"><h3>Cinco cosas que NO se hacen</h3>
    <div style="font-size:13.1px;line-height:1.45">✗ Sacar una boleta de las cajas <b>sin correo</b> de Garantías<br>✗ Escribir a mano en la bitácora o la GLOBAL<br>✗ Entregar sin anotar <b>quién retira</b> y su RUT<br>✗ Inventar una fecha o un dato que no está en la planilla<br>✗ Saltarse un paso del cierre</div></div>
   <div class="caja ok"><h3>¿Algo falla?</h3>
    <div style="font-size:13.1px;line-height:1.4">Los mensajes dicen el <b>paso</b> en que falló. Saca un pantallazo y avisa: se puede volver atrás con el respaldo.</div></div>
  </div>
 </div>
 <div class="pie"><span>Control de Custodia de Garantías · v6.1</span><span>Página 3 de 3</span></div>
</div>"""

def main(salida):
    html = "<!doctype html><html lang='es'><head><meta charset='utf-8'><title>Flujo simple — Control de Custodia de Garantías</title><style>%s</style></head><body>%s%s%s</body></html>" % (CSS, pagina1(), pagina2(), pagina3())
    open(salida, "w", encoding="utf-8").write(html)
    print("escrito", salida)

if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "flujo_simple.html")

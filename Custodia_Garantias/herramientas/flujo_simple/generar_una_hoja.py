"""Flujo del proceso en UNA hoja A4 horizontal (Control de Custodia de Garantías v6.3).
Genera flujo_una_hoja.html; luego:  node render.js flujo_una_hoja.html SALIDA_DIR FLUJO_UNA_HOJA.pdf
Todo sale de lo que hace la planilla (ver salida/MANUAL.md); no lleva datos reales.
Idea: solo lo que NO es obvio: dónde está cada boleta, las tres situaciones (correo · cliente · GLOBAL del mes),
sus bifurcaciones y qué hacer si te equivocas."""
import sys

from generar import CSS as CSS_BASE

CSS_EXTRA = """
.p{padding:6mm 11mm 6mm}
.top{display:flex;justify-content:space-between;align-items:flex-end;border-bottom:3px solid #1F3864;padding-bottom:4px}
.top h1{font-size:24px;letter-spacing:.2px}
.top .lema{font-size:15px;font-weight:700;color:#9B1C1C;background:#FDEDEE;border:1.5px solid #C0392B;border-radius:8px;padding:3px 11px}
.mapa-svg{display:block;margin:3px 0 0}
.tres{display:flex;gap:12px;margin-top:2px}
.sit{flex:1;border:2px solid;border-radius:11px;overflow:hidden;background:#fff}
.sit .ca{color:#fff;padding:5px 10px;font-size:15.5px;font-weight:800;line-height:1.15}
.sit .ca small{display:block;font-size:11.8px;font-weight:500;opacity:.95;margin-top:1px}
.sit .cu{padding:6px 9px 5px}
.st{border:1.5px solid #CBD5E1;border-radius:7px;background:#F8FAFC;padding:3px 8px;font-size:12.8px;line-height:1.28;text-align:left}
.st b{color:#1F3864}
.fl{height:11px;text-align:center;font-size:11px;line-height:11px;color:#64748B}
.dec{border:2px solid #C98A00;background:#FFF4DB;border-radius:20px;text-align:center;padding:3px 8px;font-size:13px;font-weight:800;color:#7A5200}
.ram{display:flex;gap:6px;margin-top:3px}
.ram>div{flex:1;border-radius:7px;padding:4px 7px;font-size:12.4px;line-height:1.27}
.ram .si{background:#E8F5E9;border:1.5px solid #2E7D32}
.ram .no{background:#FDEDEE;border:1.5px solid #C0392B}
.ram b.t{display:block;font-size:11.5px;letter-spacing:.3px}
.ram .si b.t{color:#1B5E20}.ram .no b.t{color:#9B1C1C}
.btn{font-size:11.8px}
.st .sm{font-size:11px;line-height:1.25;color:#475569;margin-top:2px}
.nota{font-size:11.8px;line-height:1.25;color:#475569;margin-top:4px}
.abajo{display:flex;gap:11px;margin-top:7px}
.abajo .caja{flex:1;padding:5px 10px;font-size:12.3px;line-height:1.34}
.abajo .caja h3{font-size:13.6px;margin-bottom:2px}
.sem{display:inline-block;width:11px;height:11px;border-radius:50%;vertical-align:-1px;margin-right:3px}
.pie{bottom:3mm}
"""


def mapa_svg():
    # Tres lugares y las flechas con el motivo de cada cambio (viewBox 1047 x 176)
    def caja(x, color_borde, color_fondo, color_texto, titulo, sub, l1, l2):
        c = x + 112
        return (
            '<rect x="%d" y="54" width="224" height="74" rx="12" fill="%s" stroke="%s" stroke-width="3"/>'
            '<text x="%d" y="76" text-anchor="middle" font-size="19" font-weight="800" fill="%s">%s</text>'
            '<text x="%d" y="93" text-anchor="middle" font-size="13" font-weight="700" fill="%s">%s</text>'
            '<text x="%d" y="108" text-anchor="middle" font-size="12.2" fill="%s">%s</text>'
            '<text x="%d" y="121" text-anchor="middle" font-size="12.2" fill="%s">%s</text>'
            % (x, color_fondo, color_borde, c, color_texto, titulo, c, color_texto, sub, c, color_texto, l1, c, color_texto, l2))

    def flecha(x1, x2, y, color, texto1, texto2, tag):
        cx = (x1 + x2) / 2
        return (
            '<line x1="%d" y1="%d" x2="%d" y2="%d" stroke="%s" stroke-width="3.2" marker-end="url(#pta)"/>'
            '<text x="%d" y="%d" text-anchor="middle" font-size="12.6" font-weight="700" fill="%s">%s</text>'
            '<text x="%d" y="%d" text-anchor="middle" font-size="12.6" fill="%s">%s</text>'
            '<text x="%d" y="%d" text-anchor="middle" font-size="11.6" font-weight="800" fill="%s">%s</text>'
            % (x1 + 6, y, x2 - 6, y, color, cx, y - 26, color, texto1, cx, y - 11, color, texto2, cx, y + 19, color, tag))

    s = ['<svg class="mapa-svg" viewBox="0 0 1047 166" width="100%" xmlns="http://www.w3.org/2000/svg" font-family="Segoe UI, Calibri, Arial, sans-serif">',
         '<defs><marker id="pta" markerUnits="userSpaceOnUse" markerWidth="13" markerHeight="13" refX="11" refY="6.5" orient="auto"><path d="M0,0 L13,6.5 L0,13 z" fill="#1F3864"/></marker></defs>',
         '<text x="15" y="14" font-size="12.6" font-weight="800" fill="#4B5563" letter-spacing=".4">DÓNDE ESTÁ CADA BOLETA (siempre en UN solo lugar) Y QUÉ LA MUEVE</text>']
    s.append(caja(15, "#2F5597", "#EAF2FB", "#1F3864", "EN CUSTODIA", "las cajas fuertes", "se cuenta contra la GLOBAL", "hoja CUSTODIA"))
    s.append(caja(411, "#C98A00", "#FFF4DB", "#7A5200", "PARA DEVOLUCIÓN", "archivadores, por RUT", "espera al cliente", "hoja PARA DEVOLUCIÓN"))
    s.append(caja(807, "#6B7280", "#EEF0F3", "#374151", "HISTORIAL BAJAS", "ya salió de custodia", "retirada, cobrada u otro motivo", "hoja HISTORIAL BAJAS"))
    s.append(flecha(239, 411, 90, "#1F3864", "correo DEVOLUCIÓN", "o PRÓRROGA (la antigua)", "AL REGISTRAR"))
    s.append(flecha(635, 807, 90, "#1F3864", "viene el cliente", "y retira todo junto", "AL ENTREGAR"))
    # ingreso: entra a custodia desde arriba (punteada: espera al cierre del mes)
    s.append('<line x1="127" y1="22" x2="127" y2="50" stroke="#1F3864" stroke-width="3.2" stroke-dasharray="7 5" marker-end="url(#pta)"/>'
             '<text x="142" y="34" font-size="12.6" font-weight="700" fill="#1F3864">correo INGRESO · PRÓRROGA (la nueva) · REINGRESO desde el historial</text>'
             '<text x="142" y="48" font-size="11.6" font-weight="800" fill="#1F3864">AL CERRAR EL MES</text>')
    # cobro / otros: de custodia directo al historial
    s.append('<path d="M127 128 V152 H919 V132" fill="none" stroke="#1F3864" stroke-width="3.2" marker-end="url(#pta)"/>'
             '<rect x="385" y="138" width="276" height="28" rx="6" fill="#fff"/>'
             '<text x="523" y="151" text-anchor="middle" font-size="12.6" font-weight="700" fill="#1F3864">correo COBRO u OTROS (sale directo)</text>'
             '<text x="523" y="164" text-anchor="middle" font-size="11.6" font-weight="800" fill="#1F3864">AL REGISTRAR</text>')
    s.append("</svg>")
    return "".join(s)


def columna_correo():
    return """
<div class="sit" style="border-color:#2F5597">
 <div class="ca az">① LLEGÓ UN CORREO DE GARANTÍAS<small>desde INICIO, botón <b>REGISTRAR</b></small></div>
 <div class="cu">
  <div class="st"><b>Tipo</b> + <b>N°</b> del documento + <b>fecha</b> <span style="color:#64748B">(1 sola vez)</span></div>
  <div class="fl">▼</div>
  <div class="st"><b>Pega los folios</b> en la columna A
   <div class="sm"><b>PRÓRROGA:</b> el nuevo en A y el <b>antiguo en B</b> · <b>OTROS:</b> la Observación es obligatoria</div></div>
  <div class="fl">▼</div>
  <div class="st"><span class="btn">REGISTRAR LOS OK</span> → <b>confirma</b></div>
  <div class="fl">▼</div>
  <div class="dec">¿La hoja quedó vacía?</div>
  <div class="ram">
   <div class="si"><b class="t">SÍ</b>Listo. Las <b>salidas ya se movieron</b>; el <b>INGRESO</b> entra al CERRAR MES.</div>
   <div class="no"><b class="t">NO</b>Quedan las filas con <b>ERROR</b> y su motivo. Corrígelas y repite.</div>
  </div>
  <div class="nota">¿Dudas? <span class="btn">REVISAR</span> muestra qué pasará y no guarda nada. Un <b style="color:#C98A00">AVISO</b> ámbar se registra igual: léelo.</div>
 </div>
</div>"""


def columna_cliente():
    return """
<div class="sit" style="border-color:#C98A00">
 <div class="ca na">② VIENE EL CLIENTE A RETIRAR<small>desde INICIO, botón <b>ENTREGAR</b></small></div>
 <div class="cu">
  <div class="st"><b>RUT del deudor</b> <span style="color:#64748B">(o folio)</span> → <span class="btn am">BUSCAR</span></div>
  <div class="fl">▼</div>
  <div class="dec">¿Aparecen sus boletas?</div>
  <div class="ram">
   <div class="si"><b class="t">SÍ</b>Vienen en <b>«SÍ»</b>. Pon <b>NO</b> a la que no se lleva.</div>
   <div class="no"><b class="t">NO</b><b>Falta el correo en ①</b> (o el RUT está mal).</div>
  </div>
  <div class="fl">▼</div>
  <div class="st"><b>Quién retira</b>: nombre, RUT y <b>en calidad de</b></div>
  <div class="fl">▼</div>
  <div class="st"><span class="btn am">REGISTRAR ENTREGA</span> → <b>confirma</b> e imprime el <b>comprobante</b>; lo firma quien retira</div>
  <div class="nota">Las boletas pasan solas a <b>HISTORIAL BAJAS</b>. ¿Comprobante perdido? <span class="btn am">REIMPRIMIR COMPROBANTE</span></div>
 </div>
</div>"""


def columna_global():
    return """
<div class="sit" style="border-color:#2E7D32">
 <div class="ca ve">③ LLEGÓ LA GLOBAL · una vez al mes<small>zona <b>ARQUEO Y CIERRE DE MES</b> de INICIO · en orden</small></div>
 <div class="cu">
  <div class="st"><b>1 · CARGAR GLOBAL</b> <span style="color:#64748B">(Excel de Contabilidad)</span></div>
  <div class="fl">▼</div>
  <div class="st"><b>2 · ARQUEAR</b> → <b>ENCONTRADO</b> / <b>NO ENCONTRADO</b></div>
  <div class="fl">▼</div>
  <div class="st"><b>3 · CONSOLIDAR ARQUEO</b> <span style="color:#64748B">(no encontrados → INCIDENCIAS)</span></div>
  <div class="fl">▼</div>
  <div class="st"><b>4 · REVISAR BAJAS</b> → motivo y <b>PROCESAR</b></div>
  <div class="fl">▼</div>
  <div class="dec">¿Los pasos 1 a 4 dicen LISTO?</div>
  <div class="ram">
   <div class="si"><b class="t">SÍ</b><b>5 · CERRAR MES</b>: entran los ingresos.</div>
   <div class="no"><b class="t">NO</b>Haz lo que diga <b>SIGUIENTE PASO</b> en INICIO.</div>
  </div>
  <div class="nota">No deja cerrar si hay filas con <b>ERROR</b> en la bitácora. Un ingreso entra solo si la GLOBAL ya lo informa.</div>
 </div>
</div>"""


def abajo():
    return """
<div class="abajo">
 <div class="caja reg"><h3>🚫 LO QUE NUNCA SE HACE</h3>
  ✗ Sacar una boleta <b>sin el correo</b> de Garantías<br>
  ✗ Entregar sin anotar <b>quién retira</b> y su RUT<br>
  ✗ Tocar a mano bitácora, GLOBAL o cifras <span style="color:#6B7280">(protegidas)</span><br>
  ✗ Cerrar el mes con pasos <b>PENDIENTES</b></div>
 <div class="caja"><h3>🚦 SEMÁFORO DE LAS FILAS</h3>
  <span class="sem" style="background:#2E7D32"></span><b>OK</b>: se registra.<br>
  <span class="sem" style="background:#C98A00"></span><b>AVISO</b>: se registra; lee qué avisa.<br>
  <span class="sem" style="background:#C0392B"></span><b>ERROR</b>: <b>no</b> se registra; la fila dice por qué. Corrígela, no insistas con el botón.</div>
 <div class="caja ok"><h3>🔧 ME EQUIVOQUÉ / ALGO FALLA</h3>
  <b>Salida mal registrada</b> → <b>REINGRESO</b>: desde PARA DEVOLUCIÓN vuelve al instante; desde el historial, al CERRAR MES<br>
  <b>Ingreso errado</b> (sin cerrar) → MOVIMIENTOS ▸ <b>ANULAR FILA</b><br>
  <b>¿Dónde está un folio?</b> → <b>BUSCAR FOLIO</b><br>
  <b>Error en pantalla</b> → pantallazo; hay respaldo</div>
</div>"""


def main(salida):
    cuerpo = ('<div class="p">'
              '<div class="top"><h1>Custodia de Garantías · el flujo en UNA hoja</h1>'
              '<div class="lema">Siempre parte desde INICIO</div></div>'
              + mapa_svg()
              + '<div class="tres">' + columna_correo() + columna_cliente() + columna_global() + "</div>"
              + abajo()
              + '<div class="pie"><span>Control de Custodia de Garantías · v6.3 · Tesorería SERVIU Metropolitano</span><span>Una hoja · A4 horizontal</span></div>'
              "</div>")
    html = ("<!doctype html><html lang='es'><head><meta charset='utf-8'><title>Flujo en una hoja — Control de Custodia de Garantías</title>"
            "<style>%s%s</style></head><body>%s</body></html>" % (CSS_BASE, CSS_EXTRA, cuerpo))
    open(salida, "w", encoding="utf-8").write(html)
    print("escrito", salida)


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "flujo_una_hoja.html")

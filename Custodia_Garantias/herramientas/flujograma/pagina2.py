"""Página 2 — Día a día: qué hacer con cada tipo de correo y qué revisa la planilla (v5.0: REGISTRAR y ENTREGAR)."""
from svglib import Pagina


def construir():
    p = Pagina("2 · DÍA A DÍA — qué hacer con cada tipo de correo",
               "Cada correo de Garantías se registra en REGISTRAR con su tipo. La bitácora solo registra: CUSTODIA no cambia hasta CERRAR MES.")
    # encabezados de columna
    cols = [(20, 200, "1 · LLEGA"), (246, 262, "2 · SE ANOTA EN REGISTRAR"), (534, 190, "3 · QUEDA EN LA BITÁCORA"), (750, 320, "4 · DESPUÉS")]
    for x, w, t in cols:
        p.banda(x, 76, w, t, size=13)

    filas = [
        ("INGRESO",
         ("Correo «INC N° …»", "Tabla: FOLIO · TIPO · INCORP. N° · FECHA. Las boletas llegan físicas a la caja."),
         "Tipo INGRESO · N° del INC · fecha (una vez arriba) y los folios: escribe o pega la columna FOLIO.",
         ("Ingresado", "espera", "CUSTODIA no cambia"),
         "Al CERRAR MES (fecha ≤ corte y la GLOBAL lo informa) entra a CUSTODIA con los datos de la GLOBAL. Si Contabilidad no lo informa: REVISAR. Si era una incidencia: queda RESUELTA."),
        ("DEVOLUCIÓN",
         ("Planilla de devoluciones + PDF", "Folio · N° docto · fecha · RUT · tomador. Tesorería responde cuando queda «listo para retiro»."),
         "Tipo DEVOLUCIÓN · N° de la planilla · fecha y los folios.\nOpcional: Observación.",
         ("Pendiente de retiro", "espera", "sigue en la caja"),
         "Viene el cliente: pantalla ENTREGAR (RUT, folio o N° de documento). Las pendientes vienen marcadas «SÍ»; anotas quién retira una sola vez → Retirada. Al CERRAR MES sale a HISTORIAL BAJAS con quién y cuándo."),
        ("COBRO",
         ("«Solicito garantía para cobro»", "Lista de folios que Garantías necesita para cobrar."),
         "Tipo COBRO · fecha y los folios (basta pegar la lista de folios del correo).",
         ("Pendiente de retiro", "espera", "sigue en la caja"),
         "Cuando se entrega a Garantías: ENTREGAR (fecha, nombre y RUT de quien retira) → Retirada → HISTORIAL (motivo COBRO). Si no se cobra y vuelve: REINGRESO."),
        ("PRÓRROGA",
         ("«Incorporación prórroga N° …»", "DEVOLVER (antiguo) · INCORPORA (nuevo). El N° viene en el título del correo."),
         "Tipo PRÓRROGA · N° · fecha. En cada fila: Folio = el NUEVO · «Reemplaza a» = el ANTIGUO.",
         ("Prórroga", "espera", "nuevo vigente;\nel antiguo queda adjunto"),
         "Al CERRAR MES el nuevo entra a CUSTODIA (datos de la GLOBAL) y el antiguo va a HISTORIAL (motivo PRÓRROGA, «adjunto al folio …»). Así CUSTODIA siempre cuadra con la GLOBAL."),
        ("REINGRESO",
         ("«Solicito reingreso a custodia»", "Folios entregados para cobro que no se cobraron y vuelven."),
         "Tipo REINGRESO · fecha y los folios.",
         ("Reingresada", "ok", ""),
         "Si la salida está en la bitácora: se anula (las dos filas quedan sin efecto). Si ya estaba en HISTORIAL: vuelve a CUSTODIA al cerrar. Si no hay salida registrada: se anota igual, con un aviso."),
        ("OTRA SALIDA",
         ("Cualquier otro retiro", "Solicitud del cliente u otro motivo que no es devolución ni cobro."),
         "Tipo OTRA SALIDA · fecha · folios · el motivo en Observación (obligatorio).",
         ("Pendiente de retiro → Retirada", "espera", ""),
         "Igual que la devolución: se entrega con ENTREGAR (fecha, nombre y RUT); al CERRAR MES va a HISTORIAL (motivo OTRO)."),
    ]
    y = 112
    alto = 150
    for i, (nombre, corr, anota, queda, despues) in enumerate(filas):
        yy = y + i * (alto + 6)
        p.el.append('<rect x="14" y="%d" width="1066" height="%d" fill="#F7F9FC" stroke="#D9E2F3" rx="6"/>' % (yy - 4, alto))
        h1 = p.caja("r%da" % i, 20, yy, 200, corr[1], "externo", 11.5, titulo=corr[0], alto=alto - 12)
        p.caja("r%db" % i, 246, yy, 262, anota, "usuario", 11.5, titulo=nombre, alto=alto - 12)
        tipo = queda[1]
        p.caja("r%dc" % i, 534, yy, 190, queda[2], tipo, 11.5, titulo=queda[0], alto=alto - 12)
        p.caja("r%dd" % i, 750, yy, 320, despues, "planilla", 11.5, alto=alto - 12)
        p.der("r%da" % i, "r%db" % i)
        p.der("r%db" % i, "r%dc" % i)
        p.der("r%dc" % i, "r%dd" % i)

    # ---- panel derecho: qué revisa la planilla
    X, W = 1100, 490
    p.banda(X, 76, W, "AL PRESIONAR «REGISTRAR LOS OK»", size=13)
    p.caja("f1", X, 112, W, "Hoja REGISTRAR: Tipo · N° · fecha (una vez arriba) + folios (escribir o pegar). Por fila: (Reemplaza a) · (Observación)", "usuario", 11.5, titulo="Lo que llenaste")
    p.caja("f2", X, 190, W, "1. Encabezado: Tipo elegido · fecha válida y no futura · N° (ingreso, devolución, prórroga).\n2. Cada folio: numérico, no repetido en la lista y que permita ese tipo: INGRESO → no está en CUSTODIA ni en el historial · salidas → está en CUSTODIA (o recién ingresado) y sin otra salida · REINGRESO → ya salió.\n3. Prórroga: «Reemplaza a» disponible · Otra salida: motivo en Observación.\n4. Todo se prueba contra la bitácora real SIN escribir nada, en una sola lectura por lote.",
           "planilla", 11.5, titulo="La planilla revisa, en este orden")
    p.abajo("f1", "f2")
    hd = p.decision("f3", X + W / 2, 420, 300, "¿Hay alguna fila correcta?", 12)
    p.flecha([(X + W / 2, 190 + p.anchor["f2"][3]), (X + W / 2, 420)])
    p.caja("f4", X, 420 + hd + 34, 235, "No se registra nada. Corriges las filas (columna Resultado en rojo) y repites.", "error", 11.5, titulo="NO")
    p.caja("f5", X + 255, 420 + hd + 34, 235, "Pide confirmar y agrega SOLO las correctas, de una vez. Las con error quedan en la hoja con su motivo.", "ok", 11.5, titulo="SÍ")
    p.flecha([(X + W / 2 - 150, 420 + hd / 2), (X + 117, 420 + hd / 2), (X + 117, 420 + hd + 34)], "NO", color="#C00000", lx=X + 60, ly=420 + hd / 2 - 6)
    p.flecha([(X + W / 2 + 150, 420 + hd / 2), (X + 372, 420 + hd / 2), (X + 372, 420 + hd + 34)], "SÍ", color="#375623", lx=X + 392, ly=420 + hd / 2 - 6)

    yb = 420 + hd + 34 + 124
    h1 = p.caja("g1", X, yb, W, "Al escribir o pegar folios aparecen emisor, deudor, RUT, monto y dónde está hoy la boleta. REVISAR muestra además «Qué pasará» y el Resultado (OK / AVISO / ERROR) de cada fila sin guardar nada. Si el evento de Excel no responde, REVISAR hace todo.\nSi todas se registran, la hoja queda limpia para el próximo correo.",
           "accion", 11.5, titulo="Ayudas de la hoja REGISTRAR")
    h2 = p.caja("g2", X, yb + h1 + 12, W, "OK: Contabilidad ya lo refleja (ingreso informado / salida ya no informada).\nESPERADO: el documento es posterior al corte de la GLOBAL; se verá en la próxima.\nREVISAR: es anterior al corte y Contabilidad no coincide (o la fecha parece mal escrita).",
           "dato", 11.5, titulo="Columna «Frente a la GLOBAL» (en la bitácora)")
    p.caja("g3", X, yb + h1 + h2 + 24, W, "En MOVIMIENTOS: ANULAR FILA borra la fila abierta donde está el cursor (las cerradas no se tocan); si otras filas dependían de ella, quedan con error para corregirlas.\nBUSCAR FOLIO busca el folio en todas las hojas. RESUMEN DEL MES muestra la cuenta del mes.",
           "accion", 11.5, titulo="Corregir y consultar")
    p.nota(20, 1040, 1050, "Atajo: copia solo la columna FOLIO del correo y pégala en la columna A de REGISTRAR; el Tipo, el N° y la fecha van una sola vez arriba (vienen en el asunto del correo). En una prórroga pega el folio nuevo en A y el antiguo en «Reemplaza a» (B).", 12, "ok")
    return p

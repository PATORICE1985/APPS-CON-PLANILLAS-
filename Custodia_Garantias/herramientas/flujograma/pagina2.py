"""Página 2 — Día a día: qué hacer con cada tipo de correo y qué revisa la planilla."""
from svglib import Pagina


def construir():
    p = Pagina("2 · DÍA A DÍA — qué hacer con cada tipo de correo",
               "Cada correo de Garantías se anota con un tipo. La bitácora solo registra: CUSTODIA no cambia hasta CERRAR MES.")
    # encabezados de columna
    cols = [(20, 200, "1 · LLEGA"), (246, 262, "2 · SE ANOTA (formulario o PEGAR CORREO)"), (534, 190, "3 · QUEDA EN LA BITÁCORA"), (750, 320, "4 · DESPUÉS")]
    for x, w, t in cols:
        p.banda(x, 76, w, t, size=13)

    filas = [
        ("INGRESO",
         ("Correo «INC N° …»", "Tabla: FOLIO · TIPO · INCORP. N° · FECHA. Las boletas llegan físicas a la caja."),
         "Tipo INGRESO · fecha · N° del INC · folio.\nVarios folios: PEGAR TABLA DEL CORREO (arma todas las filas).",
         ("Ingresado", "espera", "CUSTODIA no cambia"),
         "Al CERRAR MES (fecha ≤ corte y la GLOBAL lo informa) entra a CUSTODIA con los datos de la GLOBAL. Si Contabilidad no lo informa: REVISAR. Si era una incidencia: queda RESUELTA."),
        ("DEVOLUCIÓN",
         ("Planilla de devoluciones + PDF", "Folio · N° docto · fecha · RUT · tomador. Tesorería responde cuando queda «listo para retiro»."),
         "Tipo DEVOLUCIÓN · fecha · N° de la planilla · folio.\nOpcional: RUT del correo (se compara con el del folio).",
         ("Pendiente de retiro", "espera", "sigue en la caja"),
         "Viene el cliente: fecha, nombre y RUT de quien retira (VENTANILLA por RUT, o repitiendo el folio en el formulario) → Retirada. Al CERRAR MES sale a HISTORIAL BAJAS con quién y cuándo."),
        ("COBRO",
         ("«Solicito garantía para cobro»", "Lista de folios que Garantías necesita para cobrar."),
         "Tipo COBRO · fecha · folio.\nLista sin títulos: PEGAR CORREO con Tipo = COBRO y fecha en F5.",
         ("Pendiente de retiro", "espera", "sigue en la caja"),
         "Cuando se entrega a Garantías: fecha, nombre y RUT → Retirada → HISTORIAL (motivo COBRO). Si no se cobra y vuelve: REINGRESO."),
        ("PRÓRROGA",
         ("«Incorporación prórroga N° …»", "DEVOLVER (antiguo) · INCORPORA (nuevo). El N° viene en el título del correo."),
         "Tipo PRÓRROGA · fecha · N° · Folio = el NUEVO · «Reemplaza a» = el ANTIGUO.\nPEGAR CORREO: N° en D5 y fecha en F5.",
         ("Prórroga", "espera", "nuevo vigente;\nel antiguo queda adjunto"),
         "Al CERRAR MES el nuevo entra a CUSTODIA (datos de la GLOBAL) y el antiguo va a HISTORIAL (motivo PRÓRROGA, «adjunto al folio …»). Así CUSTODIA siempre cuadra con la GLOBAL."),
        ("REINGRESO",
         ("«Solicito reingreso a custodia»", "Folios entregados para cobro que no se cobraron y vuelven."),
         "Tipo REINGRESO · fecha · folio.",
         ("Reingresada", "ok", ""),
         "Si la salida está en la bitácora: se anula (las dos filas quedan sin efecto). Si ya estaba en HISTORIAL: vuelve a CUSTODIA al cerrar. Si no hay salida registrada: se anota igual, con un aviso."),
        ("OTRA SALIDA",
         ("Cualquier otro retiro", "Solicitud del cliente u otro motivo que no es devolución ni cobro."),
         "Tipo OTRA SALIDA · fecha · folio · el motivo en Observación (obligatorio).",
         ("Pendiente de retiro → Retirada", "espera", ""),
         "Igual que la devolución: al retirarse se anotan fecha, nombre y RUT; al CERRAR MES va a HISTORIAL (motivo OTRO)."),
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
    p.banda(X, 76, W, "AL PRESIONAR «AGREGAR A LA BITÁCORA»", size=13)
    p.caja("f1", X, 112, W, "Formulario: Tipo · fecha · N° · Folio · (Reemplaza a) · (RUT del correo) · (Fecha, nombre y RUT de quien retira) · Observación", "usuario", 11.5, titulo="Lo que llenaste")
    p.caja("f2", X, 190, W, "1. Tipo y folio escritos (folio numérico).\n2. Fecha válida y no futura.\n3. N° de documento (ingreso, devolución, prórroga) · «Reemplaza a» (prórroga) · motivo (otra salida).\n4. El folio permite ese tipo: INGRESO → no está en CUSTODIA ni en el historial · salidas → está en CUSTODIA (o recién ingresado) y sin otra salida · REINGRESO → ya salió.\n5. Retiro: fecha + nombre + RUT juntos, o ninguno; fecha no futura.\n6. RUT del correo = RUT del folio (si lo anotaste).",
           "planilla", 11.5, titulo="La planilla revisa, en este orden")
    p.abajo("f1", "f2")
    hd = p.decision("f3", X + W / 2, 420, 300, "¿Pasó todas las revisiones?", 12)
    p.flecha([(X + W / 2, 190 + p.anchor["f2"][3]), (X + W / 2, 420)])
    p.caja("f4", X, 420 + hd + 34, 235, "NO se agrega nada. El motivo aparece en el formulario (rojo). Corriges y repites.", "error", 11.5, titulo="NO")
    p.caja("f5", X + 255, 420 + hd + 34, 235, "Se agrega la fila con su estado. El formulario conserva Tipo, fecha y N° para el siguiente folio del mismo correo.", "ok", 11.5, titulo="SÍ")
    p.flecha([(X + W / 2 - 150, 420 + hd / 2), (X + 117, 420 + hd / 2), (X + 117, 420 + hd + 34)], "NO", color="#C00000", lx=X + 60, ly=420 + hd / 2 - 6)
    p.flecha([(X + W / 2 + 150, 420 + hd / 2), (X + 372, 420 + hd / 2), (X + 372, 420 + hd + 34)], "SÍ", color="#375623", lx=X + 392, ly=420 + hd / 2 - 6)

    yb = 420 + hd + 34 + 124
    h1 = p.caja("g1", X, yb, W, "Al escribir el folio, bajo el formulario aparecen emisor, deudor, RUT, monto y si ya tiene un movimiento. Si el evento de Excel no responde: botón TRAER DATOS.\nCompletar un retiro: repetir un folio «Pendiente de retiro» con fecha, nombre y RUT anota el retiro en su fila.",
           "accion", 11.5, titulo="Ayudas del formulario")
    h2 = p.caja("g2", X, yb + h1 + 12, W, "OK: Contabilidad ya lo refleja (ingreso informado / salida ya no informada).\nESPERADO: el documento es posterior al corte de la GLOBAL; se verá en la próxima.\nREVISAR: es anterior al corte y Contabilidad no coincide (o la fecha parece mal escrita).",
           "dato", 11.5, titulo="Columna «Frente a la GLOBAL»")
    p.caja("g3", X, yb + h1 + h2 + 24, W, "ANULAR FILA borra la fila abierta donde está el cursor (las cerradas no se tocan). Si otras filas dependían de ella, quedan con error para corregirlas.\nBUSCAR FOLIO desde esta hoja deja el folio en el formulario. RESUMEN DEL MES muestra la cuenta del mes.",
           "accion", 11.5, titulo="Corregir y consultar")
    p.nota(20, 1040, 1050, "Atajo: PEGAR TABLA DEL CORREO detecta el tipo por los títulos de columna (INCORP. N° → ingreso · DOC. N° + RUT → devolución · DEVOLVER / INCORPORA → prórroga · sin títulos → lista de folios con el tipo que elijas) y arma todas las filas. Lo que no se puede agregar queda en esa hoja con el motivo.", 12, "ok")
    return p

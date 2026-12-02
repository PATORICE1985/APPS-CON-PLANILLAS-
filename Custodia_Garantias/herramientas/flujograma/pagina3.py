"""Página 3 — Estados de una boleta y lógica del cruce."""
from svglib import Pagina


def construir():
    p = Pagina("3 · LOS ESTADOS DE UNA BOLETA — por dónde puede pasar y qué la mueve",
               "Verde = en CUSTODIA · Ámbar = anotado en la bitácora pero todavía no aplicado · Gris = salió de custodia. CUSTODIA solo cambia en CERRAR MES, CONSOLIDAR ARQUEO y PROCESAR BAJAS.")
    p.banda(20, 76, 1560, "A · LO QUE PASA CON UNA BOLETA DURANTE EL MES (bitácora) Y AL CERRAR EL MES", size=14)
    p.caja("n0", 40, 130, 190, "Llega por correo «INC N° …» con la boleta física", "externo", 12, titulo="Boleta nueva")
    p.caja("n1", 290, 130, 200, "Anotada en la bitácora.\nTodavía NO está en CUSTODIA.", "espera", 12, titulo="INGRESADO")
    p.caja("n2", 590, 130, 260, "Base maestra: boleta verificada físicamente.\nEs la foto del último arqueo.", "ok", 12, titulo="EN CUSTODIA", alto=84)
    p.caja("n3", 590, 330, 260, "Salida pedida (devolución, cobro u otra).\nEl documento SIGUE en la caja.", "espera", 12, titulo="PENDIENTE DE RETIRO", alto=84)
    p.caja("n4", 590, 520, 260, "Ya salió físicamente: tiene fecha,\nnombre y RUT de quien retiró.", "espera", 12, titulo="RETIRADA", alto=84)
    p.caja("n5", 1010, 520, 270, "Salió de custodia. Queda el registro:\nfecha, motivo, quién retiró, N° de documento.", "dato", 12, titulo="HISTORIAL BAJAS", alto=84)
    p.caja("n6", 1010, 330, 270, "Es el folio ANTIGUO de una prórroga:\nqueda archivado adjunto al folio nuevo.", "espera", 12, titulo="ADJUNTA (prórroga)", alto=84)

    p.der("n0", "n1", "INGRESO", lx=232, ly=190)
    p.der("n1", "n2", "CERRAR MES", lx=500, ly=170)
    p.flecha([(700, 214), (700, 330)], "DEVOLUCIÓN · COBRO", lx=708, ly=262)
    p.texto(708, 278, "OTRA SALIDA · sin retiro", 11, "#44546A", bold=True)
    p.flecha([(850, 330), (850, 214)], "ANULAR FILA", punteada=True, lx=858, ly=272)
    p.flecha([(700, 414), (700, 520)], "se anotan fecha + nombre + RUT (VENTANILLA o formulario)", lx=708, ly=462)
    p.flecha([(850, 562), (1010, 562)], "CERRAR MES", lx=900, ly=552)
    p.flecha([(850, 172), (1145, 172), (1145, 330)], "PRÓRROGA (como folio ANTIGUO)", lx=870, ly=162)
    p.flecha([(1145, 414), (1145, 520)], "CERRAR MES · motivo PRÓRROGA", lx=1153, ly=470)
    # reingresos (vuelven a CUSTODIA)
    p.flecha([(590, 562), (520, 562), (520, 172), (590, 172)], "REINGRESO (anula la salida)", color="#375623", lx=410, ly=360)
    p.flecha([(1280, 562), (1330, 562), (1330, 114), (720, 114), (720, 130)], "REINGRESO (vuelve desde el historial)", color="#375623", lx=860, ly=126)
    # lateral derecho: reglas
    p.caja("r1", 1360, 130, 220, "REINGRESO: si la salida aún está en la bitácora, se anula (las dos filas quedan sin efecto). Si ya estaba en HISTORIAL, vuelve a CUSTODIA al cerrar.\nPRÓRROGA: el folio NUEVO entra como INGRESADO (primer camino) y el ANTIGUO queda ADJUNTA.", "usuario", 11.5, titulo="Cómo vuelve una boleta · prórroga")
    p.caja("r2", 1360, 290, 220, "Una salida (devolución, cobro u otra) NO saca la boleta de CUSTODIA hasta CERRAR MES. Mientras esté pendiente, sigue en la caja y no se cuenta como baja.", "dato", 11.5, titulo="Qué significa «Pendiente»")
    p.caja("r3", 1360, 440, 220, "Si una fila depende de otra (ingreso → salida) y borras la primera, la segunda queda con error hasta que la corrijas.", "error", 11.5, titulo="ANULAR FILA")

    # ---- sección B: camino del arqueo
    p.banda(20, 640, 1560, "B · LO QUE LA BITÁCORA NO EXPLICA SE RESUELVE EN EL ARQUEO (pasos 2, 3 y 4 del fin de mes)", size=14)
    p.caja("b0", 40, 690, 250, "La GLOBAL informa un folio que CUSTODIA no tiene y la bitácora no explica", "externo", 12, titulo="Folio de más en la GLOBAL", alto=84)
    p.caja("b1", 340, 690, 190, "Se busca físicamente en las cajas (IMPRIMIR LISTA).", "planilla", 12, titulo="POR ARQUEAR", alto=84)
    p.caja("b3", 600, 676, 200, "Está en las cajas: se agrega a CUSTODIA (3 · CONSOLIDAR ARQUEO).", "ok", 12, titulo="ENCONTRADO")
    p.caja("b4", 600, 776, 200, "No está: pasa a INCIDENCIAS (vigente) y vuelve cada mes como INCIDENCIA PREVIA.", "error", 12, titulo="NO ENCONTRADO")
    p.caja("b5", 880, 776, 300, "Cuando la boleta llega (se registra su ingreso en la bitácora o aparece ENCONTRADO) la incidencia queda RESUELTA.", "ok", 12, titulo="INCIDENCIAS → RESUELTA")
    p.caja("c0", 40, 876, 250, "CUSTODIA tiene un folio que Contabilidad ya no informa y la bitácora no explica", "externo", 12, titulo="Folio de menos en la GLOBAL", alto=84)
    p.caja("c1", 340, 876, 190, "Se confirma por qué salió. Alertas: REFOLIADO · VENCIDA.", "planilla", 12, titulo="BAJAS", alto=84)
    p.caja("c2", 600, 876, 270, "Eliges el motivo (COBRO, DEVOLUCIÓN, PRÓRROGA, CANJE, REFOLIADO, OTRO) y presionas PROCESAR BAJAS.", "usuario", 12, titulo="4 · PROCESAR BAJAS", alto=84)
    p.caja("c3", 930, 876, 250, "Sale de CUSTODIA y queda con fecha, período y motivo.", "dato", 12, titulo="HISTORIAL BAJAS", alto=84)
    p.der("b0", "b1")
    p.flecha([(530, 722), (565, 722), (565, 704), (600, 704)], color="#375623")
    p.flecha([(530, 722), (565, 722), (565, 804), (600, 804)], color="#C00000")
    p.flecha([(800, 816), (880, 816)], "cuando llega", lx=806, ly=806)
    p.der("c0", "c1")
    p.der("c1", "c2")
    p.der("c2", "c3")

    # ---- regla frente a la GLOBAL
    X = 1230
    p.caja("t0", X, 676, 350, "Se compara la FECHA del documento con el corte de la GLOBAL y si Contabilidad ya lo refleja (un ingreso: lo informa · una salida o adjunto: ya no lo informa).", "accion", 11.5, titulo="Columna «Frente a la GLOBAL»")
    ys = 780
    celdas = [("", "dato", "Contabilidad YA lo refleja", 0), ("", "dato", "Contabilidad AÚN NO lo refleja", 1)]
    p.caja("t1", X + 100, ys, 120, "Ya lo refleja", "dato", 11, alto=26, esquinas=3)
    p.caja("t2", X + 230, ys, 120, "No lo refleja", "dato", 11, alto=26, esquinas=3)
    p.caja("t3", X, ys + 34, 94, "Fecha ≤ corte", "dato", 11, alto=34, esquinas=3)
    p.caja("t4", X + 100, ys + 34, 120, "OK", "ok", 12, alto=34, esquinas=3)
    p.caja("t5", X + 230, ys + 34, 120, "REVISAR", "error", 12, alto=34, esquinas=3)
    p.caja("t6", X, ys + 74, 94, "Fecha > corte", "dato", 11, alto=34, esquinas=3)
    p.caja("t7", X + 100, ys + 74, 120, "REVISAR", "error", 12, alto=34, esquinas=3)
    p.caja("t8", X + 230, ys + 74, 120, "ESPERADO", "espera", 12, alto=34, esquinas=3)
    p.nota(X, ys + 118, 350, "Ejemplo con corte 30-11: ingreso INC 2608 del 30-11 y ya informado → OK · cobro del 02-12 que Contabilidad aún informa → ESPERADO · devolución del 30-11 que Contabilidad todavía informa → REVISAR · ingreso con fecha posterior al corte que ya viene en la GLOBAL → REVISAR (¿fecha mal escrita?).", 11.5, "dato")
    p.nota(20, 1010, 1180, "En el cruce de CARGAR GLOBAL se usa el mismo criterio: un folio que la bitácora explica (ingreso, reingreso, pendiente, retirada o adjunto) deja de aparecer en POR ARQUEAR o en BAJAS; lo demás queda para el arqueo físico y la confirmación de motivos.", 12, "ok")
    return p

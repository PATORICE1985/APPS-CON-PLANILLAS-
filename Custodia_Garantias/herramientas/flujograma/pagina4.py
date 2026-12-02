"""Página 4 — Fin de mes, paso a paso (con el cruce que da POR ARQUEAR y BAJAS)."""
from svglib import Pagina


def pila(p, pref, x, y, w, items, gap=16, size=11.5):
    """Apila cajas con flechas entre ellas. items: (texto, tipo, titulo). Devuelve (y_final, nombre_ultimo)."""
    prev = None
    for i, (t, tipo, tit) in enumerate(items):
        nombre = "%s%d" % (pref, i)
        h = p.caja(nombre, x, y, w, t, tipo, size, titulo=tit)
        if prev:
            p.abajo(prev, nombre)
        prev = nombre
        y += h + gap
    return y, prev


def construir():
    p = Pagina("4 · FIN DE MES, PASO A PASO — qué hace cada botón y de dónde salen POR ARQUEAR y BAJAS",
               "Los pasos se hacen en orden. En INICIO, bajo cada botón, verás LISTO / PENDIENTE / EN ESPERA y arriba el SIGUIENTE PASO. Antes de cada cambio grande se guarda un respaldo.")
    cols = [(20, 190, "0 · LLEGA LA GLOBAL"), (224, 396, "1 · CARGAR GLOBAL DEL MES"), (634, 205, "2 · ARQUEAR"), (849, 235, "3 · CONSOLIDAR ARQUEO"),
            (1094, 215, "4 · REVISAR BAJAS"), (1319, 261, "5 · CERRAR MES")]
    for x, w, t in cols:
        p.banda(x, 76, w, t, size=13)

    # ---------------- columna 0
    y, _ = pila(p, "z", 20, 112, 190, [
        ("Contabilidad envía por correo el Excel «Vigentes y Sin Certificar al 30-11-2026» el último día del mes.", "externo", "Correo de la GLOBAL"),
        ("Lo guardas en una carpeta. La planilla NUNCA lo modifica: solo lo lee.", "accion", "Guardar el archivo"),
        ("Mientras tanto el mes se sigue registrando (REGISTRAR y ENTREGAR → bitácora MOVIMIENTOS).", "dato", "Sin esperar"),
    ])
    p.nota(20, y + 10, 190, "Al terminar el paso 1, un mensaje resume el control de la base recibida (documentos, V y S, monto), el cruce, y cómo quedó la bitácora frente a la GLOBAL.", 11.5, "ok")

    # ---------------- columna 1: cargar GLOBAL + cruce
    X1, W1 = 224, 396
    y, ult = pila(p, "a", X1, 112, W1, [
        ("Botón «1 · CARGAR GLOBAL DEL MES»: eliges el Excel de Contabilidad e indicas el período (la planilla lo sugiere por el nombre del archivo, ej. Noviembre 2026).", "usuario", "1) Elegir el archivo y el período"),
        ("Copia del libro en la carpeta Respaldos. Si no se puede guardar, NO sigue.", "ok", "2) Respaldo automático"),
        ("Columnas por nombre de encabezado; ignora totales; avisa folios repetidos; el folio queda numérico.", "planilla", "3) Leer la GLOBAL"),
        ("Se toma del nombre de la hoja (…20261130…). Con ella se comparan las fechas de la bitácora.", "planilla", "4) Fecha de corte"),
    ], gap=14)
    p.banda(X1, y + 2, W1, "5) CRUCE POR FOLIO (folio normalizado) — para cada folio de la GLOBAL", color="#2F5597", size=12)
    cx = X1 + 112
    yd = y + 38

    def paso_decision(nom, ytop, pregunta, salida, tipo_salida):
        hd = p.decision(nom, cx, ytop, 210, pregunta, 11.5)
        p.caja(nom + "o", X1 + 232, ytop + 2, 164, salida, tipo_salida, 11, alto=max(hd - 4, 40), esquinas=5)
        p.flecha([(cx + 105, ytop + hd / 2), (X1 + 232, ytop + hd / 2)], "SÍ", color="#375623", lx=cx + 112, ly=ytop + hd / 2 - 5)
        return hd

    h1 = paso_decision("d1", yd, "¿Está en CUSTODIA?", "Ya en custodia (noviembre: 19.798)", "dato")
    yd2 = yd + h1 + 16
    p.flecha([(cx, yd + h1), (cx, yd2)], "NO", color="#C00000", lx=cx + 6, ly=yd + h1 + 11)
    h2 = paso_decision("d2", yd2, "¿Lo explica la bitácora?", "Ingreso o reingreso anotado: explicado, no se busca", "ok")
    yd3 = yd2 + h2 + 16
    p.flecha([(cx, yd2 + h2), (cx, yd3)], "NO", color="#C00000", lx=cx + 6, ly=yd2 + h2 + 11)
    h3 = paso_decision("d3", yd3, "¿Ya salió?", "Está en HISTORIAL BAJAS: no hay nada que buscar", "dato")
    yp = yd3 + h3 + 16
    p.flecha([(cx, yd3 + h3), (cx, yp)], "NO", color="#C00000", lx=cx + 6, ly=yd3 + h3 + 11)
    hp = p.caja("pa", X1, yp, W1, "Noviembre: 553 (44 incidencias previas). Con alerta: INCIDENCIA PREVIA · POSIBLE REFOLIADO (mismo N° docto y RUT que otro folio de CUSTODIA).", "error", 11.5, titulo="→ POR ARQUEAR")
    yb = yp + hp + 10
    p.banda(X1, yb, W1, "…y para cada folio de CUSTODIA:", color="#2F5597", size=12)
    yd4 = yb + 36
    h4 = paso_decision("d4", yd4, "¿Está en la GLOBAL?", "Coincide: nada que hacer", "dato")
    yd5 = yd4 + h4 + 16
    p.flecha([(cx, yd4 + h4), (cx, yd5)], "NO", color="#C00000", lx=cx + 6, ly=yd4 + h4 + 11)
    h5 = paso_decision("d5", yd5, "¿Lo explica la bitácora?", "Pendiente, retirada, adjunto o reingreso: explicada", "ok")
    yba = yd5 + h5 + 16
    p.flecha([(cx, yd5 + h5), (cx, yba)], "NO", color="#C00000", lx=cx + 6, ly=yd5 + h5 + 11)
    hb = p.caja("ba", X1, yba, W1, "Noviembre: 416. Alertas: REFOLIADO (el mismo documento volvió con otro folio) · VENCIDA (F. término ≤ corte).", "error", 11.5, titulo="→ BAJAS")
    p.caja("cu", X1, yba + hb + 10, W1, "GLOBAL = en CUSTODIA + ingresos de la bitácora + por arquear + salidas registradas. Si todo calza: CUADRA.", "ok", 11.5, titulo="6) Cuadratura")

    # ---------------- columna 2: arquear
    X2, W2 = 634, 205
    y, ult = pila(p, "q", X2, 112, W2, [
        ("Botón IMPRIMIR LISTA en POR ARQUEAR: hoja Carta horizontal con las columnas útiles y espacio para anotar. Si no hay vista previa, la guarda en PDF.", "usuario", "Imprimir la lista"),
        ("Con la lista en mano buscas cada documento (por folio, N° docto o emisor).", "accion", "Ir a las cajas"),
    ])
    hd = p.decision("qd", X2 + W2 / 2, y, 190, "¿Está físicamente?", 11.5)
    p.flecha([(X2 + W2 / 2, p.anchor["q1"][1] + p.anchor["q1"][3]), (X2 + W2 / 2, y)])
    yy = y + hd + 30
    p.caja("qs", X2, yy, 96, "RESULTADO = ENCONTRADO", "ok", 11, alto=60, esquinas=5)
    p.caja("qn", X2 + 108, yy, 97, "RESULTADO = NO ENCONTRADO", "error", 11, alto=60, esquinas=5)
    p.flecha([(X2 + W2 / 2 - 95, y + hd / 2), (X2 + 48, y + hd / 2), (X2 + 48, yy)], "SÍ", color="#375623", lx=X2 + 6, ly=y + hd / 2 - 5)
    p.flecha([(X2 + W2 / 2 + 95, y + hd / 2), (X2 + 156, y + hd / 2), (X2 + 156, yy)], "NO", color="#C00000", lx=X2 + 170, ly=y + hd / 2 - 5)
    p.nota(X2, yy + 72, W2, "Se marca en la columna amarilla RESULTADO (lista desplegable). Puedes hacerlo por partes: lo que no marcas queda pendiente.", 11.5, "usuario")
    p.nota(X2, yy + 150, W2, "POSIBLE REFOLIADO: busca el folio nuevo y el antiguo; puede ser el mismo documento. INCIDENCIA PREVIA: ya se buscó antes y no estaba.", 11.5, "dato")

    # ---------------- columna 3: consolidar
    X3, W3 = 849, 235
    y, ult = pila(p, "k", X3, 112, W3, [
        ("Botón «3 · CONSOLIDAR ARQUEO» (en INICIO o en POR ARQUEAR). Copia del libro en Respaldos primero.", "usuario", "Consolidar"),
        ("Cada fila de POR ARQUEAR se trata según su RESULTADO:", "planilla", "Se revisa fila por fila"),
    ])
    yk = y
    p.caja("k_e", X3, yk, W3, "Se agrega a CUSTODIA con fecha de ingreso y período. Si era una incidencia anterior: queda RESUELTA.", "ok", 11.5, titulo="ENCONTRADO")
    ye = yk + p.anchor["k_e"][3] + 12
    p.caja("k_n", X3, ye, W3, "Pasa a INCIDENCIAS como VIGENTE (si ya era incidencia, se actualiza y se agrega tu Observación).", "error", 11.5, titulo="NO ENCONTRADO")
    ym = ye + p.anchor["k_n"][3] + 12
    p.caja("k_s", X3, ym, W3, "Sigue pendiente en POR ARQUEAR (no se toca).", "dato", 11.5, titulo="Sin marcar")
    for n in ("k_e", "k_n", "k_s"):
        xx, yy2, ww, hh = p.anchor[n]
        p.flecha([(X3 + W3 / 2, p.anchor["k1"][1] + p.anchor["k1"][3]), (X3 + W3 / 2, yk)]) if n == "k_e" else None
    yf = ym + p.anchor["k_s"][3] + 14
    p.caja("k_f", X3, yf, W3, "Se regeneran POR ARQUEAR, BAJAS y la cuadratura. Mensaje: agregados a CUSTODIA, incidencias nuevas, incidencias resueltas, pendientes.", "planilla", 11.5, titulo="Al terminar")
    p.flecha([(X3 + W3 / 2, ym + p.anchor["k_s"][3]), (X3 + W3 / 2, yf)])
    p.flecha([(X3 + W3 / 2, yk + p.anchor["k_e"][3]), (X3 + W3 / 2, ye)], punteada=True)
    p.flecha([(X3 + W3 / 2, ye + p.anchor["k_n"][3]), (X3 + W3 / 2, ym)], punteada=True)

    # ---------------- columna 4: bajas
    X4, W4 = 1094, 215
    y, ult = pila(p, "j", X4, 112, W4, [
        ("Botón «4 · REVISAR BAJAS»: la hoja BAJAS lista lo que está en CUSTODIA, Contabilidad ya no informa y la bitácora no explica.", "usuario", "Entrar a BAJAS"),
        ("Confirmas por qué salió cada boleta y eliges el motivo en la columna ACCIÓN: COBRO · DEVOLUCIÓN · PRÓRROGA · CANJE · REFOLIADO · OTRO.", "usuario", "Elegir el motivo"),
        ("OTRO y CANJE exigen Observación (en un CANJE, el folio que la reemplaza). Si falta, no mueve nada.", "espera", "Revisión"),
        ("Botón PROCESAR BAJAS: muestra cuántas por motivo y pide confirmar. Solo las que ya confirmaste.", "usuario", "Procesar"),
        ("Respaldo → salen de CUSTODIA → HISTORIAL BAJAS con fecha, período, motivo y observación.", "dato", "Resultado"),
        ("Se regeneran las alertas y POR ARQUEAR.", "planilla", "Al terminar"),
    ])

    # ---------------- columna 5: cerrar mes
    X5, W5 = 1319, 261
    y, ult = pila(p, "m", X5, 112, W5, [
        ("Botón «5 · CERRAR MES». Necesita la GLOBAL cargada (corte y datos de los ingresos). Si no hay, avisa y se detiene.", "usuario", "Cerrar"),
        ("Si hay filas con error en la bitácora, avisa y no cierra: corrígelas (ANULAR FILA) y repite.", "espera", "Revisión"),
        ("Es firme: fecha del documento ≤ corte y datos disponibles (ingreso: la GLOBAL lo informa; salida: el folio está en CUSTODIA). El resto queda abierto.", "planilla", "Qué se aplica"),
        ("Resumen: cuántos ingresos, retiradas, prórrogas y cuántos quedan abiertos. Pide confirmar y guarda el respaldo.", "ok", "Confirmar + respaldo"),
        ("INGRESO → CUSTODIA (datos de la GLOBAL, «INGRESO N° …»)\nRETIRADA → HISTORIAL (quién, RUT, fecha, N°)\nPRÓRROGA: nuevo → CUSTODIA · antiguo → HISTORIAL (adjunto)\nREINGRESO: la boleta vuelve\nIncidencias que llegaron → RESUELTA", "planilla", "Aplica"),
        ("Las filas aplicadas quedan bloqueadas con «Cerrado en dd-mm-aaaa · período». Se regeneran los cruces y la cuadratura.", "dato", "Archiva"),
    ])
    p.caja("m_a", X5, y, W5, "Lo pendiente de retiro, lo posterior al corte y lo que la GLOBAL aún no informa SIGUE ABIERTO en la bitácora para el mes siguiente.", "espera", 11.5, titulo="Queda abierto")
    ya = y + p.anchor["m_a"][3] + 14
    p.caja("m_f", X5, ya, W5, "CUSTODIA = foto actual. Es la base del mes siguiente y cuadra con la GLOBAL.", "ok", 12, titulo="MES CERRADO")
    p.abajo(ult, "m_a")
    p.abajo("m_a", "m_f")

    p.nota(20, 1076, 1560, "Siempre: el cruce es por folio normalizado (647420 = «647420» = « 0647420 ») · la GLOBAL nunca se modifica · antes de cargar, consolidar, dar de baja y cerrar se guarda un respaldo (si falla, no sigue) · cualquier error muestra el paso en que falló y la ruta del respaldo.", 12, "dato")
    return p

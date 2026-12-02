"""Página 1 — Vista general del proceso completo."""
from svglib import Pagina, AZUL_MEDIO


def construir():
    p = Pagina("1 · VISTA GENERAL — desde que llega un correo hasta que cuadra el mes",
               "Quién hace qué, en qué hoja y en qué orden. CUSTODIA es la foto del último arqueo; lo que pasa durante el mes vive en la bitácora.")
    # ---- carriles
    p.carril(10, 78, 1580, 168, "GARANTÍAS / CONTABILIDAD")
    p.carril(10, 254, 1580, 340, "TESORERÍA · DÍA A DÍA")
    p.carril(10, 602, 1580, 290, "TESORERÍA · FIN DE MES (hoja INICIO)")
    p.carril(10, 900, 1580, 222, "HOJAS DE LA PLANILLA")

    # ---- carril A: correos y GLOBAL
    p.caja("g", 60, 96, 290, "Excel «Vigentes y Sin Certificar»\nllega el ÚLTIMO DÍA del mes (ej. 30-nov, 18:53) para el arqueo", "externo", 12, titulo="GLOBAL de Contabilidad")
    xs = [380, 600, 820, 1040, 1260]
    textos = [("Correo INGRESO (INC N°…)", "Llegan boletas a la caja con la lista: folio, tipo, N° y fecha"),
              ("Correo DEVOLUCIÓN", "Planilla + PDF con N° de documento, folio, RUT y tomador"),
              ("Correo COBRO", "Garantías pide la boleta para cobrarla (lista de folios)"),
              ("Correo PRÓRROGA", "«Devolver X · incorpora Y»: el antiguo queda adjunto al nuevo"),
              ("Aviso de REINGRESO", "La boleta no se cobró o vuelve a custodia")]
    for i, (t, d) in enumerate(textos):
        p.caja("a%d" % i, xs[i], 96, 200, d, "externo", 12, titulo=t)

    # ---- carril B: día a día
    p.nota(60, 270, 300, "REGLA DE ORO\nCUSTODIA = foto del último arqueo. Durante el mes NO se toca: todo lo que entra, sale o cambia se anota en la BITÁCORA y se aplica al CERRAR MES.", 12, "espera")
    p.caja("b1", 380, 270, 1100, "Tesorería usa dos pantallas:  REGISTRAR (llegó un correo: Tipo, N° y fecha una sola vez + los folios; la planilla trae los datos y dice qué pasará)  ·  ENTREGAR (viene un cliente: RUT, folio o N° de documento + quién retira)",
           "planilla", 13, titulo="REGISTRAR EL MOVIMIENTO (todo llega por correo, con un N° de documento de Garantías)")
    for i in range(5):
        x, y, w, h = p.anchor["a%d" % i]
        p.flecha([(x + w / 2, y + h), (x + w / 2, 270)])
    hd = p.decision("d1", 580, 372, 400, "¿La planilla lo acepta?\n(folio existe, sin duplicados, fechas, N°, RUT)", 12)
    p.flecha([(580, 352), (580, 372)])  # desde b1
    p.caja("e1", 840, 384, 330, "NO se registra esa fila. El motivo aparece en la columna Resultado (ej. «ya está en CUSTODIA», «no existe»). Corriges y repites; las demás sí se registran.", "error", 12, titulo="Error: no se agrega")
    p.flecha([(780, 372 + hd / 2), (840, 372 + hd / 2)], "NO", color="#C00000", lx=796, ly=372 + hd / 2 - 6)
    yb = 372 + hd + 26
    p.caja("b2", 380, yb, 400, "Una fila por folio con su ESTADO: Ingresado · Pendiente de retiro · Retirada · Prórroga · Reingresada.\nCada fila indica si Contabilidad ya lo refleja: OK · ESPERADO (posterior al corte) · REVISAR.",
           "ok", 12, titulo="Queda en la BITÁCORA (solo lectura)")
    p.flecha([(580, 372 + hd), (580, yb)], "SÍ", color="#375623", lx=590, ly=372 + hd + 16)
    p.caja("b3", 810, yb, 330, "Escribes el RUT, un folio o el N° de documento → aparecen sus boletas, las pendientes ya marcadas «SÍ» → anotas UNA vez nombre, RUT y fecha de quien retira → quedan Retiradas.",
           "usuario", 12, titulo="ENTREGAR (viene un cliente)")
    p.caja("b4", 1170, yb, 310, "Si te equivocaste: ANULAR FILA (solo filas abiertas).  Para consultar: BUSCAR FOLIO y RESUMEN DEL MES.  Nada de esto modifica CUSTODIA.",
           "accion", 12, titulo="Corregir y consultar")
    p.nota(60, yb, 300, "DEVOLUCIÓN o COBRO: primero queda «Pendiente de retiro» (sigue en la caja). Cuando se retira se anotan fecha, nombre y RUT y pasa a «Retirada».", 12, "usuario")
    p.flecha([(780, yb + 40), (810, yb + 40)], punteada=True)
    p.flecha([(1140, yb + 40), (1170, yb + 40)], punteada=True)

    # ---- carril C: fin de mes
    pasos = [("1 · CARGAR GLOBAL DEL MES", "Eliges el Excel de Contabilidad e indicas el período. Cruce por folio contra CUSTODIA y la bitácora: arma POR ARQUEAR y BAJAS solo con lo que la bitácora NO explica. Cuadratura."),
             ("2 · ARQUEAR", "IMPRIMIR LISTA, buscas cada documento en las cajas y marcas RESULTADO: ENCONTRADO o NO ENCONTRADO (puedes hacerlo por partes)."),
             ("3 · CONSOLIDAR ARQUEO", "Los ENCONTRADOS entran a CUSTODIA; los NO ENCONTRADOS quedan en INCIDENCIAS; una incidencia que apareció queda RESUELTA."),
             ("4 · REVISAR BAJAS", "Por cada boleta que Contabilidad ya no informa y nadie explicó, eliges el motivo (COBRO, DEVOLUCIÓN, PRÓRROGA, CANJE, REFOLIADO, OTRO) y PROCESAR BAJAS → HISTORIAL BAJAS."),
             ("5 · CERRAR MES", "Aplica lo firme de la bitácora: ingresos → CUSTODIA; retiradas y antiguos de prórroga → HISTORIAL (quién y cuándo); reingresos; incidencias resueltas. Archiva las filas. Lo pendiente queda abierto.")]
    xs = [60, 345, 630, 915, 1200]
    for i, (t, d) in enumerate(pasos):
        p.caja("c%d" % i, xs[i], 624, 255, d, "planilla", 12, titulo=t)
    for i in range(4):
        p.der("c%d" % i, "c%d" % (i + 1))
    p.caja("c5", 1465, 624, 115, "CUSTODIA queda al día y CUADRA con la GLOBAL", "ok", 12, titulo="Mes cerrado")
    p.der("c4", "c5")
    # GLOBAL -> paso 1 (pasillo izquierdo)
    p.flecha([(60, 150), (48, 150), (48, 670), (60, 670)])
    p.nota(60, 800, 560, "En INICIO, bajo cada botón, ves el estado del paso (LISTO / PENDIENTE / EN ESPERA) y arriba el SIGUIENTE PASO. Antes de cargar, consolidar, dar de baja y cerrar, la planilla guarda un RESPALDO; si el respaldo falla, no sigue.", 12, "dato")
    p.nota(650, 800, 460, "Ejemplo noviembre: GLOBAL 20.351 = 19.798 ya en CUSTODIA + 553 POR ARQUEAR. En CUSTODIA 20.214: 416 ya no los informa Contabilidad (BAJAS).", 12, "dato")
    p.nota(1140, 800, 440, "Lo que registraste en el mes baja esas cifras: cada ingreso, devolución, cobro o prórroga anotado explica una boleta y sale de POR ARQUEAR / BAJAS.", 12, "ok")

    # ---- carril D: hojas
    hojas = [("INICIO", "Portada: 5 pasos, su estado y el SIGUIENTE PASO", "planilla"),
             ("REGISTRAR", "Llegó un correo: Tipo · N° · fecha + folios; trae los datos y dice qué pasará", "usuario"),
             ("ENTREGAR", "Viene un cliente: RUT, folio o N° docto + quién retira", "usuario"),
             ("MOVIMIENTOS", "Bitácora del mes y contadores (solo lectura)", "dato"),
             ("GLOBAL", "Base de Contabilidad del mes. NUNCA se modifica", "dato"),
             ("CUSTODIA", "Base maestra: boletas verificadas (foto del último arqueo)", "dato"),
             ("POR ARQUEAR", "GLOBAL − CUSTODIA − lo explicado: se busca en las cajas", "planilla"),
             ("BAJAS", "CUSTODIA − GLOBAL − lo explicado: se confirma el motivo", "planilla"),
             ("INCIDENCIAS", "No encontradas; vuelven cada mes hasta resolverse", "planilla"),
             ("HISTORIAL BAJAS", "Todo lo que salió: fecha, motivo, quién retiró", "dato")]
    w = 146
    for i, (t, d, tipo) in enumerate(hojas):
        p.caja("h%d" % i, 52 + i * (w + 4), 918, w, d, tipo, 11.5, titulo=t, alto=96)
    p.texto(52, 1048, "Colores de las hojas:", 12, "#1F2A44", bold=True)
    p.caja("l1", 190, 1032, 200, "Amarillo: lo escribes tú", "usuario", 11.5, alto=24, esquinas=4)
    p.caja("l2", 400, 1032, 240, "Azul: la planilla lo completa", "planilla", 11.5, alto=24, esquinas=4)
    p.caja("l3", 650, 1032, 290, "Gris: dato maestro, no se edita a mano", "dato", 11.5, alto=24, esquinas=4)
    p.texto(52, 1090, "Dentro de las hojas: VERDE = OK / ENCONTRADO · ROJO = error o revisar · ÁMBAR = pendiente o esperado · Todas las hojas están protegidas: se opera con los botones.", 12, "#44546A")
    return p

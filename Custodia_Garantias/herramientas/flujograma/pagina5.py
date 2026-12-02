"""Página 5 — Mapa de hojas, botones y colores (referencia rápida)."""
from svglib import Pagina

FILAS = [
    ("INICIO", "planilla", "Portada del ciclo", "Ver el estado de cada paso y el SIGUIENTE PASO. Desde aquí se hacen los pasos 1 a 5.",
     "1 · CARGAR GLOBAL · 2 · ARQUEAR · 3 · CONSOLIDAR ARQUEO · 4 · REVISAR BAJAS · 5 · CERRAR MES · REGISTRAR · ENTREGAR · BITÁCORA · BUSCAR FOLIO · CUSTODIA · INCIDENCIAS · GLOBAL · HISTORIAL BAJAS"),
    ("REGISTRAR", "usuario", "Llegó un correo", "Elegir el Tipo, anotar N° y fecha (una vez) y escribir o pegar los folios. La planilla trae los datos y dice qué pasará con cada uno.",
     "REVISAR · REGISTRAR LOS OK · LIMPIAR · VER BITÁCORA · ← INICIO"),
    ("ENTREGAR", "usuario", "Viene un cliente", "Escribir RUT, folio o N° de documento → boletas (pendientes marcadas SÍ) → anotar quién retira → registrar.",
     "BUSCAR · VER TODAS LAS PENDIENTES · REGISTRAR ENTREGA · LIMPIAR · ← INICIO"),
    ("MOVIMIENTOS", "dato", "Bitácora del mes", "Ver lo registrado (solo lectura), los contadores del mes y anular una fila abierta.",
     "REGISTRAR · ENTREGAR · BUSCAR FOLIO · ANULAR FILA · RESUMEN DEL MES · ← INICIO"),
    ("POR ARQUEAR", "planilla", "Arqueo físico", "Buscar cada documento en las cajas y marcar la columna amarilla RESULTADO.",
     "IMPRIMIR LISTA · 3 · CONSOLIDAR ARQUEO · BUSCAR FOLIO · ← INICIO"),
    ("BAJAS", "planilla", "Salidas sin explicar", "Elegir el motivo en la columna ACCIÓN de cada boleta confirmada.",
     "4 · PROCESAR BAJAS · BUSCAR FOLIO · ← INICIO"),
    ("INCIDENCIAS", "planilla", "No encontradas", "Solo mirar: se llena sola con CONSOLIDAR ARQUEO y se resuelve cuando la boleta llega.",
     "BUSCAR FOLIO · ← INICIO"),
    ("CUSTODIA", "dato", "Base maestra", "Consultar. Colores de F. término: rojo ≤ 30 días · naranja 31-60 · amarillo 61-90 · gris ya vencida. Fila verde = ingreso de los últimos 45 días.",
     "BUSCAR FOLIO · ← INICIO"),
    ("GLOBAL", "dato", "Base de Contabilidad", "Solo lectura. Es la del mes cargado; NUNCA se modifica.",
     "BUSCAR FOLIO · ← INICIO"),
    ("HISTORIAL BAJAS", "dato", "Lo que salió", "Consultar quién retiró y cuándo (columna Observación), con fecha, período y motivo.",
     "BUSCAR FOLIO · ← INICIO"),
]


def construir():
    p = Pagina("5 · MAPA DE HOJAS, BOTONES Y COLORES — referencia rápida",
               "Qué hay en cada hoja, qué haces ahí y con qué botones. Todas las hojas están protegidas: se opera con los botones.")
    x = [20, 200, 380, 960]
    w = [170, 170, 570, 620]
    enc = ["HOJA", "PARA QUÉ SIRVE", "QUÉ HACES AQUÍ", "BOTONES"]
    for xi, wi, t in zip(x, w, enc):
        p.banda(xi, 76, wi, t, size=13)
    y = 112
    alto = 70
    for i, (hoja, tipo, que, hace, botones) in enumerate(FILAS):
        p.caja("h%d" % i, x[0], y, w[0], "", tipo, 13, titulo=hoja, alto=alto - 6)
        p.caja("q%d" % i, x[1], y, w[1], que, "accion", 12, alto=alto - 6)
        p.caja("w%d" % i, x[2], y, w[2], hace, "accion", 12, alto=alto - 6)
        p.caja("b%d" % i, x[3], y, w[3], botones, "dato", 11.5, alto=alto - 6)
        y += alto
    # --- cuándo hago qué
    yb = y + 14
    p.banda(20, yb, 1560, "¿CUÁNDO USO CADA COSA?", size=14)
    p.caja("u1", 20, yb + 38, 505, "1. REGISTRAR: eliges el Tipo, anotas N° y fecha y pegas los folios; REVISAR (opcional) y REGISTRAR LOS OK.\n2. Si es devolución, cobro u otra salida, queda «Pendiente de retiro».\n3. Cuando la retiran: ENTREGAR (fecha, nombre y RUT).\n4. Si te equivocas: ANULAR FILA en MOVIMIENTOS.", "usuario", 12, titulo="LLEGA UN CORREO DE GARANTÍAS")
    p.caja("u2", 540, yb + 38, 505, "1. ENTREGAR → escribes el RUT, un folio o el N° de documento.\n2. Las pendientes vienen marcadas «SÍ»: cambia a NO la que no se lleva.\n3. Anotas nombre y RUT de quien retira y la fecha (una vez).\n4. REGISTRAR ENTREGA: quedan «Retiradas». Solo se entregan las que tienen devolución registrada.", "usuario", 12, titulo="VIENE UN CLIENTE A BUSCAR BOLETAS")
    p.caja("u3", 1060, yb + 38, 520, "1. Llega la GLOBAL por correo → 1 · CARGAR GLOBAL.\n2. IMPRIMIR LISTA y buscar en las cajas → marcar RESULTADO.\n3. 3 · CONSOLIDAR ARQUEO.\n4. 4 · REVISAR BAJAS → motivo → PROCESAR BAJAS.\n5. 5 · CERRAR MES. INICIO te dice cuál es el SIGUIENTE PASO.", "planilla", 12, titulo="ES FIN DE MES")
    yr = yb + 38 + 132
    p.banda(20, yr, 1560, "REGLAS DE ORO", size=14)
    reglas = [("CUSTODIA = foto", "Durante el mes no se toca. Todo lo que pasa se anota en la bitácora y se aplica al CERRAR MES."),
              ("La GLOBAL no se edita", "Se carga, se cruza y se archiva. Nunca se corrige a mano."),
              ("El cruce es por folio", "647420 = «647420» = « 0647420 ». Un folio no puede estar dos veces en CUSTODIA."),
              ("Respaldo antes de cambiar", "Antes de cargar, consolidar, dar de baja y cerrar. Si el respaldo falla, no sigue."),
              ("Si algo falla", "El mensaje dice el paso en que falló y dónde está el respaldo. Mándalo tal cual.")]
    xr = 20
    for t, d in reglas:
        p.caja("rg%s" % t[:3], xr, yr + 36, 304, d, "ok", 12, titulo=t, alto=86)
        xr += 314
    # --- colores
    yc = yr + 36 + 100
    p.texto(20, yc + 18, "Colores:", 13, "#1F2A44", bold=True)
    cs = [("Amarillo: lo escribes tú", "usuario", 210), ("Azul / blanco: la planilla lo completa", "planilla", 280), ("Verde: OK · ENCONTRADO · listo", "ok", 250),
          ("Rojo: error · revisar · NO ENCONTRADO", "error", 290), ("Ámbar: pendiente · esperado", "espera", 240), ("Gris: dato maestro / solo lectura", "dato", 240)]
    xc = 100
    for i, (t, tipo, ww) in enumerate(cs):
        p.caja("col%d" % i, xc, yc, ww, t, tipo, 11.5, alto=28, esquinas=4)
        xc += ww + 8
    return p

"""Pruebas del oráculo con datos SINTÉTICOS (sin datos reales): reglas de texto y elección del arqueo del informe.
Uso: python3 -I -W ignore prueba_oraculo.py"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import oraculo_incidencias as o  # noqa: E402

fallas = []


def chk(cond, msg):
    print(("  OK   " if cond else "  FALLA ") + msg)
    if not cond:
        fallas.append(msg)


# --- períodos: orden cronológico, no alfabético ("Abril" < "Octubre" pero "Octubre 2026" < "Abril 2027")
chk(o.clave_periodo("Octubre 2026") == 202610 and o.clave_periodo("Noviembre 2026") == 202611 and o.clave_periodo("Abril 2027") == 202704,
    "clave_periodo: Octubre 2026 = 202610 · Noviembre 2026 = 202611 · Abril 2027 = 202704")
chk(o.clave_periodo("") == 0 and o.clave_periodo("texto raro") == 0, "clave_periodo: texto que no es período = 0")

# --- clases de incidencia
chk([o.clase_incidencia(x) for x in ("NO HA INGRESADO A TESORERIA", "", "SIN DETALLE INFORMADO", "ENDOSADA PARA DEVOLUCIÓN, PERO EN SISTEMA GLOBAL APARECE COMO CERTIFICADA",
                                       "HECHO EFECTIVA. REITERA INFORMACION DESDE ARQUEOS ANTIGUOS -", "EN EL SISTEMA GLOBAL 3000 APARECE COMO CERTIFICADO DE FIANZA", "NO ENCONTRADO EN ARQUEO", "OTRO TEXTO")]
    == [1, 5, 5, 2, 3, 4, 6, 0], "clase_incidencia: las 6 clases + 'otro' + sin detalle")
chk(o.frase_normal("HECHO EFECTIVA. REITERA INFORMACION DESDE ARQUEOS ANTIGUOS -") == "Hecho efectiva. Reitera información desde arqueos antiguos",
    "frase_normal: quita el ' -' final, pone frase normal y tildes")
chk(o.frase_normal("EN EL SISTEMA GLOBAL 3000 APARECE COMO CERTIFICADO DE FIANZA") == "En el sistema GLOBAL 3000 aparece como certificado de fianza", "frase_normal: GLOBAL queda en mayúsculas")


# --- elección del arqueo: el informe de OCTUBRE no mezcla lo detectado en NOVIEMBRE (el que se está arqueando)
def inc(folio, per):
    r = [None] * 21
    r[11], r[18] = folio, per
    return {"r": r}


listas = [inc("1", "Octubre 2026"), inc("2", "Noviembre 2026"), inc("3", "Octubre 2026"), inc("4", "Noviembre 2026"), inc("5", "Octubre 2026")]
per, sel, otros = o.elegir_para_informe(listas)
chk(per == "Octubre 2026" and [d["r"][11] for d in sel] == ["1", "3", "5"] and otros == 2, "dos arqueos pendientes: por defecto el más antiguo (Octubre) y quedan fuera las de Noviembre")
per, sel, otros = o.elegir_para_informe(listas, "Noviembre 2026")
chk(per == "Noviembre 2026" and len(sel) == 2 and otros == 3, "si se pide Noviembre: solo las 2 de Noviembre")
per, sel, otros = o.elegir_para_informe([inc("9", "Octubre 2026")])
chk(per == "Octubre 2026" and len(sel) == 1 and otros == 0, "un solo arqueo: no hay nada que preguntar")
chk(o.elegir_para_informe([]) == ("", [], 0), "sin incidencias listas: no hay informe")

# --- el texto del informe nombra el arqueo de las incidencias (no la GLOBAL cargada hoy)
item = {"r": [10, 1, "123", "BANCO X", 76000000, 0, "DEUDOR Y", None, None, None, None, "555", "V", None, None, None, 1000000, "NO HA INGRESADO A TESORERIA", "Octubre 2026", "Octubre 2026", "VIGENTE"],
        "clase": 1, "base": "NO HA INGRESADO A TESORERIA", "resto": "", "falta": "", "solic": o.solicitud_base(1)}
asunto, cuerpo = o.informe([item], "Octubre 2026", "Noviembre 2026", "30-11-2026", "10-12-2026")
chk("arqueo de octubre de 2026" in asunto and "Informe de incidencias del arqueo de octubre de 2026" in cuerpo and "arqueo físico de octubre de 2026" in cuerpo
    and "(noviembre de 2026) lo mantiene vigente" in cuerpo,
    "informe: asunto y título dicen octubre de 2026; la GLOBAL de noviembre se cita solo como verificación al emitir el informe")
chk("noviembre" not in asunto.lower(), "informe: el asunto no menciona el mes que se está arqueando")

# --- SIN DETALLE: para Tesorería es el mismo caso que «no ha ingresado a Tesorería» (no se edita la columna R, que está protegida)
def fila_inc(folio, detalle):
    r = [None] * 21
    r[2], r[4], r[11], r[16], r[17], r[18], r[19], r[20] = "77", 76000000, folio, 1932560, detalle, "Octubre 2026", "Octubre 2026", "VIGENTE"
    return tuple(r)


calc = o.calcular([], [fila_inc("900001", "SIN DETALLE INFORMADO"), fila_inc("900002", "NO HA INGRESADO A TESORERIA"), fila_inc("900003", "")], [], [], {"900001", "900002", "900003"}, "Noviembre 2026")
sd, normal, vacio = calc
chk(sd["clase"] == 1 and sd["base"] == "NO HA INGRESADO A TESORERIA" and sd["sin_detalle"] and vacio["clase"] == 1 and vacio["sin_detalle"],
    "SIN DETALLE (y la incidencia sin texto) se tratan como «no ha ingresado a Tesorería»: clase 1")
chk(o.estado_x(sd) == "LISTA" and o.estado_x(vacio) == "LISTA" and o.estado_x(normal) == "LISTA", "las tres salen LISTA solas: ya no hay nada que escribir a mano")
chk(sd["solic"] == normal["solic"] and "(R)" not in o.estado_x(sd), "misma solicitud que «no ha ingresado»; ningún mensaje manda a editar la columna R")
chk("no fue ubicado en las cajas de Tesorería" in sd["fund"] and "Incidencia registrada desde octubre de 2026." in sd["fund"] and "«" not in sd["fund"],
    "el fundamento de la SIN DETALLE no cita un texto de incidencia que no existe")
chk("«No ha ingresado a Tesorería»" in normal["fund"], "el fundamento de una incidencia con texto sí lo cita")
asunto, cuerpo = o.informe([sd, normal], "Octubre 2026", "Noviembre 2026", "30-11-2026", "10-12-2026")
chk(cuerpo.count("<b>2.") == 1 and "2 documentos en garantía" in cuerpo, "informe: la SIN DETALLE queda en la MISMA sección que las «no ha ingresado» (una sola sección, 2 documentos en garantía)")

# --- una boleta «no ha ingresado» que tiene OTRO folio con el mismo N° de documento y RUT en CUSTODIA NO se separa como «posible refoliado»:
#     son documentos en garantía certificados que aún no ingresan a Tesorería y se tratan igual que las demás «no ha ingresado»
cust_mismo_docto = [tuple([None] * 2 + ["77"] + [None] * 1 + [76000000] + [None] * 6 + ["555"] + [None] * 8)]
fila_a, fila_b = fila_inc("900010", "NO HA INGRESADO A TESORERIA"), fila_inc("900011", "NO HA INGRESADO A TESORERIA")
dos = o.calcular(cust_mismo_docto, [fila_a, fila_b], [], [], {"900010", "900011"}, "Noviembre 2026")
asu2, cue2 = o.informe(dos, "Octubre 2026", "Noviembre 2026", "30-11-2026", "10-12-2026")
chk(cue2.count("<b>2.") == 1 and "2 documentos en garantía" in cue2 and "refoliado" not in cue2.lower() and "refoliado" not in dos[0]["fund"].lower() and "refoliado" not in dos[0]["solic"].lower(),
    "informe: no hay sección ni mención de «posible refoliado»; todas las «no ha ingresado» van en un solo grupo")
chk(dos[0]["solic"] == dos[1]["solic"] == o.solicitud_base(1) and dos[0]["fund"].endswith("«No ha ingresado a Tesorería»."),
    "las «no ha ingresado» llevan el mismo fundamento y la misma solicitud, tengan o no otro folio con igual N° de documento")

# --- la columna «Antecedentes» solo aparece cuando algún folio de la sección tiene algo que anotar
chk("Antecedentes" not in cue2, "informe: sin observaciones en la sección, no hay columna «Antecedentes» llena de guiones")
fila_c = list(fila_inc("900012", "NO HA INGRESADO A TESORERIA | REITERA DESDE ARQUEOS ANTIGUOS"))
conobs = o.calcular([], [fila_a, tuple(fila_c)], [], [], {"900010", "900012"}, "Noviembre 2026")
asu3, cue3 = o.informe(conobs, "Octubre 2026", "Noviembre 2026", "30-11-2026", "10-12-2026")
chk("Antecedentes" in cue3 and "Obs. de arqueos: REITERA DESDE ARQUEOS ANTIGUOS." in cue3, "informe: si un folio trae observaciones de arqueos, aparece la columna «Antecedentes» con ese texto")

# --- sin montos, sin «Contabilidad», con la Sección Boleta de Garantía y fechas en texto corrido
chk("$" not in asunto and "$" not in cuerpo and "Monto" not in cuerpo and "1.932.560" not in cuerpo, "informe: no suma ni muestra montos (arqueo por unidades de documento en garantía y folio)")
chk("Contabilidad" not in cuerpo and "Contabilidad" not in sd["fund"] and "Contabilidad" not in "".join(o.solicitud_base(c) for c in (0, 1, 2, 3, 4, 6)),
    "informe, fundamento y solicitudes no dicen «Contabilidad»")
chk("Sección Boleta de Garantía" in cuerpo and "Sección Boleta de Garantía" in sd["fund"], "se habla de la «Sección Boleta de Garantía»")
chk(asunto == "Informe de incidencias del arqueo de octubre de 2026 · 2 documentos en garantía", "asunto: «arqueo de octubre de 2026 · 2 documentos en garantía» (sin monto)")
chk(o.periodo_texto("Octubre 2026") == "octubre de 2026" and o.periodo_texto("") == "" and o.periodo_texto("texto raro") == "texto raro", "periodo_texto: «Octubre 2026» -> «octubre de 2026»")
a1, c1 = o.informe([sd], "Octubre 2026", "Noviembre 2026", "30-11-2026", "10-12-2026")
chk("1 documento en garantía" in a1 and "En total es 1 documento en garantía" in c1 and "este documento no fue ubicado" in c1 and "lo mantiene vigente" in c1 and "boleta" not in c1.replace("Sección Boleta de Garantía", ""),
    "un solo documento en garantía: el texto va en singular y concuerda en masculino")

# --- un «.» en el Fundamento o en la Solicitud cuenta como vacío (no deja pasar como LISTA)
sin_ar = dict(normal)
sin_ar["fund"] = "."
chk(o.estado_x(sin_ar) == "FALTA: presiona ARMAR FUNDAMENTOS", "un '.' en el Fundamento pide presionar ARMAR FUNDAMENTOS (no sale LISTA)")
sin_ar = dict(normal)
sin_ar["solic"] = "-"
chk(o.estado_x(sin_ar) == "FALTA: escribe la Solicitud a Garantías (columna W)", "un '-' en la Solicitud pide escribirla (no sale LISTA)")

print("RESULTADO:", "TODO OK" if not fallas else "HAY FALLAS (%d)" % len(fallas))
sys.exit(1 if fallas else 0)

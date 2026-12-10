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
        "clase": 1, "base": "NO HA INGRESADO A TESORERIA", "resto": "", "refol": False, "texto_refol": "", "falta": "", "solic": o.solicitud_base(1, False)}
asunto, cuerpo = o.informe([item], "Octubre 2026", "Noviembre 2026", "30-11-2026", "10-12-2026")
chk("arqueo de Octubre 2026" in asunto and "OCTUBRE 2026" in cuerpo and "arqueo físico de <b>Octubre 2026</b>" in cuerpo and "(Noviembre 2026) los informa como documentos vigentes" in cuerpo,
    "informe: asunto y encabezado dicen Octubre 2026; la GLOBAL de Noviembre se cita solo como verificación a la fecha")
chk("Noviembre 2026" not in asunto, "informe: el asunto no menciona el mes que se está arqueando")

# --- SIN DETALLE (clase 5): no se arma sola y NO manda a editar la columna R (está protegida); la persona escribe V y W
def fila_inc(folio, detalle):
    r = [None] * 21
    r[2], r[4], r[11], r[16], r[17], r[18], r[19], r[20] = "77", 76000000, folio, 1932560, detalle, "Octubre 2026", "Octubre 2026", "VIGENTE"
    return tuple(r)


filas_cust = []
calc = o.calcular(filas_cust, [fila_inc("900001", "SIN DETALLE INFORMADO"), fila_inc("900002", "NO HA INGRESADO A TESORERIA")], [], [], {"900001", "900002"}, "Octubre 2026")
sd, normal = calc
chk(sd["clase"] == 5 and sd["falta"] == "" and sd["fund"] == "" and sd["solic"] == "", "SIN DETALLE: la clase 5 no se arma sola (Fundamento y Solicitud quedan vacíos) y ya no pide editar la columna R")
chk(o.estado_x(sd) == "FALTA: sin detalle; escribe tú el Fundamento (V) y la Solicitud (W)", "SIN DETALLE sin texto: el mensaje manda a escribir V y W (no a la columna R)")
chk("(R)" not in o.estado_x(sd) and "Incidencia" not in o.estado_x(sd), "SIN DETALLE: el mensaje no menciona la columna R, que está protegida")
chk(o.estado_x(normal) == "LISTA", "una incidencia normal sale LISTA con su fundamento y solicitud armados")
man = {"900001": ("Folio informado por Contabilidad sin antecedente de ingreso en Tesorería; se pide revisar su recepción.", "")}
sd = o.calcular(filas_cust, [fila_inc("900001", "SIN DETALLE INFORMADO")], [], [], {"900001"}, "Octubre 2026", man)[0]
chk(o.estado_x(sd) == "FALTA: sin detalle; escribe tú la Solicitud (columna W)", "SIN DETALLE con Fundamento pero sin Solicitud: pide solo la Solicitud")
man = {"900001": (".", "Informar a Tesorería el estado del documento.")}
sd = o.calcular(filas_cust, [fila_inc("900001", "SIN DETALLE INFORMADO")], [], [], {"900001"}, "Octubre 2026", man)[0]
chk(o.estado_x(sd) == "FALTA: sin detalle; escribe tú el Fundamento (columna V)", "un '.' en el Fundamento cuenta como vacío (no deja pasar como LISTA)")
man = {"900001": ("Folio informado por Contabilidad sin antecedente de ingreso en Tesorería; se pide revisar su recepción.", "Informar a Tesorería el estado del documento.")}
sd = o.calcular(filas_cust, [fila_inc("900001", "SIN DETALLE INFORMADO")], [], [], {"900001"}, "Octubre 2026", man)[0]
chk(o.estado_x(sd) == "LISTA", "SIN DETALLE con Fundamento y Solicitud escritos a mano: LISTA")
asunto, cuerpo = o.informe([sd], "Octubre 2026", "Noviembre 2026", "30-11-2026", "10-12-2026")
chk("Fundamento: Folio informado por Contabilidad sin antecedente" in cuerpo and "Informar a Tesorería el estado del documento." in cuerpo,
    "informe: el Fundamento escrito a mano de la SIN DETALLE va en 'Antecedentes del documento' y su Solicitud en el informe")
sin_ar = dict(normal)
sin_ar["fund"] = "."
chk(o.estado_x(sin_ar) == "FALTA: presiona ARMAR FUNDAMENTOS", "un '.' en el Fundamento de una incidencia normal pide presionar ARMAR FUNDAMENTOS (no sale LISTA)")

print("RESULTADO:", "TODO OK" if not fallas else "HAY FALLAS (%d)" % len(fallas))
sys.exit(1 if fallas else 0)

"""NOTA v6.0: este oráculo reproduce el modelo de las v3.0–v5.0 (los movimientos esperan a CERRAR MES). En la v6.0 las salidas se aplican al registrar
(DEVOLUCIÓN → PARA DEVOLUCIÓN, COBRO/OTROS → HISTORIAL BAJAS) y no se actualizó aquí; los valores esperados de la v6.0 están en salida/PRUEBAS_V6.md.

Oráculo de la bitácora (v3.0): reproduce en Python, de forma independiente de Excel, las reglas de AnalizarBitacora
(estados de cada folio) y su efecto en el cruce del arqueo (POR ARQUEAR / BAJAS). Sirve para dos cosas:
  1) comprobar las reglas con datos reales (CUSTODIA de octubre + GLOBAL de noviembre + folios de los correos de Garantías);
  2) generar los valores esperados del protocolo de pruebas en Excel (PRUEBAS_V4.md).
No lee ni escribe nada del libro de control. Uso:
    python3 oraculo_bitacora.py CONTROL_CUSTODIA_GARANTIAS.xlsx Vigentes_y_Sin_Certificar_Noviembre_2026.xlsx
Requiere openpyxl.
"""
import datetime as dt
import sys

import openpyxl


def norm(v):
    try:
        return int(str(v).strip().replace(".", "").split(",")[0])
    except ValueError:
        return None


def folios(ws, fila0, col=11):
    s = set()
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        if i >= fila0 and len(r) > col:
            v = norm(r[col])
            if v:
                s.add(v)
    return s


class Bitacora:
    """Una fila = dict(fecha, tipo, folio, antiguo, retiro=(fecha, nombre, rut) | None). Se procesan en orden."""

    def __init__(self, en_custodia, en_historial, en_global, corte):
        self.C, self.H, self.G, self.corte = en_custodia, en_historial, en_global, corte
        self.ef, self.base, self.ff = {}, {}, {}
        self.filas = []          # resultado por fila: (estado, aviso/error, accion, frente_global)

    def estado(self, k):
        if k in self.ef:
            return self.ef[k]
        return "EN" if k in self.C else ("HIST" if k in self.H else "NO")

    def tocar(self, k):
        self.base.setdefault(k, "EN" if k in self.C else ("HIST" if k in self.H else "NO"))

    def global_(self, f, en_g, debe):
        reflejado = (en_g == debe)
        if f <= self.corte:
            return "OK" if reflejado else "REVISAR"
        return "REVISAR" if reflejado else "ESPERADO"

    def procesar(self, filas):
        dsal = {}
        for i, fl in enumerate(filas):
            t, k, f, kr = fl["tipo"], fl["folio"], fl["fecha"], fl.get("antiguo")
            cur, e, nuevo, acc, est, av = self.estado(k), "", "", "", "", ""
            if t == "INGRESO":
                if cur == "NO":
                    nuevo, acc, est = "NUEVO", "ADD", "Incorporado"
                elif cur in ("NUEVO", "REING", "EN", "PEND"):
                    e = "ya está registrado / en CUSTODIA"
                else:
                    e = "ya salió: usa REINGRESO"
            elif t in ("DEVOLUCION", "COBRO", "OTRA"):
                if cur in ("EN", "NUEVO", "REING"):
                    ret = fl.get("retiro")
                    n = sum(1 for x in (ret or (None, None, None)) if x)
                    if n == 0:
                        nuevo, est = "PEND", "Pendiente de retiro"
                    elif n < 3:
                        e = "falta fecha, nombre o RUT del retiro"
                    else:
                        nuevo, acc, est = "FUERA", "OUT", "Retirada"
                else:
                    e = "el folio no está disponible para salir (%s)" % cur
            elif t == "PRORROGA":
                cur2 = self.estado(kr)
                if cur2 not in ("EN", "NUEVO"):
                    e = "el folio antiguo no está disponible"
                elif cur == "NO":
                    nuevo, acc, est = "NUEVO", "PRO", "Prórroga"
                elif cur in ("EN", "NUEVO"):
                    nuevo, acc, est = cur, "PRL", "Prórroga"
                else:
                    e = "el folio nuevo ya tiene otro movimiento"
            elif t == "REINGRESO":
                if cur == "HIST":
                    nuevo, acc, est = "REING", "READD", "Reingresada"
                elif cur == "FUERA":
                    nuevo, acc, est = "EN", "NADA", "Reingresada"
                    j = dsal[k]
                    self.filas[j] = (self.filas[j][0], "anulada por reingreso", "ANULADA", "sin efecto")
                elif cur == "EN":
                    nuevo, acc, est, av = "EN", "NADA", "Reingresada", "sin salida previa registrada"
                else:
                    e = "no se puede reingresar (%s)" % cur
            if e:
                self.filas.append(("ERROR", e, "", ""))
                continue
            self.tocar(k)
            if kr:
                self.tocar(kr)
            if nuevo:
                self.ef[k] = nuevo
                self.ff[k] = f
                if nuevo in ("PEND", "FUERA"):
                    dsal[k] = i
            if t == "PRORROGA":
                self.ef[kr] = "ADJ"
                self.ff[kr] = f
            en_g = k in self.G
            if t in ("INGRESO", "REINGRESO"):
                g = self.global_(f, en_g, True)
            elif t == "PRORROGA":
                g1, g2 = self.global_(f, en_g, True), self.global_(f, kr in self.G, False)
                g = max((g1, g2), key=["OK", "ESPERADO", "REVISAR"].index)
            else:
                g = self.global_(f, en_g, False)
            self.filas.append((est, av, acc, g))
        return self.filas


def cruzar(C, G, H, bit):
    por_arquear = {k for k in G - C if k not in bit.ef and k not in H}
    explicados_ing = {k for k in G - C if k in bit.ef}
    bajas = {k for k in C - G if k not in bit.ef}
    explicadas_baj = {k for k in C - G if k in bit.ef}
    return por_arquear, explicados_ing, bajas, explicadas_baj


if __name__ == "__main__":
    o = openpyxl.load_workbook(sys.argv[1], read_only=True)
    n = openpyxl.load_workbook(sys.argv[2], read_only=True)
    C = folios(o["CUSTODIA"], 5)
    G = folios(n.worksheets[0], 1)
    H = set()
    corte = dt.date(2026, 11, 30)
    d = lambda dd, mm: dt.date(2026, mm, dd)  # noqa: E731
    F = lambda **kw: kw  # noqa: E731
    ing2608 = [823714, 823297, 823951, 823954, 823959, 823949, 823948, 824176, 824231, 824592, 824589, 824629, 824026, 823611,
               823606, 823596, 823603, 823608, 824227, 824232, 824247, 823823]
    devol = [785011, 754945, 754947, 754475, 810113, 759421, 809048, 807919, 789617, 754423, 806582, 789709, 807918]
    cobro = [703296, 704553, 706559, 707632, 707866, 707925, 708075, 708333, 708457, 708538, 708903, 709318, 709333, 709480, 709524,
             709550, 710087, 710229, 710479, 710487, 710696, 710697, 710990, 711140, 716325, 719794, 729592, 789838, 795858, 807537]
    pror = [(781432, 824403), (810421, 824528), (781871, 824545), (807967, 824557), (708415, 819114)]
    filas = [F(fecha=d(30, 11), tipo="INGRESO", folio=k) for k in ing2608]
    filas += [F(fecha=d(30, 11), tipo="DEVOLUCION", folio=k) for k in devol]
    filas += [F(fecha=d(30, 11), tipo="COBRO", folio=k, retiro=(d(30, 11), "X", "1-9")) for k in cobro if k != 707925]
    filas += [F(fecha=d(30, 11), tipo="PRORROGA", folio=nu, antiguo=an) for an, nu in pror]
    b = Bitacora(C, H, G, corte)
    res = b.procesar(filas)
    por_arq, expl_ing, bajas, expl_baj = cruzar(C, G, H, b)
    print("CUSTODIA %d · GLOBAL %d" % (len(C), len(G)))
    print("Sin bitácora:   POR ARQUEAR %d · BAJAS %d" % (len(G - C), len(C - G)))
    print("Con %d filas de bitácora (muestra de 8 correos): POR ARQUEAR %d (explicados %d) · BAJAS %d (explicadas %d)"
          % (len(filas), len(por_arq), len(expl_ing), len(bajas), len(expl_baj)))
    errores = [(i, r) for i, r in enumerate(res) if r[0] == "ERROR"]
    print("filas con error:", len(errores), errores[:5])
    from collections import Counter
    print("frente a la GLOBAL:", Counter(r[3] for r in res))

"""Carga (solo lectura) las planillas de Garantías y la CUSTODIA actual; guarda todo en un pickle de trabajo."""
import pickle, sys, datetime as dt
from openpyxl import load_workbook

U = "/root/.claude/uploads/f59cc4f2-a134-543a-9f21-f59fcd4e9ed6/"
ARCH = [("2019", "60f7e4c5-PLANILLA_GARANTIA_A_O_2019.xlsx"), ("2020-2021", "361f38b1-PLANILLA_GARANTIA_A_O_2020-2021.xlsx"),
        ("2022", "5bbb6d36-PLANILLA_GARANTIA_A_O_2022.xlsx"), ("2023-2024", "a5345937-PLANILLA_GARANTIA_A_O_2023-2024.xlsx"), ("2025", "21003e51-PLANILLA_GARANTIA_A_O_2025.xlsx"), ("2026", "ff4c5709-PLANILLA_GARANTIA_A_O_2026.xlsx")]
COLS = ["COD", "TIPO DOCUMENTO", "F_INCORP", "DOCUMENTO", "EMISOR", "RUT", "DEUDOR", "F_VENC", "FOLIO", "N_DEV", "RETIRA", "RUT_RETIRA", "F_DEV", "OBS", "RESP"]

def folio(v):
    try:
        return int(str(v).strip().replace(".", "").split(",")[0])
    except Exception:
        return None

filas = []
for anio, nombre in ARCH:
    wb = load_workbook(U + nombre, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    n = 0
    for i, r in enumerate(ws.iter_rows(min_row=2, max_col=15, values_only=True), start=2):
        d = dict(zip(COLS, r))
        d["FOLIO_N"] = folio(d["FOLIO"])
        d["ARCHIVO"] = anio
        d["FILA"] = i
        if d["FOLIO_N"] is None and all(v in (None, "") for v in r):
            continue
        filas.append(d)
        n += 1
    print(anio, ws.title, "filas leídas:", n, flush=True)

wb = load_workbook("/tmp/claude-0/-home-user-APPS-CON-PLANILLAS-/f59cc4f2-a134-543a-9f21-f59fcd4e9ed6/scratchpad/zip_in/Custodia_Garantias/CONTROL_CUSTODIA_GARANTIAS.xlsx", read_only=True, data_only=True)
CC = ["CF", "T", "DOCTO", "EMISOR", "RUT", "DV", "DEUDOR", "F_INICIO", "F_TERMINO", "CCOSTO", "GLOSA", "FOLIO", "ES", "REF", "MONEDA", "MONTO_ORIGEN", "MONTO_PESOS", "F_ING_CUST", "PERIODO", "OBS"]
cust = []
for r in wb["CUSTODIA"].iter_rows(min_row=6, max_col=20, values_only=True):
    if r[11] not in (None, ""):
        d = dict(zip(CC, r)); d["FOLIO_N"] = folio(d["FOLIO"]); cust.append(d)
glob = {}
for r in wb["GLOBAL"].iter_rows(min_row=6, max_col=17, values_only=True):
    if r[11] not in (None, ""):
        glob[folio(r[11])] = r
print("CUSTODIA:", len(cust), "GLOBAL (octubre en el libro):", len(glob))
pickle.dump({"plan": filas, "cust": cust, "glob_oct": glob}, open("datos.pkl", "wb"))

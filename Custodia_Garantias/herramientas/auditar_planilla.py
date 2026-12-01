"""Auditoría de SOLO LECTURA de CONTROL_CUSTODIA_GARANTIAS.xlsx (estructura y totales de la sección 3).
No requiere Excel. Uso:  python3 -I auditar_planilla.py <planilla.xlsx>
"""
import sys
from collections import Counter
from openpyxl import load_workbook


def hash_excel_legacy(clave: str) -> str:
    """Hash heredado de protección de hoja de Excel (4 hex)."""
    h = 0
    for i, ch in enumerate(clave, start=1):
        v = ord(ch) << i
        v = (v & 0x7FFF) | (v >> 15) & 0x7FFF
        h ^= v
    h ^= len(clave)
    h ^= 0xCE4B
    return format(h, "04X")


def norm_folio(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = s.lstrip("0")
    return s


ruta = sys.argv[1]
wb = load_workbook(ruta, data_only=False)
print("Hojas:", wb.sheetnames)
print("Hash legacy de 'tesoreria':", hash_excel_legacy("tesoreria"))

for ws in wb.worksheets:
    print("\n=====", ws.title, "=====")
    print(" dims:", ws.dimensions, "| max_row:", ws.max_row, "| max_col:", ws.max_column)
    p = ws.protection
    print(" protegida:", p.sheet, "| pwd hash:", p.password, "| autoFilter:", p.autoFilter,
          "| formatCells:", p.formatCells, "| sort:", p.sort, "| selectLocked:", p.selectLockedCells)
    print(" autofiltro:", ws.auto_filter.ref)
    print(" freeze:", ws.freeze_panes, "| merged (n):", len(ws.merged_cells.ranges))
    print(" validaciones:", [(str(dv.sqref), dv.type, dv.formula1) for dv in ws.data_validations.dataValidation])
    print(" cond. formats:", len(ws.conditional_formatting))
    # fila 1,2,5
    for r in (1, 2, 5):
        vals = [(c.coordinate, c.value) for c in ws[r] if c.value is not None]
        print(f" fila {r}:", vals[:25])
    # columnas desbloqueadas en fila 6 y 7
    desb = [c.coordinate for c in ws[6] if not c.protection.locked]
    print(" desbloqueadas fila 6:", desb)
    # fórmulas
    nform = 0
    if ws.title in ("INICIO", "POR ARQUEAR", "BAJAS", "INCIDENCIAS", "HISTORIAL BAJAS"):
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    nform += 1
        print(" celdas con fórmula (hoja chica):", nform)

# ---------- INICIO ----------
ws = wb["INICIO"]
print("\n##### INICIO celdas con valor #####")
for row in ws.iter_rows():
    for c in row:
        if c.value is not None:
            print(" ", c.coordinate, repr(c.value), "| merged" if any(c.coordinate in m for m in ws.merged_cells.ranges) else "")

# ---------- CUSTODIA ----------
def cargar(nombre, ncols):
    ws = wb[nombre]
    filas = []
    for row in ws.iter_rows(min_row=6, max_col=ncols, values_only=True):
        if row[11] is None and all(x is None for x in row):
            continue
        filas.append(row)
    return filas

cust = cargar("CUSTODIA", 20)
inc = cargar("INCIDENCIAS", 21)
glob = cargar("GLOBAL", 17)
print("\n##### CUSTODIA #####")
print(" filas:", len(cust))
montos = [r[16] for r in cust]
print(" tipos monto Q:", Counter(type(m).__name__ for m in montos))
print(" suma Q:", sum(m for m in montos if isinstance(m, (int, float))))
folios = [norm_folio(r[11]) for r in cust]
print(" folios vacíos:", sum(1 for f in folios if not f), "| repetidos:", len(folios) - len(set(folios)))
print(" tipos folio L:", Counter(type(r[11]).__name__ for r in cust))
print(" Período ingreso (S):", Counter(r[18] for r in cust).most_common(5))
print(" F. Ingreso (R) no vacías:", sum(1 for r in cust if r[17] not in (None, "")))
print(" Observación (T) no vacías:", sum(1 for r in cust if r[19] not in (None, "")))
print(" Es (M):", Counter(r[12] for r in cust))
print(" tipos Docto (C):", Counter(type(r[2]).__name__ for r in cust), "| DV (F):", Counter(type(r[5]).__name__ for r in cust))
print(" glosas que empiezan con '=':", sum(1 for r in cust if isinstance(r[10], str) and r[10].startswith("=")))
print(" ejemplo fila 6:", cust[0])
print(" ejemplo última:", cust[-1])

print("\n##### INCIDENCIAS #####")
print(" filas:", len(inc))
print(" Estado (U):", Counter(r[20] for r in inc))
print(" Período detectado (S):", Counter(r[18] for r in inc))
print(" Último período (T):", Counter(r[19] for r in inc))
print(" Incidencia (R) ejemplos:", Counter(r[17] for r in inc).most_common(3))
fc = set(folios)
fi = [norm_folio(r[11]) for r in inc]
print(" folios únicos:", len(set(fi)), "| incidencias presentes en CUSTODIA:", sum(1 for f in fi if f in fc))

print("\n##### GLOBAL #####")
print(" filas:", len(glob))
fg = [norm_folio(r[11]) for r in glob]
print(" folios vacíos:", sum(1 for f in fg if not f), "| repetidos:", len(fg) - len(set(fg)))
print(" Es:", Counter(r[12] for r in glob))
print(" suma Q:", sum(r[16] for r in glob if isinstance(r[16], (int, float))))
sg = set(fg)
print(" CUSTODIA ⊂ GLOBAL (cust en glob):", sum(1 for f in fc if f in sg), "de", len(fc))
print(" GLOBAL en CUSTODIA:", sum(1 for f in fg if f in fc))
print(" GLOBAL en INCIDENCIAS:", sum(1 for f in fg if f in set(fi)))
print(" GLOBAL sin CUSTODIA ni INCIDENCIA:", sum(1 for f in fg if f not in fc and f not in set(fi)))
print(" Cuadratura: GLOBAL =", len(glob), "= CUST", sum(1 for f in fg if f in fc), "+ INC", sum(1 for f in fg if f in set(fi)))

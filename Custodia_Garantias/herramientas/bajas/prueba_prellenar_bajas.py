"""Prueba de prellenar_bajas.py con un libro SINTÉTICO (folios inventados 900001...): no usa datos reales.
Uso: python3 -I -W ignore prueba_prellenar_bajas.py"""
import json
import os
import subprocess
import sys
import tempfile
import zipfile

from openpyxl import Workbook, load_workbook

aqui = os.path.dirname(os.path.abspath(__file__))
tmp = tempfile.mkdtemp()
wb = Workbook()
ws = wb.active
ws.title = "BAJAS"
for j, h in enumerate(["C.F", "T", "Docto.", "Emisor", "R.U.T.", "DV", "Deudor", "F.Inicio", "F.Término", "C.Costo", "Glosa", "Folio", "Es", "Ref.", "Moneda",
                       "Monto Origen", "Monto pesos", "F.Ingreso", "Período", "Alerta", "ACCIÓN", "Observación"], 1):
    ws.cell(row=5, column=j, value=h)
for i, folio in enumerate([900001, 900002, 900003, 900004], 6):
    ws.cell(row=i, column=12, value=folio)
    ws.cell(row=i, column=20, value="VENCIDA")
ws.cell(row=7, column=21, value="PRÓRROGA")                    # fila con ACCIÓN elegida: no debe cambiar
ws.cell(row=8, column=22, value="nota del usuario")             # fila con Observación ya escrita: se respeta
ent, sal, js = tmp + "/e.xlsx", tmp + "/s.xlsx", tmp + "/o.json"
wb.save(ent)
json.dump({"900001": "PRÓRROGA D.1 · 01-01-2026 · folio nuevo 900101", "900002": "REVISAR · sin antecedente <&>", "900003": "texto que no debe pisar", "999999": "no existe"},
          open(js, "w", encoding="utf-8"), ensure_ascii=False)
r = subprocess.run([sys.executable, "-I", "-W", "ignore", aqui + "/prellenar_bajas.py", ent, sal, js], capture_output=True, text=True)
print(r.stdout.strip(), r.stderr.strip())
assert r.returncode == 0, "falló el script"
o = load_workbook(sal)["BAJAS"]
assert o["V6"].value == "PRÓRROGA D.1 · 01-01-2026 · folio nuevo 900101", o["V6"].value
assert o["V7"].value == "REVISAR · sin antecedente <&>" and o["U7"].value == "PRÓRROGA", (o["V7"].value, o["U7"].value)
assert o["V8"].value == "nota del usuario", "debió respetar la Observación escrita"
assert o["V9"].value is None, "un folio fuera del JSON no se toca"
assert "1 · respetadas (ya tenían texto): 1" not in r.stdout and "escritas: 2" in r.stdout and "respetadas (ya tenían texto): 1" in r.stdout and "no están en BAJAS: 1" in r.stdout
# lo demás del archivo queda igual: mismas partes, y solo cambia la hoja
a, b = zipfile.ZipFile(ent), zipfile.ZipFile(sal)
assert a.namelist() == b.namelist()
cambiadas = [n for n in a.namelist() if a.read(n) != b.read(n)]
assert cambiadas == ["xl/worksheets/sheet1.xml"], cambiadas
# --sobrescribir pisa la que ya estaba
r2 = subprocess.run([sys.executable, "-I", "-W", "ignore", aqui + "/prellenar_bajas.py", ent, tmp + "/s2.xlsx", js, "--sobrescribir"], capture_output=True, text=True)
assert load_workbook(tmp + "/s2.xlsx")["BAJAS"]["V8"].value == "texto que no debe pisar"
print("RESULTADO: TODO OK")

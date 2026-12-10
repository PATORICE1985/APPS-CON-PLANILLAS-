"""Arma ARQUEO_APP.html: un solo archivo con la plantilla + SheetJS (Apache-2.0) incrustado, sin dependencias de internet.
Uso: python3 construir.py xlsx.core.min.js salida.html"""
import sys, os
lib, salida = sys.argv[1:3]
aqui = os.path.dirname(os.path.abspath(__file__))
html = open(os.path.join(aqui, "plantilla.html"), encoding="utf-8").read()
js = open(lib, encoding="utf-8").read().replace("</script", "<\\/script")
assert html.count("/*XLSX_LIB*/") == 1
open(salida, "w", encoding="utf-8").write(html.replace("/*XLSX_LIB*/", "/* SheetJS CE 0.18.5 · Apache-2.0 · https://sheetjs.com */\n" + js))
print("escrito", salida, round(os.path.getsize(salida) / 1024), "KB")

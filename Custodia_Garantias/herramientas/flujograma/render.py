"""Genera el flujograma (HTML -> PDF A3 horizontal + PNG de cada página). Uso: python3 render.py SALIDA_DIR [paginas...]"""
import importlib, os, subprocess, sys

QUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, QUI)
salida = sys.argv[1]
os.makedirs(salida, exist_ok=True)
nombres = sys.argv[2:] or ["pagina1", "pagina2", "pagina3", "pagina4", "pagina5"]
hojas = []
for n in nombres:
    try:
        hojas.append(importlib.import_module(n).construir().svg())
    except ModuleNotFoundError:
        print("falta", n)
html = ('<!doctype html><html lang="es"><head><meta charset="utf-8"><style>@page{size:420mm 297mm;margin:0}'
        'html,body{margin:0;padding:0;background:#fff}.p{width:420mm;height:297mm;page-break-after:always;overflow:hidden}'
        '.p svg{width:420mm;height:297mm;display:block}</style></head><body>%s</body></html>' % "".join('<div class="p">%s</div>' % h for h in hojas))
ruta_html = os.path.join(salida, "flujograma.html")
open(ruta_html, "w", encoding="utf-8").write(html)
js = """
const { chromium } = require('playwright');
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1587, height: 1123 }, deviceScaleFactor: 1.4 });
  await p.goto('file://%s');
  await p.pdf({ path: '%s', width: '420mm', height: '297mm', printBackground: true });
  const n = await p.locator('.p').count();
  for (let i = 0; i < n; i++) await p.locator('.p').nth(i).screenshot({ path: '%s/pag' + (i + 1) + '.png' });
  await b.close();
})();
""" % (ruta_html, os.path.join(salida, "flujograma.pdf"), salida)
open(os.path.join(salida, "render.js"), "w").write(js)
r = subprocess.run(["node", "render.js"], cwd=salida, capture_output=True, text=True)
print(r.stdout, r.stderr[-500:])

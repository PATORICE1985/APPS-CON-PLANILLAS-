// Genera el PDF (A4 horizontal) y un PNG por página. Uso: node render.js entrada.html SALIDA_DIR nombre.pdf
const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const [html, out, pdf] = process.argv.slice(2);
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1123, height: 794 }, deviceScaleFactor: 1.5 });
  await p.goto('file://' + path.resolve(html));
  await p.pdf({ path: path.join(out, pdf), width: '297mm', height: '210mm', printBackground: true });
  const n = await p.locator('.p').count();
  for (let i = 0; i < n; i++) await p.locator('.p').nth(i).screenshot({ path: path.join(out, 'pag' + (i + 1) + '.png') });
  await b.close();
})();

// Genera el PDF y los PNG de la maqueta. Uso: node render.js SALIDA_DIR
const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const out = process.argv[2];
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1123, height: 794 }, deviceScaleFactor: 1.6 });
  await p.goto('file://' + path.resolve(__dirname, 'maqueta.html'));
  await p.pdf({ path: path.join(out, 'MAQUETA_flujo_diario_v5.pdf'), width: '297mm', height: '210mm', printBackground: true });
  const n = await p.locator('.p').count();
  for (let i = 0; i < n; i++) await p.locator('.p').nth(i).screenshot({ path: path.join(out, 'maq' + (i + 1) + '.png') });
  await b.close();
})();

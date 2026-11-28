// Capture PNG de la maquette : node outils/capture.js
const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1600, height: 1720 }, deviceScaleFactor: 1 });
  await p.goto('file://' + path.resolve(__dirname, '../docs/maquette_page.html'));
  await p.screenshot({ path: path.resolve(__dirname, '../docs/maquette_page.png'), fullPage: true });
  console.log('docs/maquette_page.png, hauteur', await p.evaluate(() => document.body.scrollHeight));
  await b.close();
})();

// Capture PNG de la maquette de référence : node outils/capture_reference.js
const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1600, height: 1000 } });
  await p.goto('file://' + path.resolve(__dirname, '../docs/reference_dashboard.html'));
  await p.waitForTimeout(3000);
  await p.screenshot({ path: path.resolve(__dirname, '../docs/reference_dashboard.png'), fullPage: true });
  await b.close();
})();

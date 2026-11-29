const { chromium } = require('playwright'); const path = require('path');
(async () => { const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1600, height: 900 }, deviceScaleFactor: 1 });
for (const s of ['V1','V2','V3','V4','V5']) { await p.goto('file://' + path.resolve(__dirname, `../docs/inspiration_visuels/planche_${s}.html`));
  await p.screenshot({ path: path.resolve(__dirname, `../docs/inspiration_visuels/planche_${s}.png`), fullPage: true }); }
await b.close(); })();

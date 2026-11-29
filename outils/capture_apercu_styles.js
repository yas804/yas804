const { chromium } = require('playwright'); const path = require('path');
(async () => { const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1600, height: 900 } });
for (const s of ['A','B','C']) for (const n of ['rapport','produit']) {
  await p.goto('file://' + path.resolve(__dirname, `../docs/style_${s}_${n}.html`));
  await p.screenshot({ path: path.resolve(__dirname, `../docs/style_${s}_${n}.png`), fullPage: true }); }
await b.close(); })();

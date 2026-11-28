const { chromium } = require('playwright'); const path = require('path');
(async () => { const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1600, height: 900 }, deviceScaleFactor: 1 });
for (const s of ['A', 'B', 'C']) { await p.goto('file://' + path.resolve(__dirname, `../docs/style_${s}.html`));
  await p.screenshot({ path: path.resolve(__dirname, `../docs/style_${s}.png`), fullPage: true }); }
await b.close(); })();

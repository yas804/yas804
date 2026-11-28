const { chromium } = require('playwright'); const path = require('path');
(async () => { const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1600, height: 1000 }, deviceScaleFactor: 1 });
await p.goto('file://' + path.resolve(__dirname, '../docs/apercu_rapport.html'));
await p.screenshot({ path: path.resolve(__dirname, '../docs/apercu_rapport.png'), fullPage: true });
await p.goto('file://' + path.resolve(__dirname, '../docs/apercu_produit.html'));
await p.screenshot({ path: path.resolve(__dirname, '../docs/apercu_produit.png'), fullPage: true }); await b.close(); })();

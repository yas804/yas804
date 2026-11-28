const { chromium } = require('playwright'); const path = require('path');
(async () => { const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1600, height: 900 } });
await p.goto('file://' + path.resolve(__dirname, '../docs/apercu_produit_cartes.html'));
await p.screenshot({ path: path.resolve(__dirname, '../docs/apercu_produit_cartes.png'), fullPage: true }); await b.close(); })();

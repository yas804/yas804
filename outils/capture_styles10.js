const { chromium } = require('playwright'); const path = require('path');
(async () => { const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1600, height: 900 } });
await p.goto('file://' + path.resolve(__dirname, '../docs/styles_10.html'));
await p.screenshot({ path: path.resolve(__dirname, '../docs/styles_10.png'), fullPage: true }); await b.close(); })();

const { chromium } = require('playwright');
(async () => {
  const shots = JSON.parse(process.argv[2]);
  const b = await chromium.launch({ args: ['--use-angle=swiftshader','--enable-unsafe-swiftshader','--ignore-gpu-blocklist'] });
  const p = await b.newPage({ viewport: { width: 1600, height: 1100 }, deviceScaleFactor: +(process.env.DSF||1) });
  p.on('console', m => console.log('console:', m.text())); p.on('pageerror', e => console.log('ERR', e.message));
  for (const [name, q] of shots) {
    const t = Date.now();
    await p.goto('http://localhost:8765/index.html?' + q);
    await p.waitForFunction('window.__done === true', null, { timeout: 300000 });
    await p.screenshot({ path: `out/${name}.png` });
    console.log(name, (Date.now() - t) / 1000 + 's');
  }
  await b.close();
})();

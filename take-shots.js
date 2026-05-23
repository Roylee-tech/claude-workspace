const { chromium } = require('playwright');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1080, height: 1920 } });
  await page.goto('http://localhost:3003/');
  await page.waitForTimeout(5000);
  
  const times = [0.5, 2.5, 5.0, 8.0];
  for (const t of times) {
    await page.evaluate((time) => {
      const tl = window.__timelines && window.__timelines['mcp-explainer'];
      if (tl) tl.seek(time, false);
    }, t);
    await page.waitForTimeout(1200);
    await page.screenshot({ path: `shot-${t}s.png` });
    console.log('shot', t);
  }
  await browser.close();
})();

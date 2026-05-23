const { chromium } = require('playwright');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1080, height: 1920 } });
  
  await page.goto('http://localhost:3003/');
  await page.waitForTimeout(4000);
  
  // Check readiness via evaluate instead of waitForFunction
  let ready = false;
  for (let i = 0; i < 20; i++) {
    ready = await page.evaluate(() => window.__timelines && window.__timelines['mcp-explainer']);
    if (ready) break;
    await page.waitForTimeout(500);
  }
  
  if (!ready) {
    console.log('Timeline not ready');
    await browser.close();
    return;
  }
  
  const times = [0.5, 2.5, 5.0, 8.0];
  for (const t of times) {
    await page.evaluate((time) => {
      const tl = window.__timelines['mcp-explainer'];
      if (tl) tl.seek(time, false);
    }, t);
    await page.waitForTimeout(1000);
    await page.screenshot({ path: `local-frame-${t}s.png` });
    console.log('Captured', t);
  }
  
  await browser.close();
  console.log('All done');
})();

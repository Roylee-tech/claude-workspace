const { chromium } = require('playwright');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1080, height: 1920 } });
  
  await page.goto('http://localhost:3003/');
  await page.waitForTimeout(3000);
  
  // Wait for GSAP and timeline
  await page.waitForFunction(() => {
    return window.__timelines && window.__timelines['mcp-explainer'];
  }, { timeout: 15000 });
  
  const times = [0.5, 2.5, 5.0, 8.0];
  for (const t of times) {
    await page.evaluate((time) => {
      const tl = window.__timelines['mcp-explainer'];
      if (tl) tl.seek(time, false);
    }, t);
    await page.waitForTimeout(1000);
    await page.screenshot({ path: `local-frame-${t}s.png` });
  }
  
  await browser.close();
  console.log('Done');
})();

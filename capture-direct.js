const { chromium } = require('playwright');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1080, height: 1920 } });
  
  const url = 'http://localhost:3002/api/projects/my%20claude/preview/comp/index.html';
  await page.goto(url);
  
  // Wait for timeline
  await page.waitForFunction(() => {
    return window.__timelines && window.__timelines['mcp-explainer'];
  }, { timeout: 10000 });
  
  const times = [0.5, 2.5, 5.0, 8.0];
  for (const t of times) {
    await page.evaluate((time) => {
      const tl = window.__timelines['mcp-explainer'];
      if (tl) tl.seek(time, false);
    }, t);
    await page.waitForTimeout(800);
    await page.screenshot({ path: `frame-direct-${t}s.png`, fullPage: false });
  }
  
  await browser.close();
  console.log('Screenshots saved');
})();

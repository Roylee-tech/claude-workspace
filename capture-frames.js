const { chromium } = require('playwright');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
  
  // Go to studio and wait for iframe
  await page.goto('http://localhost:3002');
  await page.waitForTimeout(3000);
  
  const iframeElement = await page.$('iframe');
  let targetPage = page;
  
  if (iframeElement) {
    const iframe = await iframeElement.contentFrame();
    if (iframe) {
      targetPage = iframe;
    }
  }
  
  // Wait for timeline to be ready
  await targetPage.waitForFunction(() => {
    return window.__timelines && window.__timelines['mcp-explainer'];
  }, { timeout: 10000 });
  
  const times = [0.5, 2.5, 5.0, 8.0];
  for (const t of times) {
    await targetPage.evaluate((time) => {
      const tl = window.__timelines['mcp-explainer'];
      if (tl) tl.seek(time, false);
    }, t);
    await targetPage.waitForTimeout(600);
    
    // Screenshot the preview panel only via the iframe
    const buffer = await targetPage.screenshot({ path: `preview-${t}s.png` });
  }
  
  await browser.close();
  console.log('Done');
})();

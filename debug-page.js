const { chromium } = require('playwright');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1080, height: 1920 } });
  
  await page.goto('http://localhost:3003/');
  await page.waitForTimeout(5000);
  
  const result = await page.evaluate(() => {
    return {
      hasGSAP: typeof gsap !== 'undefined',
      hasTimeline: window.__timelines !== undefined,
      timelineKeys: window.__timelines ? Object.keys(window.__timelines) : null,
      gsapVersion: typeof gsap !== 'undefined' ? gsap.version : null
    };
  });
  
  console.log(result);
  
  await page.screenshot({ path: 'debug-page.png' });
  await browser.close();
})();

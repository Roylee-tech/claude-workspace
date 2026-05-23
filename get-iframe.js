const { chromium } = require('playwright');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage();
  await page.goto('http://localhost:3002');
  await page.waitForTimeout(3000);
  
  const iframes = await page.locator('iframe').all();
  console.log('Found', iframes.length, 'iframe(s)');
  
  for (let i = 0; i < iframes.length; i++) {
    const src = await iframes[i].getAttribute('src');
    console.log('iframe', i, 'src:', src);
  }
  
  await browser.close();
})();

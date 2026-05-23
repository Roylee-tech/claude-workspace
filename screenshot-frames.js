const { chromium } = require('playwright');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } });
  await page.goto('http://localhost:3002');
  await page.waitForTimeout(4000);

  const times = [0.5, 2.5, 5.0, 8.0];
  for (const t of times) {
    // Try to seek timeline via window.__hyperframes orStudio controls
    await page.evaluate((time) => {
      const slider = document.querySelector('input[type="range"]');
      if (slider) {
        slider.value = time;
        slider.dispatchEvent(new Event('input', { bubbles: true }));
      }
      // Also try direct API
      if (window.__hyperframes && window.__hyperframes.seek) {
        window.__hyperframes.seek(time);
      }
    }, t);
    await page.waitForTimeout(800);
    await page.screenshot({ path: `frame-${t}s.png` });
  }

  await browser.close();
})();

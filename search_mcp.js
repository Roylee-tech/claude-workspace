const { chromium } = require('playwright');
const fs = require('fs');

(async () => {
  const browser = await chromium.launch({ headless: true });
  const context = await browser.newContext({
    locale: 'zh-CN',
    userAgent: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    viewport: { width: 1920, height: 1080 }
  });
  const page = await context.newPage();

  // 使用 Bing 搜索（百度有反爬虫）
  await page.goto('https://cn.bing.com/search?q=MCP模型上下文协议+Anthropic', { waitUntil: 'domcontentloaded' });
  await page.waitForTimeout(3000);

  const pageTitle = await page.title();
  console.log('页面标题:', pageTitle);

  // 提取搜索结果
  const results = await page.evaluate(() => {
    const items = [];
    const containers = document.querySelectorAll('.b_algo');
    containers.forEach((el, idx) => {
      if (idx >= 8) return;
      const titleEl = el.querySelector('h2 a');
      const abstractEl = el.querySelector('.b_caption p, p');
      if (titleEl) {
        items.push({
          title: titleEl.innerText.trim(),
          href: titleEl.href,
          abstract: abstractEl ? abstractEl.innerText.trim() : ''
        });
      }
    });
    return items;
  });

  console.log('找到搜索结果:', results.length);
  results.forEach((r, i) => console.log(`${i + 1}. ${r.title}\n   ${r.href}\n`));

  if (results.length === 0) {
    console.log('未找到结果，尝试备用方案...');
    await browser.close();
    process.exit(1);
  }

  // 选择前两篇优质结果（排除 bing、知乎、菜鸟教程）
  const selected = results
    .filter(r => !r.href.includes('bing.com') && !r.href.includes('zhihu.com') && !r.href.includes('runoob.com'))
    .slice(0, 2);
  console.log('\n选中文章:');
  selected.forEach((r, i) => console.log(`${i + 1}. ${r.title} - ${r.href}`));

  let mdContent = '# 什么是 MCP（模型上下文协议）\n\n> 本文整理自网络搜索，汇总了两篇优质内容的要点。\n\n';

  for (let i = 0; i < selected.length; i++) {
    const r = selected[i];
    mdContent += `## 来源 ${i + 1}：${r.title}\n\n`;
    mdContent += `- **链接**: ${r.href}\n`;
    mdContent += `- **摘要**: ${r.abstract}\n\n`;
    mdContent += `### 正文内容\n\n`;

    try {
      const articlePage = await context.newPage();
      await articlePage.goto(r.href, { waitUntil: 'domcontentloaded', timeout: 20000 });
      await articlePage.waitForTimeout(3000);

      const articleData = await articlePage.evaluate(() => {
        // 尝试多种正文容器选择器
        const selectors = [
          'article',
          'main',
          '.post-content',
          '.entry-content',
          '.article-content',
          '#article',
          '.content',
          '[class*="article"]',
          '[class*="content"]',
          '.rich_media_content', // 微信公众号
          '.QuestionRichText', // 知乎
          '.Post-RichTextContainer',
        ];
        let text = '';
        for (const sel of selectors) {
          const el = document.querySelector(sel);
          if (el) {
            const t = el.innerText.trim();
            if (t.length > text.length) text = t;
          }
        }
        if (!text || text.length < 100) {
          text = document.body.innerText.trim();
        }
        // 清理
        return text
          .replace(/(\n\s*){3,}/g, '\n\n')
          .substring(0, 6000);
      });

      mdContent += articleData + '\n\n---\n\n';
      await articlePage.close();
    } catch (e) {
      mdContent += `（无法提取该页面内容：${e.message}）\n\n---\n\n`;
    }
  }

  fs.writeFileSync('什么是MCP.md', mdContent, 'utf-8');
  console.log('\n已保存到文件: 什么是MCP.md');

  await browser.close();
})();

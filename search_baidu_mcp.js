const { spawn } = require('child_process');
const fs = require('fs');

class MCPClient {
  constructor() {
    this.nextId = 1;
    this.pending = new Map();
    this.buffer = '';
  }

  start() {
    this.child = spawn('cmd', ['/c', 'npx', '-y', '@playwright/mcp@latest'], {
      stdio: ['pipe', 'pipe', 'pipe']
    });
    this.child.stdout.on('data', (data) => this.onData(data));
    this.child.stderr.on('data', (data) => {
      const msg = data.toString().trim();
      if (msg) console.error('[server]', msg.substring(0, 200));
    });
    return new Promise((resolve, reject) => {
      this.child.on('error', reject);
      setTimeout(resolve, 800);
    });
  }

  onData(data) {
    this.buffer += data.toString();
    const lines = this.buffer.split('\n');
    this.buffer = lines.pop();
    for (const line of lines) {
      if (!line.trim()) continue;
      try {
        const msg = JSON.parse(line);
        if (msg.id !== undefined && this.pending.has(msg.id)) {
          const { resolve, reject } = this.pending.get(msg.id);
          this.pending.delete(msg.id);
          if (msg.error) reject(new Error(msg.error.message || JSON.stringify(msg.error)));
          else resolve(msg.result);
        }
      } catch (e) { /* ignore non-json */ }
    }
  }

  async call(method, params = {}) {
    const id = this.nextId++;
    const request = { jsonrpc: '2.0', id, method, params };
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      this.child.stdin.write(JSON.stringify(request) + '\n');
      setTimeout(() => {
        if (this.pending.has(id)) {
          this.pending.delete(id);
          reject(new Error(`Timeout: ${method}`));
        }
      }, 30000);
    });
  }

  async tool(name, args = {}) {
    const result = await this.call('tools/call', { name, arguments: args });
    if (result.content && result.content[0]) {
      let text = result.content[0].text || result.content[0].data || JSON.stringify(result.content);
      // 清理 Playwright MCP evaluate 的元数据包装
      if (name === 'browser_evaluate' && text.includes('### Result')) {
        const match = text.match(/### Result\n([\s\S]*?)(?:\n### Ran Playwright code|\n### Page)/);
        if (match) {
          let cleaned = match[1].trim();
          // 如果是被双引号包裹的 JSON 字符串，尝试去掉外层引号并解析
          if (cleaned.startsWith('"') && cleaned.endsWith('"')) {
            try { cleaned = JSON.parse(cleaned); } catch (e) {}
          }
          return cleaned;
        }
      }
      return text;
    }
    return result;
  }

  async init() {
    await this.call('initialize', {
      protocolVersion: '2024-11-05',
      capabilities: {},
      clientInfo: { name: 'search-client', version: '1.0.0' }
    });
    this.child.stdin.write(JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }) + '\n');
  }

  stop() {
    if (this.child) {
      this.child.stdin.end();
      this.child.kill();
    }
  }
}

(async () => {
  const client = new MCPClient();
  try {
    console.log('1. 启动 Playwright MCP...');
    await client.start();
    await client.init();

    // 使用 Bing 搜索更稳定（百度有反爬）
    console.log('2. 导航到 Bing 搜索...');
    await client.tool('browser_navigate', {
      url: 'https://cn.bing.com/search?q=' + encodeURIComponent('什么是 MCP 模型上下文协议')
    });
    await new Promise(r => setTimeout(r, 3000));

    console.log('3. 提取搜索结果...');
    const evalResult = await client.tool('browser_evaluate', {
      function: `() => {
        return Array.from(document.querySelectorAll('.b_algo')).slice(0, 10).map(el => {
          const a = el.querySelector('h2 a');
          const p = el.querySelector('.b_caption p, p');
          return {
            title: a ? a.innerText.trim() : '',
            href: a ? a.href : '',
            abstract: p ? p.innerText.trim().substring(0, 250) : ''
          };
        }).filter(x => x.title && x.href && !x.href.includes('bing.com'));
      }`
    });

    let results;
    try {
      // evaluate 返回的可能是 JSON 字符串，也可能被包裹在 markdown 中
      const match = evalResult.match(/```json\n([\s\S]*?)\n```/) || evalResult.match(/\[[\s\S]*\]/);
      const jsonStr = match ? match[0] : evalResult;
      results = JSON.parse(jsonStr);
    } catch (e) {
      console.log('解析结果失败，原始内容前300字:', evalResult.substring(0, 300));
      throw e;
    }

    console.log('   找到', results.length, '条结果');
    results.forEach((r, i) => console.log(`   ${i+1}. ${r.title}`));

    // 选择优质内容（排除微软、必应、知乎、菜鸟），多选几篇作为备用
    const selected = results
      .filter(r => !r.href.includes('microsoft.com') && !r.href.includes('bing.com') && !r.href.includes('zhihu.com') && !r.href.includes('runoob.com'))
      .slice(0, 4);

    console.log('\n4. 选中文章:');
    selected.forEach((r, i) => console.log(`   ${i+1}. ${r.title}\n      ${r.href}`));

    let mdContent = '# 什么是 MCP（模型上下文协议）\n\n> 本文通过 Playwright MCP 自动搜索 Bing 并整理。\n\n';

    let successCount = 0;
    for (let i = 0; i < selected.length && successCount < 2; i++) {
      const r = selected[i];
      mdContent += `## 来源 ${successCount + 1}：${r.title}\n\n`;
      mdContent += `- **链接**: ${r.href}\n`;
      mdContent += `- **摘要**: ${r.abstract}\n\n`;
      mdContent += `### 正文内容\n\n`;

      try {
        console.log(`5.${successCount+1} 打开文章: ${r.title.substring(0, 40)}...`);
        const navResult = await client.tool('browser_navigate', { url: r.href });
        await new Promise(r => setTimeout(r, 4000));

        // 检查是否加载失败（chrome-error 页面）
        if (navResult.includes('chrome-error://') || navResult.includes('ERR_')) {
          console.log('   页面无法访问，跳过...');
          mdContent += `（页面无法访问）\n\n---\n\n`;
          continue;
        }

        const articleText = await client.tool('browser_evaluate', {
          function: `() => {
            const selectors = [
              'article', 'main', '.post-content', '.entry-content',
              '.article-content', '#article', '.content',
              '[class*="article"]', '[class*="content"]',
              '.rich_media_content', '.QuestionRichText', '.Post-RichTextContainer'
            ];
            let text = '';
            for (const sel of selectors) {
              const el = document.querySelector(sel);
              if (el) {
                const t = el.innerText.trim();
                if (t.length > text.length) text = t;
              }
            }
            if (!text || text.length < 100) text = document.body.innerText.trim();
            return text.split(String.fromCharCode(10)).map(s => s.trim()).filter(Boolean).join(String.fromCharCode(10,10)).substring(0, 10000);
          }`
        });

        mdContent += articleText + '\n\n---\n\n';
        successCount++;
      } catch (e) {
        console.log('   提取失败:', e.message);
        mdContent += `（无法提取该页面内容：${e.message}）\n\n---\n\n`;
      }
    }

    const outFile = '什么是MCP-整理.md';
    fs.writeFileSync(outFile, mdContent, 'utf-8');
    console.log(`\n✅ 已保存到: ${outFile}`);
  } catch (err) {
    console.error('\n❌ 出错:', err.message);
    process.exitCode = 1;
  } finally {
    client.stop();
  }
})();

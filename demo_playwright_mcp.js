const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');

// 通过 JSON-RPC over stdio 与 Playwright MCP 服务器通信
class MCPClient {
  constructor() {
    this.nextId = 1;
    this.pending = new Map();
    this.buffer = '';
  }

  start() {
    // Windows 下必须通过 cmd /c 启动 npx
    this.child = spawn('cmd', ['/c', 'npx', '-y', '@playwright/mcp@latest'], {
      stdio: ['pipe', 'pipe', 'pipe']
    });

    this.child.stdout.on('data', (data) => this.onData(data));
    this.child.stderr.on('data', (data) => {
      const msg = data.toString().trim();
      if (msg) console.error('[server stderr]', msg.substring(0, 200));
    });

    return new Promise((resolve, reject) => {
      this.child.on('error', reject);
      setTimeout(resolve, 500); // 给服务器一点启动时间
    });
  }

  onData(data) {
    this.buffer += data.toString();
    const lines = this.buffer.split('\n');
    this.buffer = lines.pop(); // 保留未完整的一行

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
      } catch (e) {
        console.log('[server stdout]', line.substring(0, 150));
      }
    }
  }

  async call(method, params = {}) {
    const id = this.nextId++;
    const request = { jsonrpc: '2.0', id, method, params };

    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      this.child.stdin.write(JSON.stringify(request) + '\n');
      // 30 秒超时
      setTimeout(() => {
        if (this.pending.has(id)) {
          this.pending.delete(id);
          reject(new Error(`Request ${method} timed out`));
        }
      }, 30000);
    });
  }

  async init() {
    const result = await this.call('initialize', {
      protocolVersion: '2024-11-05',
      capabilities: {},
      clientInfo: { name: 'demo-client', version: '1.0.0' }
    });
    console.log('服务器信息:', result.serverInfo.name, result.serverInfo.version);
    // 发送 initialized 通知
    this.child.stdin.write(JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }) + '\n');
    return result;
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
    console.log('1. 启动 Playwright MCP 服务器...');
    await client.start();

    console.log('2. 初始化连接...');
    await client.init();

    console.log('3. 导航到 example.com...');
    await client.call('tools/call', {
      name: 'browser_navigate',
      arguments: { url: 'https://example.com' }
    });
    console.log('   页面加载完成');

    console.log('4. 等待 1 秒确保渲染稳定...');
    await new Promise(r => setTimeout(r, 1000));

    console.log('5. 获取页面可访问性快照...');
    const snapshot = await client.call('tools/call', {
      name: 'browser_snapshot',
      arguments: {}
    });
    console.log('   快照内容长度:', snapshot.content[0].text.length);
    console.log('   前 300 字符:\n   ', snapshot.content[0].text.substring(0, 300).replace(/\n/g, '\n    '));

    console.log('6. 截取页面截图...');
    const screenshot = await client.call('tools/call', {
      name: 'browser_take_screenshot',
      arguments: { raw: false }
    });
    const imgData = screenshot.content.find(c => c.type === 'image')?.data;
    if (imgData) {
      const imgPath = path.join(__dirname, 'screenshot-example.png');
      fs.writeFileSync(imgPath, Buffer.from(imgData, 'base64'));
      console.log('   截图已保存:', imgPath);
    } else {
      console.log('   截图返回格式:', JSON.stringify(screenshot.content.map(c => c.type)));
    }

    console.log('7. 获取当前页面标题...');
    const titleResult = await client.call('tools/call', {
      name: 'browser_evaluate',
      arguments: { expression: 'document.title' }
    });
    console.log('   页面标题:', titleResult.content[0].text);

    console.log('\n✅ 演示完成！Playwright MCP 工作正常。');
  } catch (err) {
    console.error('\n❌ 出错:', err.message);
    process.exitCode = 1;
  } finally {
    client.stop();
  }
})();

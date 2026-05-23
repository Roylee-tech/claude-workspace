const PptxGenJS = require("pptxgenjs");

const pptx = new PptxGenJS();
pptx.defineLayout({ name: "CUSTOM", width: "13.333", height: "7.5" });
pptx.layout = "CUSTOM";

// Color scheme
const DARK = "1a1a2e";
const ACCENT = "0f3460";
const HIGHLIGHT = "16213e";
const GOLD = "e94560";
const WHITE = "FFFFFF";
const LIGHT_GRAY = "f0f0f0";
const MED_GRAY = "cccccc";
const TEXT_DARK = "2d2d2d";
const TEXT_LIGHT = "f8f8f8";
const BLUE_ACCENT = "4da6ff";

// Master slide helper
function addSlide(pptx, bgColor = DARK) {
  const slide = pptx.addSlide();
  slide.background = { fill: bgColor };
  return slide;
}

function addFooter(slide, slideNum) {
  slide.addText(`${slideNum} / 11`, {
    x: 11.5, y: 7.0, w: 1.5, h: 0.35,
    fontSize: 10, color: MED_GRAY, fontFace: "Microsoft YaHei", align: "right"
  });
}

// ===== Slide 1: Title =====
(function() {
  const s = pptx.addSlide();
  s.background = { fill: DARK };

  // Decorative line
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 2.6, w: 0.06, h: 1.8, fill: { color: GOLD } });

  s.addText("什么是 MCP", {
    x: 1.0, y: 2.2, w: 10, h: 1.2,
    fontSize: 48, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addText("模型上下文协议  (Model Context Protocol)", {
    x: 1.0, y: 3.3, w: 10, h: 0.7,
    fontSize: 22, color: MED_GRAY, fontFace: "Microsoft YaHei"
  });
  s.addText("AI 应用程序与外部服务的标准化通信协议", {
    x: 1.0, y: 4.0, w: 10, h: 0.5,
    fontSize: 16, color: BLUE_ACCENT, fontFace: "Microsoft YaHei"
  });
  s.addText("2026 年 5 月", {
    x: 1.0, y: 5.5, w: 5, h: 0.4,
    fontSize: 14, color: MED_GRAY, fontFace: "Microsoft YaHei"
  });
})();

// ===== Slide 2: MCP 概述 =====
(function() {
  const s = addSlide(pptx);
  s.addText("MCP 概述", {
    x: 0.6, y: 0.4, w: 6, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.5, h: 0.04, fill: { color: GOLD } });

  const items = [
    ["定义", "MCP（Model Context Protocol）是 AI 应用程序的标准化层，可与外部服务（工具、数据库、预定义模板）进行有效通信"],
    ["诞生", "由 Anthropic 于 2024 年推出，2025 年 12 月捐赠给 Linux 基金会"],
    ["目标", "允许 AI 智能体感知上下文，同时遵守工具集成的标准化协议"],
    ["定位", "MCP 不是智能体框架，而是智能体访问工具的标准化整合层"]
  ];

  items.forEach((item, i) => {
    const y = 1.6 + i * 1.25;
    s.addShape(pptx.ShapeType.roundRect, {
      x: 0.6, y: y, w: 11.8, h: 1.05,
      fill: { color: HIGHLIGHT }, rectRadius: 0.1
    });
    s.addText(item[0], {
      x: 1.0, y: y + 0.1, w: 1.8, h: 0.35,
      fontSize: 14, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
    });
    s.addText(item[1], {
      x: 1.0, y: y + 0.48, w: 10.8, h: 0.5,
      fontSize: 13, color: TEXT_LIGHT, fontFace: "Microsoft YaHei"
    });
  });

  addFooter(s, 2);
})();

// ===== Slide 3: USB-C 类比 =====
(function() {
  const s = addSlide(pptx);
  s.addText("MCP = AI 世界的 USB-C", {
    x: 0.6, y: 0.4, w: 10, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.5, h: 0.04, fill: { color: GOLD } });

  s.addText("就像 USB-C 为硬件提供统一连接标准...\nMCP 为 AI 模型提供标准化的工具和数据连接", {
    x: 0.8, y: 1.8, w: 11, h: 1.0,
    fontSize: 18, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", align: "center"
  });

  // Two columns
  s.addShape(pptx.ShapeType.roundRect, { x: 1.5, y: 3.2, w: 4.8, h: 3.0, fill: { color: HIGHLIGHT }, rectRadius: 0.15 });
  s.addText("🔌  USB-C", {
    x: 1.5, y: 3.4, w: 4.8, h: 0.6,
    fontSize: 18, bold: true, color: GOLD, fontFace: "Microsoft YaHei", align: "center"
  });
  s.addText(["• 统一物理接口标准", "• 即插即用", "• 连接各种硬件设备", "• 供电 + 数据传输", "• 减少线缆种类"].join("\n"), {
    x: 1.8, y: 4.1, w: 4.2, h: 2.0,
    fontSize: 14, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 28
  });

  s.addShape(pptx.ShapeType.roundRect, { x: 7.0, y: 3.2, w: 4.8, h: 3.0, fill: { color: HIGHLIGHT }, rectRadius: 0.15 });
  s.addText("🤖  MCP", {
    x: 7.0, y: 3.4, w: 4.8, h: 0.6,
    fontSize: 18, bold: true, color: GOLD, fontFace: "Microsoft YaHei", align: "center"
  });
  s.addText(["• 统一工具集成标准", "• 即插即用工具", "• 连接各种数据源/API", "• 上下文 + 工具调用", "• 减少自定义整合代码"].join("\n"), {
    x: 7.3, y: 4.1, w: 4.2, h: 2.0,
    fontSize: 14, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 28
  });

  addFooter(s, 3);
})();

// ===== Slide 4: 为什么需要 MCP =====
(function() {
  const s = addSlide(pptx);
  s.addText("为什么需要 MCP？", {
    x: 0.6, y: 0.4, w: 8, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.5, h: 0.04, fill: { color: GOLD } });

  // Problem box
  s.addShape(pptx.ShapeType.roundRect, {
    x: 0.6, y: 1.7, w: 5.6, h: 3.4,
    fill: { color: "3d1a2e" }, rectRadius: 0.1
  });
  s.addText("❌  没有 MCP 的困境", {
    x: 1.0, y: 1.9, w: 5.0, h: 0.5,
    fontSize: 16, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
  });
  s.addText([
    "• 每个工具的 API 构建方式不同",
    "• 需要为每个工具编写自定义整合代码",
    "• 工具输出格式不统一，工作流容易崩溃",
    "• 手动管理 API 密钥和工具权限",
    "• 工具间依赖关系脆弱，边界情况易出错"
  ].join("\n"), {
    x: 1.0, y: 2.5, w: 4.8, h: 2.4,
    fontSize: 13, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 26
  });

  // Solution box
  s.addShape(pptx.ShapeType.roundRect, {
    x: 6.8, y: 1.7, w: 5.6, h: 3.4,
    fill: { color: "0d2818" }, rectRadius: 0.1
  });
  s.addText("✅  有 MCP 之后", {
    x: 7.2, y: 1.9, w: 5.0, h: 0.5,
    fontSize: 16, bold: true, color: "4dff88", fontFace: "Microsoft YaHei"
  });
  s.addText([
    "• 标准化协议，统一工具接口",
    "• 即插即用，无需定制代码",
    "• 统一 JSON-RPC 消息格式",
    "• MCP 服务器管理认证与权限",
    "• 标准化连接，减少边缘情况"
  ].join("\n"), {
    x: 7.2, y: 2.5, w: 4.8, h: 2.4,
    fontSize: 13, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 26
  });

  // Bottom note
  s.addText("LLM 基础能力有限（文本预测、基本问答、情绪分析、翻译），接入外部工具是 LLM 产生真正价值的关键", {
    x: 0.6, y: 5.5, w: 12, h: 0.6,
    fontSize: 13, color: MED_GRAY, fontFace: "Microsoft YaHei", align: "center"
  });

  addFooter(s, 4);
})();

// ===== Slide 5: MCP 架构 =====
(function() {
  const s = addSlide(pptx);
  s.addText("MCP 架构", {
    x: 0.6, y: 0.4, w: 6, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.0, h: 0.04, fill: { color: GOLD } });

  // Three architecture blocks
  const blocks = [
    {
      title: "🖥  MCP 主机 (Host)",
      desc: "接收用户请求的 AI 应用程序，包含编排逻辑。例如：Cursor、Claude Desktop、Windsurf Editor",
      y: 1.6
    },
    {
      title: "🔗  MCP 客户端 (Client)",
      desc: "存在于主机中，与服务器 1:1 连接。负责协议通信、会话管理、错误处理、响应验证。例如：IBM BeeAI、Claude.ai、Postman",
      y: 3.35
    },
    {
      title: "⚙  MCP 服务器 (Server)",
      desc: "为 LLM 提供上下文的外部服务。通过 Resources（资源）、Tools（工具）、Prompts（提示词）三种原语公开数据。例如：Slack、GitHub、Git、Docker、Web Search",
      y: 5.1
    }
  ];

  blocks.forEach(b => {
    s.addShape(pptx.ShapeType.roundRect, {
      x: 0.6, y: b.y, w: 12.0, h: 1.5,
      fill: { color: HIGHLIGHT }, rectRadius: 0.1
    });
    s.addText(b.title, {
      x: 1.0, y: b.y + 0.15, w: 11, h: 0.45,
      fontSize: 16, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
    });
    s.addText(b.desc, {
      x: 1.0, y: b.y + 0.65, w: 11, h: 0.65,
      fontSize: 12, color: TEXT_LIGHT, fontFace: "Microsoft YaHei"
    });
  });

  // Arrow connectors (visual hint)
  s.addText("↓  传输层 (JSON-RPC 2.0)  ↓", {
    x: 0.6, y: 3.0, w: 12, h: 0.35,
    fontSize: 11, color: BLUE_ACCENT, fontFace: "Microsoft YaHei", align: "center"
  });
  s.addText("↓  传输层 (JSON-RPC 2.0)  ↓", {
    x: 0.6, y: 4.75, w: 12, h: 0.35,
    fontSize: 11, color: BLUE_ACCENT, fontFace: "Microsoft YaHei", align: "center"
  });

  addFooter(s, 5);
})();

// ===== Slide 6: 传输层 =====
(function() {
  const s = addSlide(pptx);
  s.addText("传输层 (Transport)", {
    x: 0.6, y: 0.4, w: 8, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.5, h: 0.04, fill: { color: GOLD } });

  s.addText("MCP 使用 JSON-RPC 2.0 作为消息传输格式", {
    x: 0.6, y: 1.5, w: 12, h: 0.5,
    fontSize: 15, color: BLUE_ACCENT, fontFace: "Microsoft YaHei"
  });

  // JSON-RPC types
  const msgTypes = [
    ["Request (请求)", "需要服务器响应的消息", "{ jsonrpc, id, method, params }"],
    ["Response (响应)", "服务器返回的结果", "{ jsonrpc, id, result, error }"],
    ["Notification (通知)", "无需响应的消息", "{ jsonrpc, method, params }"]
  ];
  msgTypes.forEach((m, i) => {
    s.addShape(pptx.ShapeType.roundRect, {
      x: 0.6 + i * 4.1, y: 2.2, w: 3.8, h: 1.6,
      fill: { color: HIGHLIGHT }, rectRadius: 0.1
    });
    s.addText(m[0], { x: 0.8 + i * 4.1, y: 2.35, w: 3.4, h: 0.4, fontSize: 13, bold: true, color: GOLD, fontFace: "Microsoft YaHei" });
    s.addText(m[1], { x: 0.8 + i * 4.1, y: 2.8, w: 3.4, h: 0.35, fontSize: 11, color: TEXT_LIGHT, fontFace: "Microsoft YaHei" });
    s.addText(m[2], { x: 0.8 + i * 4.1, y: 3.2, w: 3.4, h: 0.45, fontSize: 10, color: MED_GRAY, fontFace: "Consolas" });
  });

  // Two transport methods
  s.addText("两种内置传输方式", {
    x: 0.6, y: 4.2, w: 6, h: 0.5,
    fontSize: 16, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });

  s.addShape(pptx.ShapeType.roundRect, {
    x: 0.6, y: 4.8, w: 5.8, h: 2.0,
    fill: { color: HIGHLIGHT }, rectRadius: 0.1
  });
  s.addText("stdio (标准输入/输出)", {
    x: 1.0, y: 5.0, w: 5.0, h: 0.4,
    fontSize: 14, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
  });
  s.addText("适用于：命令行工具、本地系统集成\n简单进程间通信、Shell 脚本协作\n特点：轻量级、同步消息传递", {
    x: 1.0, y: 5.45, w: 5.0, h: 1.1,
    fontSize: 12, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 24
  });

  s.addShape(pptx.ShapeType.roundRect, {
    x: 7.0, y: 4.8, w: 5.8, h: 2.0,
    fill: { color: HIGHLIGHT }, rectRadius: 0.1
  });
  s.addText("SSE (Server-Sent Events)", {
    x: 7.4, y: 5.0, w: 5.0, h: 0.4,
    fontSize: 14, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
  });
  s.addText("适用于：远程资源集成、流式推送\n受限网络环境、服务端推送\n特点：HTTP POST + SSE 异步流式传输", {
    x: 7.4, y: 5.45, w: 5.0, h: 1.1,
    fontSize: 12, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 24
  });

  addFooter(s, 6);
})();

// ===== Slide 7: MCP 客户端 =====
(function() {
  const s = addSlide(pptx);
  s.addText("MCP 客户端特性", {
    x: 0.6, y: 0.4, w: 8, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.5, h: 0.04, fill: { color: GOLD } });

  // Roots
  s.addShape(pptx.ShapeType.roundRect, {
    x: 0.6, y: 1.6, w: 5.8, h: 3.6,
    fill: { color: HIGHLIGHT }, rectRadius: 0.1
  });
  s.addText("🌱  Roots（根）", {
    x: 1.0, y: 1.8, w: 5.0, h: 0.45,
    fontSize: 18, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
  });
  s.addText([
    "定义服务器可操作的边界",
    "",
    "功能：",
    "• 引导：指示服务器可访问的资源及位置",
    "• 明确归属：标识哪些资源属于当前工作区",
    "• 便于管理：支持同时处理多个不同资源",
    "",
    "Root 可以是文件路径或 HTTP URL：",
    "  file:///home/user/workspace",
    "  https://example.com/"
  ].join("\n"), {
    x: 1.0, y: 2.35, w: 5.0, h: 2.7,
    fontSize: 12, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 20
  });

  // Sampling
  s.addShape(pptx.ShapeType.roundRect, {
    x: 7.0, y: 1.6, w: 5.8, h: 3.6,
    fill: { color: HIGHLIGHT }, rectRadius: 0.1
  });
  s.addText("🧠  Sampling（采样）", {
    x: 7.4, y: 1.8, w: 5.0, h: 0.45,
    fontSize: 18, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
  });
  s.addText([
    "服务器通过客户端向 LLM 请求补全",
    "",
    "采样流程：",
    "1. 服务器发送 sampling/createMessage",
    "2. 客户端审核请求（可修改）",
    "3. 客户端向 LLM 发送采样",
    "4. 客户端审核 LLM 返回结果",
    "5. 客户端将结果返回服务器",
    "",
    "人机协作 (Human-in-the-loop) 设计",
    "确保用户控制 LLM 的输入和输出"
  ].join("\n"), {
    x: 7.4, y: 2.35, w: 5.0, h: 2.7,
    fontSize: 12, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 20
  });

  addFooter(s, 7);
})();

// ===== Slide 8: MCP 服务器 — 三种原语 =====
(function() {
  const s = addSlide(pptx);
  s.addText("MCP 服务器 — 三种原语", {
    x: 0.6, y: 0.4, w: 10, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.5, h: 0.04, fill: { color: GOLD } });

  const primitives = [
    {
      emoji: "📝",
      name: "Prompts (提示词)",
      desc: "可复用的模板和工作流",
      details: [
        "• 静态模板 + 动态参数生成",
        "• 支持嵌入资源上下文",
        "• 支持多轮对话流程",
        "• prompts/list → prompts/get"
      ]
    },
    {
      emoji: "📂",
      name: "Resources (资源)",
      desc: "向客户端提供可读数据/内容",
      details: [
        "• 文本资源：源码、日志、JSON 等",
        "• 二进制资源：图片、PDF、音视频",
        "• URI 标识 + MIME 类型",
        "• 支持订阅资源变更通知"
      ]
    },
    {
      emoji: "🔧",
      name: "Tools (工具)",
      desc: "暴露可执行功能供 LLM 调用",
      details: [
        "• 发现: tools/list",
        "• 调用: tools/call (需用户批准)",
        "• 从简单计算到复杂 API 集成",
        "• 人机协作确保安全"
      ]
    }
  ];

  primitives.forEach((p, i) => {
    const x = 0.6 + i * 4.1;
    s.addShape(pptx.ShapeType.roundRect, {
      x: x, y: 1.6, w: 3.8, h: 4.8,
      fill: { color: HIGHLIGHT }, rectRadius: 0.12
    });
    s.addText(`${p.emoji}  ${p.name}`, {
      x: x + 0.2, y: 1.8, w: 3.4, h: 0.5,
      fontSize: 15, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
    });
    s.addText(p.desc, {
      x: x + 0.2, y: 2.35, w: 3.4, h: 0.35,
      fontSize: 11, color: BLUE_ACCENT, fontFace: "Microsoft YaHei"
    });
    s.addShape(pptx.ShapeType.rect, { x: x + 0.2, y: 2.75, w: 3.4, h: 0.015, fill: { color: "444444" } });
    s.addText(p.details.join("\n"), {
      x: x + 0.2, y: 2.95, w: 3.4, h: 3.2,
      fontSize: 11, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 22
    });
  });

  addFooter(s, 8);
})();

// ===== Slide 9: MCP 的优势 =====
(function() {
  const s = addSlide(pptx);
  s.addText("MCP 的核心优势", {
    x: 0.6, y: 0.4, w: 8, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.5, h: 0.04, fill: { color: GOLD } });

  const advantages = [
    { title: "即插即用", desc: "无需为每个工具编写自定义整合代码，工具集成标准化" },
    { title: "统一接口", desc: "JSON-RPC 2.0 统一消息格式，LLM 以可理解的方式接收工具输出" },
    { title: "降低开发负担", desc: "减少手动构建工具连接、调试、维护 API 密钥和权限" },
    { title: "开放标准", desc: "开源协议，由 Linux 基金会托管，社区驱动发展" },
    { title: "安全可控", desc: "Human-in-the-loop 设计，用户批准工具调用，确保安全" },
    { title: "可扩展性", desc: "支持多种编程语言的 SDK，轻松构建自定义 MCP 服务器" }
  ];

  advantages.forEach((a, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const x = 0.6 + col * 4.1;
    const y = 1.6 + row * 2.5;

    s.addShape(pptx.ShapeType.roundRect, {
      x: x, y: y, w: 3.8, h: 2.2,
      fill: { color: HIGHLIGHT }, rectRadius: 0.1
    });
    s.addText(a.title, {
      x: x + 0.3, y: y + 0.3, w: 3.2, h: 0.45,
      fontSize: 17, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
    });
    s.addText(a.desc, {
      x: x + 0.3, y: y + 0.9, w: 3.2, h: 1.1,
      fontSize: 13, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 22
    });
  });

  addFooter(s, 9);
})();

// ===== Slide 10: MCP 与相关技术 =====
(function() {
  const s = addSlide(pptx);
  s.addText("MCP 与相关技术", {
    x: 0.6, y: 0.4, w: 8, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.5, h: 0.04, fill: { color: GOLD } });

  // MCP vs Frameworks
  s.addShape(pptx.ShapeType.roundRect, {
    x: 0.6, y: 1.6, w: 5.8, h: 2.6,
    fill: { color: HIGHLIGHT }, rectRadius: 0.1
  });
  s.addText("🏗  MCP vs 智能体框架", {
    x: 1.0, y: 1.8, w: 5.0, h: 0.45,
    fontSize: 17, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
  });
  s.addText([
    "MCP 不是智能体框架，是标准化整合层",
    "",
    "补充现有编排框架：",
    "  LangChain、LangGraph、BeeAI",
    "  LlamaIndex、crewAI",
    "",
    "MCP 不决定何时调用工具 —— 只管连接",
    "LLM 根据上下文自行决定工具调用"
  ].join("\n"), {
    x: 1.0, y: 2.4, w: 5.0, h: 1.7,
    fontSize: 12, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 20
  });

  // MCP & RAG
  s.addShape(pptx.ShapeType.roundRect, {
    x: 6.9, y: 1.6, w: 5.8, h: 2.6,
    fill: { color: HIGHLIGHT }, rectRadius: 0.1
  });
  s.addText("🔍  MCP & RAG", {
    x: 7.3, y: 1.8, w: 5.0, h: 0.45,
    fontSize: 17, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
  });
  s.addText([
    "MCP 补充检索增强生成 (RAG)",
    "",
    "通过服务器连接矢量数据库",
    "将数据库搜索作为工具调用",
    "比每次 LLM 调用传递检索器更有策略",
    "允许数据检索时进一步调用工具",
    "增强多智能体编排和通信"
  ].join("\n"), {
    x: 7.3, y: 2.4, w: 5.0, h: 1.7,
    fontSize: 12, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 20
  });

  // Bottom: practical applications
  s.addShape(pptx.ShapeType.roundRect, {
    x: 0.6, y: 4.6, w: 12.1, h: 2.1,
    fill: { color: HIGHLIGHT }, rectRadius: 0.1
  });
  s.addText("💡  实际应用场景", {
    x: 1.0, y: 4.8, w: 11, h: 0.45,
    fontSize: 16, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
  });
  s.addText([
    "• 扫描收件箱 → 安排客户会议 → 发送股票更新 → 通过短信总结 Slack 活动",
    "• 连接 GitHub 仓库 → 代码审查 → 自动创建 PR",
    "• 连接数据库 → 生成报表 → 自动发送通知",
    "• 多智能体协作：每个智能体通过 MCP 访问共享工具，无需直接集成"
  ].join("\n"), {
    x: 1.0, y: 5.4, w: 11, h: 1.2,
    fontSize: 12, color: TEXT_LIGHT, fontFace: "Microsoft YaHei", lineSpacing: 24
  });

  addFooter(s, 10);
})();

// ===== Slide 11: 总结与展望 =====
(function() {
  const s = addSlide(pptx);
  s.background = { fill: DARK };

  s.addText("MCP 的未来", {
    x: 0.6, y: 0.4, w: 8, h: 0.8,
    fontSize: 32, bold: true, color: WHITE, fontFace: "Microsoft YaHei"
  });
  s.addShape(pptx.ShapeType.rect, { x: 0.6, y: 1.2, w: 2.5, h: 0.04, fill: { color: GOLD } });

  // Key takeaways
  s.addText("核心要点", {
    x: 0.6, y: 1.6, w: 6, h: 0.5,
    fontSize: 20, bold: true, color: GOLD, fontFace: "Microsoft YaHei"
  });

  const points = [
    "MCP 是连接 LLM 与外部世界的标准化桥梁",
    "CS 架构：Host → Client → Server，通过 JSON-RPC 2.0 通信",
    "三种原语：Prompts（模板）、Resources（数据）、Tools（执行）",
    "即插即用的工具集成，大幅降低 AI 应用开发复杂度",
    "Human-in-the-loop 设计确保安全可控",
    "持续演进的开源标准，由 Linux 基金会托管"
  ];

  points.forEach((p, i) => {
    s.addShape(pptx.ShapeType.roundRect, {
      x: 0.8, y: 2.3 + i * 0.72, w: 11.5, h: 0.6,
      fill: { color: HIGHLIGHT }, rectRadius: 0.08
    });
    s.addText(`✦  ${p}`, {
      x: 1.2, y: 2.35 + i * 0.72, w: 10.8, h: 0.5,
      fontSize: 13, color: TEXT_LIGHT, fontFace: "Microsoft YaHei"
    });
  });

  // Closing
  s.addShape(pptx.ShapeType.rect, { x: 3.5, y: 6.55, w: 6.0, h: 0.015, fill: { color: GOLD } });
  s.addText('让 AI 智能体真正实现"即插即用"，迈向自主智能的新时代', {
    x: 1.5, y: 6.65, w: 10, h: 0.5,
    fontSize: 16, color: BLUE_ACCENT, fontFace: "Microsoft YaHei", align: "center"
  });

  addFooter(s, 11);
})();

// ===== Save =====
pptx.writeFile({ fileName: "d:/My Claude/什么是MCP.pptx" })
  .then(() => console.log("PPT generated: 什么是MCP.pptx"))
  .catch(err => console.error("Error:", err));

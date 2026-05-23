const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const {
  FaChartLine, FaMicrochip, FaBuilding, FaGlobeAsia,
  FaUsers, FaShieldAlt, FaHistory, FaBalanceScale,
  FaExclamationTriangle, FaLightbulb, FaRocket,
  FaCheckCircle, FaArrowUp, FaBolt, FaIndustry
} = require("react-icons/fa");

// ── Icon helper (factory to avoid shared-object mutation) ──────────
function renderIconSvg(Icon, color, size = 256) {
  return ReactDOMServer.renderToStaticMarkup(
    React.createElement(Icon, { color, size: String(size) })
  );
}
async function iconToBase64(Icon, color, size = 256) {
  const svg = renderIconSvg(Icon, color, size);
  const png = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + png.toString("base64");
}

// ── Palette (Cherry Bold) ──────────────────────────────────────────
const C = {
  navy:    "2F3C7E",
  cherry:  "990011",
  white:   "FFFFFF",
  offWht:  "FCF6F5",
  dark:    "1A1A2E",
  body:    "333333",
  muted:   "888888",
  lgray:   "E8E8E8",
  green:   "1B8A4A",
  gold:    "C8960C",
};

const FONT_H = "Arial Black";
const FONT_B = "Calibri";

// ── Helpers ────────────────────────────────────────────────────────
const makeShadow = () => ({ type: "outer", blur: 4, offset: 2, angle: 135, color: "000000", opacity: 0.12 });

function sectionLabel(slide, text, x, y) {
  slide.addText(text, {
    x, y, w: 2.2, h: 0.35,
    fontSize: 10, fontFace: FONT_B, color: C.cherry,
    bold: true, charSpacing: 3, margin: 0,
  });
}

function slideTitle(slide, text, y) {
  slide.addText(text, {
    x: 0.7, y, w: 8.6, h: 0.55,
    fontSize: 28, fontFace: FONT_H, color: C.dark,
    bold: true, margin: 0,
  });
}

function accentBar(slide, x, y, w, h) {
  slide.addShape("rect", { x, y, w, h, fill: { color: C.cherry } });
}

function card(slide, x, y, w, h, opts = {}) {
  slide.addShape("rect", {
    x, y, w, h,
    fill: { color: C.white },
    shadow: makeShadow(),
    ...opts,
  });
}

async function iconCircle(slide, Icon, x, y, circleSize, iconSize, bgColor, iconColor) {
  slide.addShape("oval", {
    x, y, w: circleSize, h: circleSize,
    fill: { color: bgColor },
  });
  const data = await iconToBase64(Icon, "#" + iconColor, 256);
  const pad = (circleSize - iconSize) / 2;
  slide.addImage({ data, x: x + pad, y: y + pad, w: iconSize, h: iconSize });
}

// ── Main ────────────────────────────────────────────────────────────
async function build() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = "AI Research";
  pres.title = "韩国股市超级牛市深度分析报告 2025-2026";

  // Pre-render icons
  const icons = {};
  const iconList = [
    ["chart", FaChartLine, C.white],
    ["chip", FaMicrochip, C.white],
    ["build", FaBuilding, C.white],
    ["globe", FaGlobeAsia, C.white],
    ["users", FaUsers, C.white],
    ["shield", FaShieldAlt, C.white],
    ["history", FaHistory, C.white],
    ["balance", FaBalanceScale, C.white],
    ["warn", FaExclamationTriangle, C.white],
    ["bulb", FaLightbulb, C.white],
    ["rocket", FaRocket, C.white],
    ["up", FaArrowUp, C.cherry],
    ["bolt", FaBolt, C.white],
    ["industry", FaIndustry, C.white],
    ["check", FaCheckCircle, C.white],
  ];
  for (const [key, Ic, clr] of iconList) {
    icons[key] = await iconToBase64(Ic, "#" + clr, 256);
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 1 — Title
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };
    // Decorative top accent
    s.addShape("rect", { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.cherry } });
    // Left decorative bar
    s.addShape("rect", { x: 0.7, y: 1.2, w: 0.06, h: 2.0, fill: { color: C.cherry } });
    s.addText("韩国股市超级牛市", {
      x: 1.1, y: 1.2, w: 8.2, h: 1.0,
      fontSize: 44, fontFace: FONT_H, color: C.white, bold: true, margin: 0,
    });
    s.addText("深度分析报告  2025—2026", {
      x: 1.1, y: 2.2, w: 8.2, h: 0.7,
      fontSize: 26, fontFace: FONT_H, color: C.white, margin: 0,
    });
    s.addText("AI 存储芯片超级周期 × 企业治理改革 × 全球资本再配置", {
      x: 1.1, y: 3.2, w: 8.2, h: 0.5,
      fontSize: 14, fontFace: FONT_B, color: C.white, italic: true, margin: 0,
    });
    s.addText("2026年5月23日", {
      x: 1.1, y: 4.6, w: 3, h: 0.35,
      fontSize: 12, fontFace: FONT_B, color: C.white, margin: 0,
    });
    // Bottom bar
    s.addShape("rect", { x: 0, y: 5.5, w: 10, h: 0.125, fill: { color: C.cherry } });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 2 — 目录
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    s.addText("目录", {
      x: 0.7, y: 0.3, w: 3, h: 0.55,
      fontSize: 30, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
    });
    accentBar(s, 0.7, 0.92, 1.0, 0.04);

    const toc = [
      "一、市场表现：一场历史级的重估",
      "二、AI 存储芯片超级周期（核心引擎）",
      "三、企业价值提升计划 — 消除‘韩国折价’",
      "四、外资自由化与全球资本再配置",
      "五、国内资金大迁移与政策加持",
      "六、辅助驱动力：防务、电力与韩流",
      "七、历史视角：从‘韩国折价’到‘韩国溢价’",
      "八、估值分析：泡沫还是价值重估？",
      "九、机构观点与目标价汇总",
      "十、风险警示",
      "十一、对中国投资者的启示",
      "十二、总结与展望",
    ];

    const startY = 1.2;
    toc.forEach((item, i) => {
      const col = i < 6 ? 0.7 : 5.3;
      const row = i < 6 ? i : i - 6;
      s.addText(item, {
        x: col, y: startY + row * 0.62, w: 4.2, h: 0.5,
        fontSize: 12, fontFace: FONT_B, color: C.dark, margin: 0,
      });
      s.addShape("rect", {
        x: col, y: startY + row * 0.62 + 0.38, w: 3.8, h: 0.008,
        fill: { color: C.lgray },
      });
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 3 — 市场表现
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "市场表现", 0.7, 0.25);
    slideTitle(s, "KOSPI 历史级重估之旅", 0.55);

    // Big stat callouts row
    const stats = [
      ["2025全年涨幅", "75.6%", "全球最佳"],
      ["2026 YTD 涨幅", "~80%", "截至5月"],
      ["KOSPI 当前点位", "~7,600", "历史新高"],
      ["韩国总市值", "$4.1万亿", "全球第7-8位"],
    ];
    stats.forEach(([label, val, sub], i) => {
      const cx = 0.7 + i * 2.3;
      card(s, cx, 1.3, 2.0, 1.3);
      s.addText(val, {
        x: cx, y: 1.35, w: 2.0, h: 0.6,
        fontSize: 22, fontFace: FONT_H, color: C.cherry, bold: true,
        align: "center", margin: 0,
      });
      s.addText(label, {
        x: cx, y: 1.9, w: 2.0, h: 0.35,
        fontSize: 10, fontFace: FONT_B, color: C.muted, align: "center", margin: 0,
      });
      s.addText(sub, {
        x: cx, y: 2.2, w: 2.0, h: 0.3,
        fontSize: 9, fontFace: FONT_B, color: C.muted, align: "center", italic: true, margin: 0,
      });
    });

    // Key milestones
    s.addText("关键时间节点", {
      x: 0.7, y: 2.9, w: 4, h: 0.35,
      fontSize: 14, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
    });

    const milestones = [
      ["2025年初", "~2,400 点", "起点"],
      ["2025.04.09", "阶段低点", "关税冲击"],
      ["2025.10.29", "4,081 点", "首破4,000"],
      ["2025.12.30", "4,214 点", "全年+75.6%"],
      ["2026.02.26", "6,200+ 点", "年内+46%"],
      ["2026.05", "~7,600 点", "再创新高"],
    ];
    milestones.forEach(([dt, val, evt], i) => {
      const my = 3.35 + i * 0.35;
      s.addShape("oval", { x: 1.0, y: my + 0.06, w: 0.12, h: 0.12, fill: { color: C.cherry } });
      s.addText(dt, { x: 1.25, y: my, w: 1.3, h: 0.28, fontSize: 10, fontFace: FONT_B, color: C.dark, bold: true, margin: 0 });
      s.addText(val, { x: 2.6, y: my, w: 1.2, h: 0.28, fontSize: 10, fontFace: FONT_B, color: C.cherry, bold: true, margin: 0 });
      s.addText(evt, { x: 3.8, y: my, w: 2.0, h: 0.28, fontSize: 9, fontFace: FONT_B, color: C.muted, margin: 0 });
    });

    // Right side: key facts
    card(s, 5.5, 2.9, 4.0, 2.4);
    const facts = [
      "累计涨幅约 3 倍（自2025年初）",
      "三星电子市值突破 1 万亿美元",
      "三板市场总市值约 4.1 万亿美元",
      "活跃股票账户 1.25 亿户",
      "先后超越英、法、德、加市场",
    ];
    s.addText("关键事实", {
      x: 5.8, y: 3.0, w: 3.4, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
    });
    facts.forEach((f, i) => {
      s.addText(f, {
        x: 5.8, y: 3.45 + i * 0.35, w: 3.4, h: 0.28,
        fontSize: 10, fontFace: FONT_B, color: C.dark,
        bullet: true, margin: 0,
      });
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 4 — AI 存储芯片超级周期
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "驱动因素一", 0.7, 0.25);
    slideTitle(s, "AI 存储芯片超级周期 — 核心引擎", 0.55);

    // Samsung vs SK Hynix comparison cards
    const cos = [
      ["三星电子", "近一年涨幅 ~303%", "远期 PE ~6倍", "Q1 营业利润 同比激增48倍", "市值突破$1万亿"],
      ["SK 海力士", "近一年涨幅 ~618%", "远期 PE ~5.3倍", "Q1 营业利润 创历史新高", "营业利润率 58%"],
    ];
    cos.forEach((co, i) => {
      const cx = 0.7 + i * 4.5;
      card(s, cx, 1.2, 4.1, 1.75);
      s.addShape("rect", { x: cx, y: 1.2, w: 4.1, h: 0.04, fill: { color: i === 0 ? C.navy : C.cherry } });
      s.addText(co[0], {
        x: cx + 0.2, y: 1.3, w: 3.7, h: 0.4,
        fontSize: 16, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
      });
      for (let j = 1; j < co.length; j++) {
        s.addText(co[j], {
          x: cx + 0.2, y: 1.75 + (j - 1) * 0.28, w: 3.7, h: 0.25,
          fontSize: 10, fontFace: FONT_B, color: C.dark, bullet: true, margin: 0,
        });
      }
    });

    // HBM section
    s.addText("HBM — AI 算力的「咽喉」", {
      x: 0.7, y: 3.2, w: 6, h: 0.35,
      fontSize: 16, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
    });
    const hbmPoints = [
      "HBM（高带宽内存）是 AI GPU 核心配套组件，三星+SK 海力士垄断全球 90%+ 供应链",
      "HBM4 定价比上一代高 20%—30%，利润率持续扩大",
      "AI Agent 爆发式增长，推理场景对内存带宽需求指数级上升",
      "存储芯片短缺可能持续至 2028 年甚至更久",
    ];
    hbmPoints.forEach((p, i) => {
      s.addText(p, {
        x: 0.7, y: 3.65 + i * 0.32, w: 8.6, h: 0.28,
        fontSize: 11, fontFace: FONT_B, color: C.dark, bullet: true, margin: 0,
      });
    });

    // Export data mini table
    const exportRows = [
      [
        { text: "时间", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 10 } },
        { text: "半导体出口同比", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 10 } },
      ],
      [
        { text: "2026年1月", options: { fontSize: 10 } },
        { text: "+102.7%", options: { fontSize: 10, bold: true, color: C.cherry } },
      ],
      [
        { text: "2026年2月", options: { fontSize: 10 } },
        { text: "+134%", options: { fontSize: 10, bold: true, color: C.cherry } },
      ],
    ];
    s.addTable(exportRows, {
      x: 6.7, y: 3.2, w: 2.8, h: 1.0,
      border: { pt: 0.5, color: C.lgray },
      colW: [1.3, 1.5],
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 5 — 企业价值提升计划
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "驱动因素二", 0.7, 0.25);
    slideTitle(s, "企业价值提升 — 消除「韩国折价」", 0.55);

    // Korea Discount stats
    const kdStats = [
      ["0.88x", "KOSPI 改革前 P/B", C.cherry],
      [">50%", "破净公司占比", C.cherry],
      ["27.8%", "股利支付率", C.navy],
      ["29%", "10年股东回报率", C.navy],
    ];
    kdStats.forEach(([val, label, clr], i) => {
      const cx = 0.7 + i * 2.3;
      card(s, cx, 1.2, 2.0, 1.05);
      s.addText(val, {
        x: cx, y: 1.25, w: 2.0, h: 0.45,
        fontSize: 24, fontFace: FONT_H, color: clr, bold: true,
        align: "center", margin: 0,
      });
      s.addText(label, {
        x: cx, y: 1.7, w: 2.0, h: 0.4,
        fontSize: 9, fontFace: FONT_B, color: C.muted, align: "center", margin: 0,
      });
    });

    // Reform timeline
    s.addText("改革时间线 (2024-2026)", {
      x: 0.7, y: 2.5, w: 5, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
    });
    const timeline = [
      ["2024.02", "金融委员会发布\n「企业价值提升计划」"],
      ["2024.09", "「韩国价值提升指数」\n发布，纳入100家公司"],
      ["2025.06", "李在明当选总统\n掌控国会多数"],
      ["2025.07", "《商法修正案》通过\n改革升级为强制"],
      ["2026", "改革措施\n陆续生效"],
    ];
    timeline.forEach(([dt, desc], i) => {
      const tx = 0.7 + i * 1.85;
      s.addShape("oval", { x: tx + 0.5, y: 2.9, w: 0.14, h: 0.14, fill: { color: C.cherry } });
      if (i < 4) s.addShape("rect", { x: tx + 0.78, y: 2.96, w: 1.32, h: 0.02, fill: { color: C.cherry } });
      s.addText(dt, { x: tx, y: 3.1, w: 1.3, h: 0.25, fontSize: 10, fontFace: FONT_B, color: C.cherry, bold: true, align: "center", margin: 0 });
      s.addText(desc, { x: tx, y: 3.35, w: 1.3, h: 0.55, fontSize: 8, fontFace: FONT_B, color: C.dark, align: "center", margin: 0 });
    });

    // Core reforms card
    s.addText("核心改革措施", {
      x: 0.7, y: 4.05, w: 5, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
    });
    const reforms = [
      "强制注销库存股：回购须在1年内注销",
      "累积投票制 + 审计委员会3%投票上限",
      "董事忠实义务扩大至全体股东",
      "独立董事比例提升至 1/3（2027）",
      "外资准入自由化 + 股息税降至~25%",
    ];
    reforms.forEach((r, i) => {
      const rx = i < 3 ? 0.7 : 5.0;
      const ry = 4.4 + (i % 3) * 0.32;
      s.addText(r, {
        x: rx, y: ry, w: 4.2, h: 0.26,
        fontSize: 10, fontFace: FONT_B, color: C.dark, bullet: true, margin: 0,
      });
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 6 — 外资自由化与全球资本再配置
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "驱动因素三 & 四", 0.7, 0.25);
    slideTitle(s, "全球资本再配置 + 国内资金大迁移", 0.55);

    // Left: Foreign capital
    card(s, 0.7, 1.2, 4.3, 2.1);
    s.addText("外资准入改革 & 流入", {
      x: 0.9, y: 1.3, w: 3.9, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
    });
    const fgn = [
      "外资持股限制完全取消",
      "开户 7天→1天，印花税 0.3%→0.1%",
      "外资持股总规模翻倍：673→1,327万亿韩元",
      "外资占市值 27%→30.8%，美资占比~40%",
      "2026年初连续6周净买入（$1,770亿）",
    ];
    fgn.forEach((f, i) => {
      s.addText(f, {
        x: 0.9, y: 1.7 + i * 0.28, w: 3.9, h: 0.25,
        fontSize: 10, fontFace: FONT_B, color: C.dark, bullet: true, margin: 0,
      });
    });

    // Right: Domestic capital
    card(s, 5.2, 1.2, 4.3, 2.1);
    s.addText("国内资金「大迁移」", {
      x: 5.4, y: 1.3, w: 3.9, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.cherry, bold: true, margin: 0,
    });
    const dom = [
      "李在明「股市总统」效应 + 强力改革",
      "房地产资金溢出：Q4达4.2万亿韩元，65%流入股市",
      "活跃股票账户 1.25亿户（人均2.4个）",
      "散户「蚂蚁」从美股回归本土市场",
      "国民年金（NPS）以价值提升指数为基准入市",
    ];
    dom.forEach((d, i) => {
      s.addText(d, {
        x: 5.4, y: 1.7 + i * 0.28, w: 3.9, h: 0.25,
        fontSize: 10, fontFace: FONT_B, color: C.dark, bullet: true, margin: 0,
      });
    });

    // Bottom: Global context
    s.addText("全球资本再配置逻辑", {
      x: 0.7, y: 3.55, w: 6, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
    });
    const drivers = [
      { label: "美元走弱", desc: "DXY 一年跌 ~8.7%，推动资本流向新兴市场" },
      { label: "AI 产业链再定价", desc: "存储/内存带宽成为 AI 算力瓶颈，韩国是唯一纯正标的" },
      { label: "中国+1 策略溢出", desc: "全球供应链重构中，韩国半导体制造中心价值凸显" },
      { label: "估值洼地", desc: "KOSPI PE 8.6x vs 标普500 PE 21.2x，相对吸引力显著" },
    ];
    drivers.forEach((d, i) => {
      const dx = i < 2 ? 0.7 : 5.2;
      const dy = 3.9 + (i % 2) * 0.65;
      card(s, dx, dy, 4.3, 0.55);
      s.addText(d.label, {
        x: dx + 0.15, y: dy + 0.05, w: 4.0, h: 0.22,
        fontSize: 11, fontFace: FONT_H, color: C.cherry, bold: true, margin: 0,
      });
      s.addText(d.desc, {
        x: dx + 0.15, y: dy + 0.28, w: 4.0, h: 0.22,
        fontSize: 9, fontFace: FONT_B, color: C.dark, margin: 0,
      });
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 7 — 辅助驱动力
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "辅助驱动力", 0.7, 0.25);
    slideTitle(s, "防务出口 · AI 电力设备 · 韩流消费品", 0.55);

    const sectors = [
      {
        title: "防务出口", icon: FaShieldAlt, clr: C.navy,
        items: [
          ["韩华航空航天", "+200%", "北约转向韩国采购武器"],
          ["韩华海洋", "+204%", "全球造船及防务需求"],
        ],
      },
      {
        title: "AI 电力设备", icon: FaBolt, clr: C.cherry,
        items: [
          ["晓星重工", "+320%", "AI数据中心变压器需求"],
          ["斗山能源", "+320%", "核电/SMR数据中心供电"],
        ],
      },
      {
        title: "韩流消费品", icon: FaGlobeAsia, clr: C.green,
        items: [
          ["APR Corp", "+362%", "K-Beauty全球扩张"],
          ["娱乐/食品", "—", "韩流文化输出持续增长"],
        ],
      },
    ];

    sectors.forEach((sec, i) => {
      const sx = 0.7 + i * 3.1;
      card(s, sx, 1.2, 2.8, 3.0);
      s.addShape("rect", { x: sx, y: 1.2, w: 2.8, h: 0.04, fill: { color: sec.clr } });
      s.addText(sec.title, {
        x: sx + 0.2, y: 1.35, w: 2.4, h: 0.35,
        fontSize: 14, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
      });
      sec.items.forEach(([name, gain, driver], j) => {
        const iy = 1.85 + j * 0.95;
        s.addText(name, {
          x: sx + 0.2, y: iy, w: 2.4, h: 0.22,
          fontSize: 12, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
        });
        s.addText(gain, {
          x: sx + 0.2, y: iy + 0.24, w: 2.4, h: 0.22,
          fontSize: 18, fontFace: FONT_H, color: sec.clr, bold: true, margin: 0,
        });
        s.addText(driver, {
          x: sx + 0.2, y: iy + 0.5, w: 2.4, h: 0.2,
          fontSize: 9, fontFace: FONT_B, color: C.muted, margin: 0,
        });
      });
    });

    // Bottom insight
    card(s, 0.7, 4.5, 8.6, 0.7);
    s.addText([
      { text: "关键洞察：", options: { bold: true, color: C.cherry, fontSize: 12 } },
      { text: "AI 牛市的外溢效应正从半导体向电力设备、防务等领域扩散，形成更广泛的产业共振。韩国的制造业纵深使其在 AI 全产业链中占据独特优势。", options: { fontSize: 11, color: C.dark } },
    ], {
      x: 1.0, y: 4.55, w: 8.0, h: 0.55,
      fontFace: FONT_B, margin: 0,
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 8 — 历史对比
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "历史视角", 0.7, 0.25);
    slideTitle(s, "从「韩国折价」到「韩国溢价」", 0.55);

    // Historical comparison table
    const histRows = [
      [
        { text: "牛市时期", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 9 } },
        { text: "涨幅", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 9 } },
        { text: "盈利增长", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 9 } },
        { text: "持续月", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 9 } },
        { text: "核心驱动力", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 9 } },
      ],
      [
        { text: "2003-2007", options: { fontSize: 9 } },
        { text: "+307%", options: { fontSize: 9, bold: true, color: C.cherry } },
        { text: "+132%", options: { fontSize: 9 } },
        { text: "56个月", options: { fontSize: 9 } },
        { text: "中国需求出口繁荣", options: { fontSize: 9 } },
      ],
      [
        { text: "2008-2011", options: { fontSize: 9 } },
        { text: "+150%", options: { fontSize: 9, bold: true, color: C.cherry } },
        { text: "+55~71%", options: { fontSize: 9 } },
        { text: "31个月", options: { fontSize: 9 } },
        { text: "金融危机后V型反弹", options: { fontSize: 9 } },
      ],
      [
        { text: "2016-2018", options: { fontSize: 9 } },
        { text: "+43%", options: { fontSize: 9, bold: true, color: C.cherry } },
        { text: "+50%", options: { fontSize: 9 } },
        { text: "23个月", options: { fontSize: 9 } },
        { text: "半导体上行周期", options: { fontSize: 9 } },
      ],
      [
        { text: "2020-2021", options: { fontSize: 9 } },
        { text: "+130%", options: { fontSize: 9, bold: true, color: C.cherry } },
        { text: "+131%", options: { fontSize: 9 } },
        { text: "16个月", options: { fontSize: 9 } },
        { text: "疫情流动性泛滥", options: { fontSize: 9 } },
      ],
      [
        { text: "2025-至今 ⬅", options: { fontSize: 9, bold: true, fill: { color: "FFF3F3" } } },
        { text: "~200%+", options: { fontSize: 9, bold: true, color: C.cherry, fill: { color: "FFF3F3" } } },
        { text: "预计+130%+", options: { fontSize: 9, bold: true, fill: { color: "FFF3F3" } } },
        { text: "17个月(中)", options: { fontSize: 9, bold: true, fill: { color: "FFF3F3" } } },
        { text: "AI存储+改革", options: { fontSize: 9, bold: true, fill: { color: "FFF3F3" } } },
      ],
    ];
    s.addTable(histRows, {
      x: 0.7, y: 1.2, w: 8.6, h: 2.4,
      border: { pt: 0.5, color: C.lgray },
      colW: [1.2, 1.0, 1.1, 1.0, 2.2],
    });

    // Three key differences
    s.addText("本轮牛市的三大特殊性", {
      x: 0.7, y: 3.85, w: 6, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
    });
    const diffs = [
      { title: "盈利驱动而非估值膨胀", desc: "与2000年互联网泡沫不同，盈利增长贡献了大部分涨幅" },
      { title: "制度改革加持", desc: "以往为周期性上涨，本轮叠加结构性重估，可持续性更强" },
      { title: "全球AI产业共识", desc: "AI价值从GPU向存储扩散，是跨周期趋势而非短期炒作" },
    ];
    diffs.forEach((d, i) => {
      const dx = 0.7 + i * 3.0;
      card(s, dx, 4.2, 2.7, 1.0);
      s.addShape("rect", { x: dx, y: 4.2, w: 0.06, h: 1.0, fill: { color: C.cherry } });
      s.addText(d.title, {
        x: dx + 0.25, y: 4.25, w: 2.3, h: 0.3,
        fontSize: 12, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
      });
      s.addText(d.desc, {
        x: dx + 0.25, y: 4.58, w: 2.3, h: 0.5,
        fontSize: 9, fontFace: FONT_B, color: C.dark, margin: 0,
      });
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 9 — 估值分析
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "估值分析", 0.7, 0.25);
    slideTitle(s, "泡沫还是价值重估？", 0.55);

    // Horizontal comparison bar-chart style
    const valData = [
      { label: "KOSPI", pe: 8.6, clr: C.cherry, note: "全球最便宜之一" },
      { label: "三星电子", pe: 6.0, clr: C.navy, note: "AI存储垄断者" },
      { label: "SK海力士", pe: 5.3, clr: C.navy, note: "HBM全球第一" },
      { label: "台股", pe: 14, clr: C.muted, note: "" },
      { label: "日经225", pe: 15, clr: C.muted, note: "" },
      { label: "标普500", pe: 21.2, clr: C.muted, note: "" },
      { label: "英伟达", pe: 22, clr: C.gold, note: "对标参照" },
    ];
    const barStart = 2.2;
    const barMax = 6.5;
    const maxPE = 22;
    valData.forEach((v, i) => {
      const vy = 1.2 + i * 0.55;
      const barW = (v.pe / maxPE) * barMax;
      s.addText(v.label, {
        x: 0.7, y: vy, w: 1.4, h: 0.35,
        fontSize: 11, fontFace: FONT_B, color: C.dark, bold: true, margin: 0,
      });
      s.addShape("rect", {
        x: barStart, y: vy + 0.05, w: barW, h: 0.28,
        fill: { color: v.clr },
      });
      s.addText(v.pe + "x", {
        x: barStart + barW + 0.15, y: vy, w: 0.8, h: 0.35,
        fontSize: 11, fontFace: FONT_H, color: v.clr, bold: true, margin: 0,
      });
      if (v.note) {
        s.addText(v.note, {
          x: barStart + barW + 1.2, y: vy, w: 3, h: 0.35,
          fontSize: 9, fontFace: FONT_B, color: C.muted, italic: true, margin: 0,
        });
      }
    });

    // Key takeaway
    card(s, 0.7, 5.0, 8.6, 0.4);
    s.addText([
      { text: "核心结论：", options: { bold: true, color: C.cherry, fontSize: 12 } },
      { text: "盈利增长贡献了大部分涨幅（非市盈率扩张），远未达到2000年纳斯达克PE 100+倍的泡沫水平。约一半韩企P/B仍低于1倍。", options: { fontSize: 11, color: C.dark } },
    ], {
      x: 0.9, y: 5.02, w: 8.2, h: 0.35,
      fontFace: FONT_B, margin: 0,
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 10 — 机构观点
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "机构观点", 0.7, 0.25);
    slideTitle(s, "主流投行 KOSPI 2026 目标价", 0.55);

    const tgtRows = [
      [
        { text: "机构", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 10 } },
        { text: "目标点位", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 10 } },
        { text: "核心逻辑", options: { bold: true, color: C.white, fill: { color: C.navy }, fontSize: 10 } },
      ],
      [
        { text: "KB 证券", options: { fontSize: 10, bold: true } },
        { text: "10,500 点", options: { fontSize: 10, bold: true, color: C.cherry } },
        { text: "「当前无泡沫」，盈利仍在上调", options: { fontSize: 10 } },
      ],
      [
        { text: "摩根大通", options: { fontSize: 10, bold: true } },
        { text: "9,000-10,000", options: { fontSize: 10, bold: true, color: C.cherry } },
        { text: "存储超级周期至少持续至2027年", options: { fontSize: 10 } },
      ],
      [
        { text: "高盛", options: { fontSize: 10, bold: true } },
        { text: "8,000-9,000", options: { fontSize: 10, bold: true, color: C.cherry } },
        { text: "2026年盈利增长130%，预计再涨120%", options: { fontSize: 10 } },
      ],
      [
        { text: "野村证券", options: { fontSize: 10, bold: true } },
        { text: "7,500-8,000", options: { fontSize: 10, bold: true, color: C.cherry } },
        { text: "AI资本支出持续增长", options: { fontSize: 10 } },
      ],
      [
        { text: "摩根士丹利(保守)", options: { fontSize: 10, bold: true } },
        { text: "5,200-6,000", options: { fontSize: 10, bold: true, color: C.muted } },
        { text: "担忧集中度风险和流动性收紧", options: { fontSize: 10 } },
      ],
    ];
    s.addTable(tgtRows, {
      x: 0.7, y: 1.25, w: 8.6, h: 2.6,
      border: { pt: 0.5, color: C.lgray },
      colW: [2.2, 1.8, 4.6],
    });

    // Consensus
    card(s, 0.7, 4.15, 8.6, 1.0);
    s.addText([
      { text: "市场共识：", options: { bold: true, fontSize: 14, color: C.navy } },
      { text: "2026年仍有一定上行空间，但对下半年波动和回调风险日益警惕", options: { fontSize: 12, color: C.dark } },
    ], {
      x: 1.0, y: 4.25, w: 8.0, h: 0.35,
      fontFace: FONT_B, margin: 0,
    });
    // Probability scenario
    const scenarios = [
      ["牛市延续 40%", "8,500—10,500", "AI 资本支出持续超预期"],
      ["高位震荡 35%", "6,000—8,500", "存储周期近顶，增速放缓"],
      ["大幅回调 25%", "4,500—6,000", "AI 预期降温 + 流动性收紧"],
    ];
    scenarios.forEach(([prob, range, cond], i) => {
      const scx = 1.0 + i * 2.8;
      s.addText(prob, { x: scx, y: 4.7, w: 2.5, h: 0.2, fontSize: 10, fontFace: FONT_H, color: C.dark, bold: true, margin: 0 });
      s.addText(range, { x: scx, y: 4.9, w: 2.5, h: 0.2, fontSize: 11, fontFace: FONT_H, color: C.cherry, bold: true, margin: 0 });
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 11 — 风险警示
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "风险警示", 0.7, 0.25);
    slideTitle(s, "追高需谨慎 — 六大风险因素", 0.55);

    const risks = [
      { title: "极端结构失衡", desc: "835只成分股中>600只跑输指数，「这不是韩国牛市，是两只股票的牛市」", clr: C.cherry },
      { title: "半导体周期风险", desc: "存储芯片周期或于2027年见顶；AI资本支出回落将导致权重股盈利骤降", clr: C.navy },
      { title: "外资依赖与流动性", desc: "外资持股超30%，美资占40%；美元走强或加息可能触发外资快速流出", clr: C.cherry },
      { title: "财阀改革阻力", desc: "纸面立法到实际行为有距离；遗产税改革未落地，压低股价动机仍存", clr: C.navy },
      { title: "地缘政治", desc: "朝鲜半岛不确定性 + 中美科技博弈 + 中东局势影响风险偏好", clr: C.cherry },
      { title: "杠杆与散户风险", desc: "融资交易余额创历史新高；杠杆ETF被收紧，一旦转向将放大亏损", clr: C.navy },
    ];

    risks.forEach((r, i) => {
      const col = i % 2;
      const row = Math.floor(i / 2);
      const rx = 0.7 + col * 4.5;
      const ry = 1.2 + row * 1.3;
      card(s, rx, ry, 4.2, 1.15);
      s.addShape("rect", { x: rx, y: ry, w: 0.06, h: 1.15, fill: { color: r.clr } });
      s.addText(r.title, {
        x: rx + 0.25, y: ry + 0.08, w: 3.7, h: 0.28,
        fontSize: 13, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
      });
      s.addText(r.desc, {
        x: rx + 0.25, y: ry + 0.4, w: 3.7, h: 0.65,
        fontSize: 9, fontFace: FONT_B, color: C.dark, margin: 0,
      });
    });

    // Bottom warning bar
    s.addShape("rect", { x: 0.7, y: 5.1, w: 8.6, h: 0.35, fill: { color: C.cherry } });
    s.addText("⚠ 留意2026年3月的中东冲突式20%暴跌在极端集中度下可能重演", {
      x: 0.9, y: 5.12, w: 8.2, h: 0.3,
      fontSize: 11, fontFace: FONT_B, color: C.white, bold: true, margin: 0,
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 12 — 对中国投资者启示
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWht };
    sectionLabel(s, "投资启示", 0.7, 0.25);
    slideTitle(s, "对中国投资者的启示", 0.55);

    // ETF card
    card(s, 0.7, 1.2, 8.6, 1.2);
    s.addText("可投资工具 — 中韩半导体 ETF", {
      x: 0.95, y: 1.3, w: 5, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
    });
    s.addText([
      { text: "跟踪指数：", options: { bold: true, fontSize: 10 } },
      { text: "中证韩交所中韩半导体指数 | ", options: { fontSize: 10 } },
      { text: "前两大重仓：", options: { bold: true, fontSize: 10 } },
      { text: "三星电子 ~18.84%、SK海力士 ~15.53% | ", options: { fontSize: 10 } },
      { text: "2026年年内涨幅：", options: { bold: true, fontSize: 10 } },
      { text: "+117%", options: { bold: true, fontSize: 10, color: C.cherry } },
    ], {
      x: 0.95, y: 1.65, w: 8.0, h: 0.3,
      fontFace: FONT_B, margin: 0,
    });

    // Watch points
    s.addText("五大注意事项", {
      x: 0.7, y: 2.65, w: 5, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
    });
    const notes = [
      { title: "溢价风险", desc: "跨境ETF曾现10%+溢价，高位买入可能承受溢价回归损失" },
      { title: "汇率风险", desc: "韩元兑人民币汇率波动影响实际收益" },
      { title: "集中度风险", desc: "高度集中于两只半导体股，实质是「变相加杠杆买三星+海力士」" },
      { title: "QDII限额", desc: "外汇额度紧张时可能出现限购" },
      { title: "交易时间差", desc: "中韩市场交易时间部分重叠但不同步" },
    ];
    notes.forEach((n, i) => {
      const nx = i < 3 ? 0.7 : 5.2;
      const ny = 3.0 + (i % 3) * 0.7;
      card(s, nx, ny, 4.2, 0.6);
      s.addShape("rect", { x: nx, y: ny, w: 0.06, h: 0.6, fill: { color: C.cherry } });
      s.addText(n.title, {
        x: nx + 0.2, y: ny + 0.05, w: 3.8, h: 0.22,
        fontSize: 11, fontFace: FONT_H, color: C.dark, bold: true, margin: 0,
      });
      s.addText(n.desc, {
        x: nx + 0.2, y: ny + 0.3, w: 3.8, h: 0.25,
        fontSize: 9, fontFace: FONT_B, color: C.muted, margin: 0,
      });
    });

    // Bottom insight
    card(s, 0.7, 5.0, 8.6, 0.45);
    s.addText([
      { text: "韩国经验启示：", options: { bold: true, color: C.cherry, fontSize: 11 } },
      { text: "「便宜」本身不是买入理由——韩国股市便宜了几十年，直到改革+AI周期共振才爆发。制度改革可以释放巨大的估值修复空间。", options: { fontSize: 10, color: C.dark } },
    ], {
      x: 0.9, y: 5.03, w: 8.2, h: 0.4,
      fontFace: FONT_B, margin: 0,
    });
  }

  // ══════════════════════════════════════════════════════════════════
  // SLIDE 13 — 总结与展望 (Dark)
  // ══════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };
    s.addShape("rect", { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.cherry } });
    s.addShape("rect", { x: 0, y: 5.5, w: 10, h: 0.125, fill: { color: C.cherry } });

    s.addText("总结与展望", {
      x: 0.7, y: 0.3, w: 5, h: 0.6,
      fontSize: 30, fontFace: FONT_H, color: C.white, bold: true, margin: 0,
    });

    // Core conclusion
    s.addShape("rect", { x: 0.7, y: 1.05, w: 0.06, h: 1.6, fill: { color: C.cherry } });
    s.addText("核心结论", {
      x: 1.1, y: 1.1, w: 8, h: 0.3,
      fontSize: 16, fontFace: FONT_H, color: C.white, bold: true, margin: 0,
    });
    s.addText("本轮牛市是 AI 存储芯片超级周期（盈利驱动）+ 企业治理改革（估值修复）\n+ 外资自由化（增量资金）+ 国内资金大迁移（流动性）四重因素共振", {
      x: 1.1, y: 1.45, w: 8.2, h: 0.7,
      fontSize: 12, fontFace: FONT_B, color: C.white, margin: 0,
    });
    s.addText([
      { text: "存储芯片 = 高度  ·  改革 = 持续性", options: { bold: true, fontSize: 14, color: C.white } },
    ], {
      x: 1.1, y: 2.15, w: 8, h: 0.4,
      fontFace: FONT_H, margin: 0,
    });

    // Key tracking indicators
    s.addText("关键跟踪指标", {
      x: 0.7, y: 2.9, w: 5, h: 0.3,
      fontSize: 14, fontFace: FONT_H, color: C.white, bold: true, margin: 0,
    });
    const indicators = [
      "三星/SK 海力士季度财报（HBM 出货量 & 价格指引）",
      "韩国半导体月度出口数据",
      "全球 AI Capex（微软、谷歌、亚马逊等云厂商）",
      "外资周度净买卖数据",
      "韩元汇率与美联储政策路径",
      "改革执行进展（库存股注销、独董比例变化）",
    ];
    indicators.forEach((ind, i) => {
      const ix = i < 3 ? 0.7 : 5.2;
      const iy = 3.25 + (i % 3) * 0.33;
      s.addText(ind, {
        x: ix, y: iy, w: 4.2, h: 0.28,
        fontSize: 10, fontFace: FONT_B, color: C.white, bullet: true, margin: 0,
      });
    });

    // Disclaimer
    s.addText("免责声明：本报告基于公开信息整理，不构成投资建议。股市有风险，投资需谨慎。", {
      x: 0.7, y: 5.15, w: 8.6, h: 0.25,
      fontSize: 8, fontFace: FONT_B, color: C.white, italic: true, margin: 0,
    });
  }

  // ── Write ──────────────────────────────────────────────────────
  const outPath = "C:\\Users\\admin\\Desktop\\韩国股市牛市深度分析报告_2025-2026.pptx";
  await pres.writeFile({ fileName: outPath });
  console.log("✅ PPTX saved to: " + outPath);
}

build().catch(e => { console.error(e); process.exit(1); });

const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "北疆算力研究院 × 泓慧能源";
pres.title = "乌兰察布算力标准与战略资产运营方案";

// ─── COLOR PALETTE ─────────────────────────────────────────────
const C = {
  bg:      "0B1120",   // deepest dark
  bgCard:  "1A2332",   // card background
  bgCard2: "16202E",   // alt card
  accent:  "3B82F6",   // primary blue
  accent2: "06B6D4",   // cyan
  green:   "10B981",   // green
  amber:   "F59E0B",   // warm amber
  red:     "EF4444",   // accent red
  text:    "F1F5F9",   // near-white
  muted:   "94A3B8",   // muted gray
  border:  "2D3A4A",   // subtle border
  white:   "FFFFFF",
};

// ─── HELPER: factory for fresh shadow objects ───────────────────
const mkShadow = () => ({ type: "outer", blur: 8, offset: 3, color: "000000", opacity: 0.25 });

// ─── HELPER: add slide number ───────────────────────────────────
function addSlideNum(slide, num, total) {
  slide.addText(`${num} / ${total}`, {
    x: 8.8, y: 5.2, w: 1, h: 0.3,
    fontSize: 9, color: C.muted, fontFace: "Inter", align: "right",
  });
}

// ─── HELPER: section divider bar ────────────────────────────────
function addTopBar(slide) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.04, fill: { color: C.accent },
  });
}

// ═══════════════════════════════════════════════════════════════
// SLIDE 1 · COVER
// ═══════════════════════════════════════════════════════════════
(function () {
  const s = pres.addSlide();
  s.background = { color: C.bg };

  // Subtle accent shapes — top-right glow
  s.addShape(pres.shapes.RECTANGLE, {
    x: 6.5, y: -1.5, w: 6, h: 4, rotate: 15,
    fill: { color: C.accent, transparency: 93 },
  });

  // Main title
  s.addText("从电力搬运工\n到算力定价者", {
    x: 0.8, y: 1.0, w: 6, h: 2.2,
    fontSize: 40, fontFace: "Arial Black", color: C.text, bold: true,
    lineSpacingMultiple: 1.2,
  });

  // Subtitle line
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 3.25, w: 2.0, h: 0.04, fill: { color: C.accent2 },
  });

  // Subtitle
  s.addText("乌兰察布市算力标准与战略资产运营方案", {
    x: 0.8, y: 3.45, w: 6, h: 0.5,
    fontSize: 18, fontFace: "Calibri", color: C.muted,
  });

  // Bottom info bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.0, w: 10, h: 0.625, fill: { color: C.bgCard },
  });
  s.addText("北疆算力研究院  ×  泓慧能源  ×  台达电子  ×  森特股份", {
    x: 0.8, y: 5.0, w: 7, h: 0.625,
    fontSize: 11, fontFace: "Calibri", color: C.muted, valign: "middle",
  });
  s.addText("2026年6月", {
    x: 8.0, y: 5.0, w: 1.8, h: 0.625,
    fontSize: 11, fontFace: "Calibri", color: C.muted, align: "right", valign: "middle",
  });
})();

// ═══════════════════════════════════════════════════════════════
// SLIDE 2 · THE TRAP — price war
// ═══════════════════════════════════════════════════════════════
(function () {
  const s = pres.addSlide();
  s.background = { color: C.bg };
  addTopBar(s);
  addSlideNum(s, 2, 9);

  s.addText("价格战没有赢家", {
    x: 0.8, y: 0.3, w: 9, h: 0.7,
    fontSize: 30, fontFace: "Arial Black", color: C.text, bold: true,
  });

  // Stats row — 3 cards
  const cards = [
    { num: "0.6+", unit: "元/kWh", label: "一线城市\n商业电价", color: C.red },
    { num: "→", unit: "", label: "各地争相比拼\n地价电价补贴", color: C.muted },
    { num: "卷到底", unit: "", label: "政务服务同质化\n赢家通吃失效", color: C.amber },
  ];

  cards.forEach((c, i) => {
    const cx = 0.8 + i * 3.0;
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx, y: 1.3, w: 2.7, h: 1.6,
      fill: { color: C.bgCard }, shadow: mkShadow(),
    });
    s.addText(c.num, {
      x: cx, y: 1.4, w: 2.7, h: 0.7,
      fontSize: 36, fontFace: "Arial Black", color: c.color, align: "center",
    });
    s.addText(c.label, {
      x: cx, y: 2.2, w: 2.7, h: 0.6,
      fontSize: 12, fontFace: "Calibri", color: C.muted, align: "center",
      lineSpacingMultiple: 1.3,
    });
  });

  // Key message
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 3.3, w: 8.4, h: 1.8,
    fill: { color: C.accent, transparency: 90 },
    line: { color: C.accent, width: 1 },
  });

  s.addText([
    { text: "乌兰察布的真正困境：", options: { bold: true, color: C.accent, fontSize: 16, breakLine: true } },
    { text: "不缺数据中心入驻，缺的是", options: { color: C.text, fontSize: 14, breakLine: true } },
    { text: "定义「什么是好算力」的话语权。", options: { color: C.accent2, bold: true, fontSize: 16 } },
  ], {
    x: 1.1, y: 3.5, w: 7.8, h: 1.4,
    fontFace: "Calibri", valign: "middle",
    lineSpacingMultiple: 1.4,
  });
})();

// ═══════════════════════════════════════════════════════════════
// SLIDE 3 · COST ADVANTAGE — 30% barrier
// ═══════════════════════════════════════════════════════════════
(function () {
  const s = pres.addSlide();
  s.background = { color: C.bg };
  addTopBar(s);
  addSlideNum(s, 3, 9);

  s.addText("三重物理壁垒，30% 成本护城河", {
    x: 0.8, y: 0.3, w: 9, h: 0.6,
    fontSize: 26, fontFace: "Arial Black", color: C.text, bold: true,
  });

  s.addText("不是补贴给的，是物理定律决定的——深圳给再多钱也造不出冷凉气候", {
    x: 0.8, y: 0.85, w: 9, h: 0.4,
    fontSize: 12, fontFace: "Calibri", color: C.muted, italic: true,
  });

  const pillars = [
    { 
      icon: "⚡", title: "绿电直供", sub: "电价 0.3 元/kWh", 
      desc: "源网荷储一体化 + 风光就地消纳\n对比一线城市 0.6+ 元/kWh\n贡献约 20 个百分点成本优势",
      bar: C.green, pct: 20,
    },
    { 
      icon: "❄️", title: "冷凉气候 + 液冷", sub: "PUE < 1.2",
      desc: "自然冷却 + 高密度液冷技术\n每度电的算力产出最大化\n贡献约 5–8 个百分点成本优势",
      bar: C.accent2, pct: 8,
    },
    { 
      icon: "🛡️", title: "高可靠供电", sub: "可用率 99.999%",
      desc: "飞轮UPS <2ms 响应 + 双路冗余\n大模型训练不中断、不复算\n贡献约 3–5 个百分点成本优势",
      bar: C.accent, pct: 5,
    },
  ];

  pillars.forEach((p, i) => {
    const cx = 0.8 + i * 3.0;
    // Card
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx, y: 1.45, w: 2.7, h: 3.6,
      fill: { color: C.bgCard }, shadow: mkShadow(),
    });
    // Top accent bar
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx, y: 1.45, w: 2.7, h: 0.06, fill: { color: p.bar },
    });
    // Icon
    s.addText(p.icon, {
      x: cx, y: 1.7, w: 2.7, h: 0.5,
      fontSize: 28, align: "center",
    });
    // Title
    s.addText(p.title, {
      x: cx + 0.2, y: 2.2, w: 2.3, h: 0.35,
      fontSize: 16, fontFace: "Arial Black", color: C.text, bold: true, align: "center",
    });
    // Sub
    s.addText(p.sub, {
      x: cx + 0.2, y: 2.55, w: 2.3, h: 0.3,
      fontSize: 14, fontFace: "Calibri", color: p.bar, bold: true, align: "center",
    });
    // Description
    s.addText(p.desc, {
      x: cx + 0.2, y: 3.0, w: 2.3, h: 1.3,
      fontSize: 10, fontFace: "Calibri", color: C.muted, align: "center",
      lineSpacingMultiple: 1.5,
    });
    // Percentage badge
    s.addShape(pres.shapes.OVAL, {
      x: cx + 0.85, y: 4.4, w: 1.0, h: 0.5,
      fill: { color: p.bar, transparency: 85 },
      line: { color: p.bar, width: 1.5 },
    });
    s.addText(`${p.pct}pp`, {
      x: cx + 0.85, y: 4.4, w: 1.0, h: 0.5,
      fontSize: 14, fontFace: "Arial Black", color: p.bar, align: "center", valign: "middle",
    });
  });
})();

// ═══════════════════════════════════════════════════════════════
// SLIDE 4 · IRON TRIANGLE — three companies
// ═══════════════════════════════════════════════════════════════
(function () {
  const s = pres.addSlide();
  s.background = { color: C.bg };
  addTopBar(s);
  addSlideNum(s, 4, 9);

  s.addText("产业铁三角：可签进合同的战略资产包", {
    x: 0.8, y: 0.3, w: 9, h: 0.6,
    fontSize: 26, fontFace: "Arial Black", color: C.text, bold: true,
  });

  // Three company cards
  const co = [
    {
      name: "台达电子", role: "电力电子核心", tag: "台股 2308 · 全球电源管理龙头",
      items: [
        "SST 固态变压器",
        "800V DC 母线直连",
        "中压配电网接入",
      ],
      deliverable: "SST 设备供货 + 系统集成合同",
      color: C.accent,
    },
    {
      name: "泓慧能源", role: "储能核心", tag: "飞轮储能国产替代标杆",
      items: [
        "飞轮中压 UPS",
        "<2ms 瞬时响应",
        "20年零化学污染",
      ],
      deliverable: "飞轮UPS 供货 + 20年运维协议",
      color: C.accent2,
    },
    {
      name: "森特股份", role: "能源基建", tag: "A股上市 · 工业建筑集成",
      items: [
        "源网荷储一体化",
        "清洁能源系统集成",
        "机房基础设施交付",
      ],
      deliverable: "EPC 总承包 + 绿电 PPA 协议",
      color: C.green,
    },
  ];

  co.forEach((c, i) => {
    const cx = 0.8 + i * 3.0;
    // Card
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx, y: 1.1, w: 2.7, h: 4.0,
      fill: { color: C.bgCard }, shadow: mkShadow(),
    });
    // Accent bar
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx, y: 1.1, w: 0.08, h: 4.0, fill: { color: c.color },
    });

    // Company name
    s.addText(c.name, {
      x: cx + 0.3, y: 1.2, w: 2.2, h: 0.35,
      fontSize: 20, fontFace: "Arial Black", color: C.text, bold: true,
    });
    s.addText(c.role, {
      x: cx + 0.3, y: 1.55, w: 2.2, h: 0.25,
      fontSize: 11, fontFace: "Calibri", color: c.color, bold: true,
    });
    s.addText(c.tag, {
      x: cx + 0.3, y: 1.8, w: 2.2, h: 0.25,
      fontSize: 8, fontFace: "Calibri", color: C.muted, italic: true,
    });

    // Divider
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx + 0.3, y: 2.15, w: 1.0, h: 0.02, fill: { color: C.border },
    });

    // Key capabilities
    c.items.forEach((item, j) => {
      s.addText(item, {
        x: cx + 0.3, y: 2.35 + j * 0.32, w: 2.1, h: 0.28,
        fontSize: 11, fontFace: "Calibri", color: C.text,
        bullet: true,
      });
    });

    // Deliverable box
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx + 0.2, y: 4.2, w: 2.3, h: 0.7,
      fill: { color: c.color, transparency: 88 },
      line: { color: c.color, width: 0.5 },
    });
    s.addText([
      { text: "可交付成果\n", options: { fontSize: 8, color: C.muted, breakLine: true } },
      { text: c.deliverable, options: { fontSize: 9, color: c.color, bold: true } },
    ], {
      x: cx + 0.3, y: 4.2, w: 2.1, h: 0.7,
      fontFace: "Calibri", valign: "middle",
      lineSpacingMultiple: 1.3,
    });
  });
})();

// ═══════════════════════════════════════════════════════════════
// SLIDE 5 · WEAPON 1 — SAU Standard
// ═══════════════════════════════════════════════════════════════
(function () {
  const s = pres.addSlide();
  s.background = { color: C.bg };
  addTopBar(s);
  addSlideNum(s, 5, 9);

  s.addText("武器一：SAU 标准——谁定标准，谁定价格", {
    x: 0.8, y: 0.3, w: 9, h: 0.6,
    fontSize: 26, fontFace: "Arial Black", color: C.text, bold: true,
  });

  // Left: problem
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 1.2, w: 4.0, h: 1.5,
    fill: { color: C.bgCard }, shadow: mkShadow(),
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 1.2, w: 0.06, h: 1.5, fill: { color: C.red },
  });
  s.addText("现在", {
    x: 1.1, y: 1.3, w: 3.5, h: 0.3,
    fontSize: 12, fontFace: "Calibri", color: C.red, bold: true,
  });
  s.addText([
    { text: "• 算力无法统一度量——GPU小时、TFLOPS、Token 混用\n", options: { breakLine: true } },
    { text: "• 企业自报性能指标，无法跨厂商比价\n", options: { breakLine: true } },
    { text: "• 绿电含量、碳足迹无从追溯", options: {} },
  ], {
    x: 1.1, y: 1.65, w: 3.5, h: 0.9,
    fontSize: 10, fontFace: "Calibri", color: C.muted, lineSpacingMultiple: 1.4,
  });

  // Arrow
  s.addText("→", {
    x: 4.3, y: 1.5, w: 0.8, h: 0.8,
    fontSize: 32, fontFace: "Arial Black", color: C.accent, align: "center", valign: "middle",
  });

  // Right: solution
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.2, y: 1.2, w: 4.0, h: 1.5,
    fill: { color: C.bgCard }, shadow: mkShadow(),
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.2, y: 1.2, w: 0.06, h: 1.5, fill: { color: C.green },
  });
  s.addText("乌兰察布方案", {
    x: 5.5, y: 1.3, w: 3.5, h: 0.3,
    fontSize: 12, fontFace: "Calibri", color: C.green, bold: true,
  });
  s.addText([
    { text: "• SAU = 1000 Token 推理基准，像卖电按「度」一样卖算力\n", options: { breakLine: true } },
    { text: "• 联合工信部院所起草，申报团体/行业标准\n", options: { breakLine: true } },
    { text: "• 每单位算力标注绿电含量与碳足迹", options: {} },
  ], {
    x: 5.5, y: 1.65, w: 3.5, h: 0.9,
    fontSize: 10, fontFace: "Calibri", color: C.text, lineSpacingMultiple: 1.4,
  });

  // Bottom: path diagram
  s.addText("标准落地路径（不撞合规红线）", {
    x: 0.8, y: 3.0, w: 5, h: 0.4,
    fontSize: 14, fontFace: "Arial Black", color: C.amber, bold: true,
  });

  const steps = [
    "联合工信部\n下属院所起草", "申报团体标准\n/行业标准", "乌兰察布率先\n贯标示范", "发布「乌兰察布\n算力价格指数」"
  ];
  steps.forEach((step, i) => {
    const sx = 0.8 + i * 2.3;
    s.addShape(pres.shapes.RECTANGLE, {
      x: sx, y: 3.5, w: 2.0, h: 1.0,
      fill: { color: C.bgCard }, shadow: mkShadow(),
    });
    s.addText(`0${i + 1}`, {
      x: sx, y: 3.5, w: 0.5, h: 1.0,
      fontSize: 24, fontFace: "Arial Black", color: C.accent, align: "center", valign: "middle",
      transparency: 40,
    });
    s.addText(step, {
      x: sx + 0.5, y: 3.55, w: 1.4, h: 0.9,
      fontSize: 9, fontFace: "Calibri", color: C.text, valign: "middle",
      lineSpacingMultiple: 1.3,
    });
    // Arrow between steps
    if (i < 3) {
      s.addText("▸", {
        x: sx + 1.8, y: 3.7, w: 0.5, h: 0.5,
        fontSize: 16, color: C.border, align: "center",
      });
    }
  });

  // Key insight
  s.addText("不是「自定标准」，是「率先采纳并示范执行」——这个话术差距决定方案能不能过合规审查。", {
    x: 0.8, y: 4.7, w: 8.4, h: 0.4,
    fontSize: 10, fontFace: "Calibri", color: C.muted, italic: true,
  });
})();

// ═══════════════════════════════════════════════════════════════
// SLIDE 6 · WEAPON 2 — Clearing Platform
// ═══════════════════════════════════════════════════════════════
(function () {
  const s = pres.addSlide();
  s.background = { color: C.bg };
  addTopBar(s);
  addSlideNum(s, 6, 9);

  s.addText("武器二：算力清算平台——交易与税收锁在本地", {
    x: 0.8, y: 0.3, w: 9, h: 0.6,
    fontSize: 26, fontFace: "Arial Black", color: C.text, bold: true,
  });

  // Core logic box
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 1.1, w: 8.4, h: 1.2,
    fill: { color: C.bgCard }, shadow: mkShadow(),
  });
  s.addText([
    { text: "核心打法：不强制接入 → 利益绑定\n", options: { bold: true, color: C.accent, fontSize: 14, breakLine: true } },
    { text: "接入平台 = 享受绿电优惠电价 + 优先供电保障 + ABS 融资绿色通道", options: { color: C.text, fontSize: 12 } },
  ], {
    x: 1.1, y: 1.2, w: 7.8, h: 0.9,
    fontFace: "Calibri", valign: "middle", lineSpacingMultiple: 1.5,
  });

  // Three pillars
  const flows = [
    { title: "交易流", desc: "所有算力交易以 SAU\n为计量单位在平台撮合\n实时定价、公开透明", icon: "📊" },
    { title: "资金流", desc: "国有大行底层结算\n交易资金不离开\n乌兰察布金融体系", icon: "🏦" },
    { title: "票据流", desc: "电子发票自动归集\n纳税地在乌兰察布\n税收贡献全额留存", icon: "📋" },
  ];

  flows.forEach((f, i) => {
    const fx = 0.8 + i * 3.0;
    s.addShape(pres.shapes.RECTANGLE, {
      x: fx, y: 2.55, w: 2.7, h: 1.5,
      fill: { color: C.bgCard }, shadow: mkShadow(),
    });
    s.addText(f.icon, {
      x: fx, y: 2.6, w: 0.6, h: 0.5, fontSize: 22, align: "center",
    });
    s.addText(f.title, {
      x: fx + 0.6, y: 2.6, w: 1.9, h: 0.4,
      fontSize: 16, fontFace: "Arial Black", color: C.accent2, bold: true,
    });
    s.addText(f.desc, {
      x: fx + 0.2, y: 3.1, w: 2.3, h: 0.8,
      fontSize: 10, fontFace: "Calibri", color: C.muted, lineSpacingMultiple: 1.4,
    });
  });

  // Evolution path
  s.addText("平台进化路径（三年三级跳）", {
    x: 0.8, y: 4.15, w: 4, h: 0.3,
    fontSize: 12, fontFace: "Arial Black", color: C.amber, bold: true,
  });

  const evo = [
    { phase: "Y1", label: "交易清算\n三流合一", color: C.accent },
    { phase: "Y2", label: "算力贷\n流水授信", color: C.accent2 },
    { phase: "Y3", label: "算力ABS\n金融定价中心", color: C.green },
  ];
  evo.forEach((e, j) => {
    const ex = 0.8 + j * 3.0;
    s.addShape(pres.shapes.RECTANGLE, {
      x: ex, y: 4.55, w: 2.7, h: 0.65,
      fill: { color: e.color, transparency: 88 },
      line: { color: e.color, width: 0.5 },
    });
    s.addText([
      { text: e.phase + "  ", options: { bold: true, color: e.color } },
      { text: e.label, options: { color: C.text } },
    ], {
      x: ex + 0.15, y: 4.6, w: 2.4, h: 0.55,
      fontSize: 10, fontFace: "Calibri", valign: "middle",
    });
    if (j < 2) {
      s.addText("→", {
        x: ex + 2.5, y: 4.7, w: 0.5, h: 0.35,
        fontSize: 16, color: C.border, align: "center",
      });
    }
  });
})();

// ═══════════════════════════════════════════════════════════════
// SLIDE 7 · WEAPON 3 — Trust + ABS
// ═══════════════════════════════════════════════════════════════
(function () {
  const s = pres.addSlide();
  s.background = { color: C.bg };
  addTopBar(s);
  addSlideNum(s, 7, 9);

  s.addText("武器三：信托＋ABS——财政零负担撬动社会资本", {
    x: 0.8, y: 0.3, w: 9, h: 0.6,
    fontSize: 26, fontFace: "Arial Black", color: C.text, bold: true,
  });

  // Priority / Subordinate cards
  // Priority
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 1.1, w: 3.8, h: 2.5,
    fill: { color: C.bgCard }, shadow: mkShadow(),
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 1.1, w: 3.8, h: 0.06, fill: { color: C.accent },
  });
  s.addText("优先级份额 (75%)", {
    x: 1.1, y: 1.2, w: 3.3, h: 0.3,
    fontSize: 16, fontFace: "Arial Black", color: C.accent, bold: true,
  });
  s.addText([
    { text: "预期收益：5.5%–6.5% 按季分配\n", options: { breakLine: true } },
    { text: "期限：15–20 年，匹配保险/银行资金久期\n", options: { breakLine: true } },
    { text: "增信：DSCR≥1.3 + 运营方母公司连带担保\n", options: { breakLine: true } },
    { text: "评级目标：AA+ 以上\n", options: { breakLine: true } },
    { text: "投资者：保险资金 · 银行理财子公司", options: {} },
  ], {
    x: 1.1, y: 1.65, w: 3.3, h: 1.7,
    fontSize: 10, fontFace: "Calibri", color: C.text, lineSpacingMultiple: 1.5,
  });

  // Subordinate
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.0, y: 1.1, w: 4.2, h: 2.5,
    fill: { color: C.bgCard }, shadow: mkShadow(),
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.0, y: 1.1, w: 4.2, h: 0.06, fill: { color: C.amber },
  });
  s.addText("次级份额 (25%) · 四重超额收益", {
    x: 5.3, y: 1.2, w: 3.6, h: 0.3,
    fontSize: 16, fontFace: "Arial Black", color: C.amber, bold: true,
  });

  const subItems = [
    { label: "PUE优化分成", desc: "实际PUE<1.25, 节约电费30%-50%归入收益池" },
    { label: "碳资产收益", desc: "CCER/VCS备案交易净收入全额归入" },
    { label: "销售技术服务费", desc: "引荐客户促成飞轮销售, 按销售额5%-8%收取" },
    { label: "辅助服务收入", desc: "参与蒙西电网调频/需求响应净收益全额归入" },
  ];
  subItems.forEach((si, k) => {
    s.addText([
      { text: si.label + "  ", options: { bold: true, color: C.amber } },
      { text: si.desc, options: { color: C.muted } },
    ], {
      x: 5.3, y: 1.65 + k * 0.45, w: 3.6, h: 0.4,
      fontSize: 9, fontFace: "Calibri", lineSpacingMultiple: 1.2,
    });
  });

  // Bottom: key numbers
  s.addText("规模测算", {
    x: 0.8, y: 3.75, w: 3, h: 0.3,
    fontSize: 14, fontFace: "Arial Black", color: C.green, bold: true,
  });

  const metrics = [
    { num: "2.6亿", label: "单个50MW项目\n撬动社会资本", color: C.accent },
    { num: "20亿+", label: "东数西算八枢纽\n复制推广总规模", color: C.accent2 },
    { num: "100亿+", label: "产业链上下游\n带动产值", color: C.green },
  ];
  metrics.forEach((m, mi) => {
    const mx = 0.8 + mi * 3.0;
    s.addShape(pres.shapes.RECTANGLE, {
      x: mx, y: 4.2, w: 2.7, h: 1.0,
      fill: { color: C.bgCard }, shadow: mkShadow(),
    });
    s.addText(m.num, {
      x: mx, y: 4.2, w: 2.7, h: 0.55,
      fontSize: 30, fontFace: "Arial Black", color: m.color, align: "center", valign: "middle",
    });
    s.addText(m.label, {
      x: mx, y: 4.75, w: 2.7, h: 0.4,
      fontSize: 9, fontFace: "Calibri", color: C.muted, align: "center",
      lineSpacingMultiple: 1.2,
    });
  });
})();

// ═══════════════════════════════════════════════════════════════
// SLIDE 8 · ROADMAP
// ═══════════════════════════════════════════════════════════════
(function () {
  const s = pres.addSlide();
  s.background = { color: C.bg };
  addTopBar(s);
  addSlideNum(s, 8, 9);

  s.addText("路线图：百日攻坚 → 三年定价中心", {
    x: 0.8, y: 0.3, w: 9, h: 0.6,
    fontSize: 26, fontFace: "Arial Black", color: C.text, bold: true,
  });

  // Timeline
  const phases = [
    {
      time: "第 1–30 天", title: "建机制",
      items: [
        "成立「智算特区建设办公室」\n市委书记/市长挂帅",
        "完成算电协同试点申报材料\n向自治区发改委专题汇报",
        "三家技术企业签署\n排他性战略合作协议",
      ],
      color: C.accent,
    },
    {
      time: "第 31–60 天", title: "定标准",
      items: [
        "联合工信部院所召开闭门研讨会",
        "起草《SAU 计量规范》第一版",
        "起草《高可靠机房技术导则》\n定向征求意见",
      ],
      color: C.accent2,
    },
    {
      time: "第 61–100 天", title: "落负载",
      items: [
        "定向锁定 3–5 家头部\n大模型企业签署交付承诺书",
        "部署测试负载至\n乌兰察布高标准机房",
        "清算平台技术方案\n完成评审和招标",
      ],
      color: C.amber,
    },
    {
      time: "1–3 年", title: "成闭环",
      items: [
        "SAU 标准公开发布\n清算平台上线运营",
        "首单算力ABS发行\n「算力价格指数」按季发布",
        "晋升全国算力\n定价与清算中心",
      ],
      color: C.green,
    },
  ];

  phases.forEach((p, i) => {
    const px = 0.5 + i * 2.35;
    // Phase label
    s.addShape(pres.shapes.RECTANGLE, {
      x: px, y: 1.1, w: 2.1, h: 0.55,
      fill: { color: p.color, transparency: 82 },
      line: { color: p.color, width: 1 },
    });
    s.addText([
      { text: p.title + "  ", options: { bold: true, color: p.color, fontSize: 15 } },
      { text: p.time, options: { color: C.muted, fontSize: 9 } },
    ], {
      x: px + 0.1, y: 1.1, w: 1.9, h: 0.55,
      fontFace: "Calibri", valign: "middle",
    });

    // Content card
    s.addShape(pres.shapes.RECTANGLE, {
      x: px, y: 1.75, w: 2.1, h: 2.8,
      fill: { color: C.bgCard }, shadow: mkShadow(),
    });

    p.items.forEach((item, j) => {
      // Dot
      s.addShape(pres.shapes.OVAL, {
        x: px + 0.15, y: 1.95 + j * 0.75, w: 0.12, h: 0.12,
        fill: { color: p.color },
      });
      s.addText(item, {
        x: px + 0.4, y: 1.85 + j * 0.75, w: 1.55, h: 0.65,
        fontSize: 8.5, fontFace: "Calibri", color: C.text,
        lineSpacingMultiple: 1.35,
      });
    });

    // Connector line
    if (i < 3) {
      s.addShape(pres.shapes.LINE, {
        x: px + 2.1, y: 2.8, w: 0.25, h: 0,
        line: { color: C.border, width: 1.5, dashType: "dash" },
      });
    }
  });

  // Bottom emphasis
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 4.75, w: 9.0, h: 0.45,
    fill: { color: C.accent, transparency: 92 },
  });
  s.addText("每个节点都有量化交付物——不是「成立了办公室」, 是「第100天首批企业落地测试」", {
    x: 0.8, y: 4.75, w: 8.4, h: 0.45,
    fontSize: 10, fontFace: "Calibri", color: C.muted, italic: true, valign: "middle",
  });
})();

// ═══════════════════════════════════════════════════════════════
// SLIDE 9 · CONCLUSION
// ═══════════════════════════════════════════════════════════════
(function () {
  const s = pres.addSlide();
  s.background = { color: C.bg };

  // Ambient glow
  s.addShape(pres.shapes.RECTANGLE, {
    x: -1, y: 2, w: 8, h: 3, rotate: -10,
    fill: { color: C.accent, transparency: 95 },
  });

  s.addText("不是招商引资\n是重新定义游戏规则", {
    x: 0.8, y: 0.8, w: 8, h: 1.8,
    fontSize: 38, fontFace: "Arial Black", color: C.text, bold: true,
    lineSpacingMultiple: 1.2,
  });

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 2.7, w: 2.5, h: 0.04, fill: { color: C.accent2 },
  });

  // Core proposition
  const props = [
    "三家技术企业 + 创新金融工具 + 地方平台",
    "= 乌兰察布定义中国 AI 算力的游戏规则",
    "",
    "过去十年：把电送出去",
    "未来十年：把算力产出来、量清楚、卖出去、留下来",
  ];
  s.addText(props.join("\n"), {
    x: 0.8, y: 2.95, w: 8, h: 1.5,
    fontSize: 14, fontFace: "Calibri", color: C.muted,
    lineSpacingMultiple: 1.6,
  });

  // Call to action box
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: 4.5, w: 8.4, h: 0.8,
    fill: { color: C.accent, transparency: 85 },
    line: { color: C.accent, width: 1.5 },
  });
  s.addText("建议市委、市政府主要领导专题听取汇报，并立即启动「百日攻坚计划」。", {
    x: 1.1, y: 4.5, w: 7.8, h: 0.8,
    fontSize: 14, fontFace: "Calibri", color: C.text, align: "center", valign: "middle",
    bold: true,
  });
})();

// ─── OUTPUT ────────────────────────────────────────────────────
const outPath = "/root/.hermes/cache/documents/乌兰察布算力标准与战略资产方案.pptx";
pres.writeFile({ fileName: outPath }).then(() => {
  console.log("✅ PPT saved to: " + outPath);
}).catch(err => {
  console.error("❌ Error:", err);
});

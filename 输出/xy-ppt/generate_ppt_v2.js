const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";  // 13.3" x 7.5" — matches template
pres.author = "云南民族大学";
pres.title = "人工智能对我国制造业就业质量的影响研究";

// ============================================================
// Color palette
// ============================================================
const C = {
  navy: "1A3A5C",       // 深海军蓝 - 主色
  blue: "1A5276",       // 中蓝
  lightBlue: "2980B9",  // 亮蓝
  paleBlue: "D4E6F1",   // 浅蓝
  iceBlue: "EBF5FB",    // 冰蓝
  white: "FFFFFF",
  dark: "0D2B45",       // 极深蓝 - 封面/章节页背景
  text: "2C3E50",       // 正文
  textGray: "5D6D7E",   // 灰色文字
  gold: "D4AF37",       // 金色强调
  tableHead: "1A3A5C",  // 表头
  tableStripe: "F2F8FC",
  accent: "E74C3C",     // 红色标注
};

const TOTAL = 24;

// ============================================================
// Helpers
// ============================================================
const FONT = "Microsoft YaHei";

// Factory for shadow to avoid mutation bugs
const shadow = () => ({ type: "outer", blur: 4, offset: 2, angle: 135, color: "000000", opacity: 0.08 });

function footer(slide, n) {
  slide.addText(String(n), {
    x: 12.2, y: 7.05, w: 0.8, h: 0.3,
    fontSize: 8, fontFace: FONT, color: C.textGray, align: "right", margin: 0,
  });
}

// Section divider slide
function sectionSlide(title, subtitle, num) {
  const slide = pres.addSlide();
  slide.background = { color: C.dark };

  // Top accent line
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 13.3, h: 0.06, fill: { color: C.gold },
  });

  // Section number big
  slide.addText(String(num).padStart(2, "0"), {
    x: 0.8, y: 1.2, w: 2, h: 1.5,
    fontSize: 72, fontFace: FONT, color: C.gold, bold: true, margin: 0, valign: "middle",
  });

  // Vertical gold bar
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 3.0, y: 1.6, w: 0.05, h: 2.0, fill: { color: C.gold },
  });

  slide.addText(title, {
    x: 3.5, y: 1.8, w: 9, h: 0.9,
    fontSize: 34, fontFace: FONT, color: C.white, bold: true, margin: 0,
  });
  slide.addText(subtitle, {
    x: 3.5, y: 2.7, w: 9, h: 0.5,
    fontSize: 16, fontFace: FONT, color: C.paleBlue, margin: 0,
  });

  // Bottom accent
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 7.44, w: 13.3, h: 0.06, fill: { color: C.gold },
  });

  footer(slide, num);
  return slide;
}

// Content slide with standard header
function contentSlide(title, subtitle) {
  const slide = pres.addSlide();
  slide.background = { color: C.white };

  // Top bar
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 13.3, h: 0.06, fill: { color: C.navy },
  });

  // Title area
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0.06, w: 13.3, h: 0.95,
    fill: { color: C.navy },
  });

  slide.addText(title, {
    x: 0.7, y: 0.12, w: 12, h: 0.55,
    fontSize: 24, fontFace: FONT, color: C.white, bold: true, margin: 0,
  });
  if (subtitle) {
    slide.addText(subtitle, {
      x: 0.7, y: 0.62, w: 12, h: 0.3,
      fontSize: 11, fontFace: FONT, color: C.paleBlue, margin: 0,
    });
  }

  // Bottom line
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 7.44, w: 13.3, h: 0.06, fill: { color: C.navy },
  });

  return slide;
}

// ============================================================
// SLIDE 1: 封面
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.dark };

  // Decorative geometric elements
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 13.3, h: 0.08, fill: { color: C.blue },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0.08, w: 13.3, h: 0.04, fill: { color: C.gold },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 7.38, w: 13.3, h: 0.04, fill: { color: C.gold },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 7.42, w: 13.3, h: 0.08, fill: { color: C.blue },
  });

  // Large decorative circle (subtle)
  slide.addShape(pres.shapes.OVAL, {
    x: 9.5, y: 0.5, w: 4.5, h: 4.5,
    fill: { color: C.navy, transparency: 50 },
  });
  slide.addShape(pres.shapes.OVAL, {
    x: -1.5, y: 3.5, w: 3.5, h: 3.5,
    fill: { color: C.navy, transparency: 60 },
  });

  // Category tag
  slide.addText("硕士学位论文答辩", {
    x: 1.2, y: 0.7, w: 4, h: 0.45,
    fontSize: 14, fontFace: FONT, color: C.gold, margin: 0,
  });

  // Main title
  slide.addText("人工智能对我国制造业\n就业质量的影响研究", {
    x: 1.2, y: 1.8, w: 8.5, h: 2.2,
    fontSize: 38, fontFace: FONT, color: C.white, bold: true,
    lineSpacingMultiple: 1.3, margin: 0,
  });

  // Gold divider
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 1.2, y: 4.2, w: 3.5, h: 0.03, fill: { color: C.gold },
  });

  // Info block
  slide.addText([
    { text: "培养单位：云南民族大学经济学院", options: { breakLine: true } },
    { text: "学科专业：国民经济学", options: { breakLine: true } },
    { text: "研究方向：宏观经济运行与调控", options: { breakLine: true } },
    { text: "2025年12月", options: {} },
  ], {
    x: 1.2, y: 4.5, w: 6, h: 2.0,
    fontSize: 14, fontFace: FONT, color: C.paleBlue,
    lineSpacingMultiple: 1.8, margin: 0,
  });

  footer(slide, 1);
})();

// ============================================================
// SLIDE 2: 目录
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };

  // Top bar
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 13.3, h: 0.06, fill: { color: C.navy },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 7.44, w: 13.3, h: 0.06, fill: { color: C.navy },
  });

  // Title
  slide.addText("汇报提纲", {
    x: 0.7, y: 0.3, w: 4, h: 0.6,
    fontSize: 28, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });
  slide.addText("Presentation Outline", {
    x: 0.7, y: 0.8, w: 4, h: 0.3,
    fontSize: 11, fontFace: FONT, color: C.textGray, margin: 0,
  });

  const sections = [
    { num: "01", title: "研究背景与意义", desc: "现实背景 / 理论背景 / 研究问题" },
    { num: "02", title: "文献综述与理论框架", desc: "三重文献脉络 / 四大理论基础" },
    { num: "03", title: "研究设计与变量测度", desc: "模型构建 / 变量测度 / 数据来源" },
    { num: "04", title: "实证结果与异质性分析", desc: "基准回归 / 稳健性检验 / 三维异质性" },
    { num: "05", title: "机制检验与传导路径", desc: "劳动生产率 / 人力资本积累" },
    { num: "06", title: "研究结论与政策建议", desc: "核心发现 / 政策启示 / 研究展望" },
  ];

  const startY = 1.8;
  const itemH = 0.82;

  // Vertical connecting line
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 3.1, y: startY + 0.45, w: 0.025, h: sections.length * itemH - 0.6,
    fill: { color: C.paleBlue },
  });

  sections.forEach((s, i) => {
    const y = startY + i * itemH;

    // Diamond (simulated with small rect for number)
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 2.6, y: y + 0.1, w: 1.0, h: 0.42,
      fill: { color: i === 0 ? C.navy : C.paleBlue },
    });
    slide.addText(s.num, {
      x: 2.6, y: y + 0.1, w: 1.0, h: 0.42,
      fontSize: 14, fontFace: FONT, color: i === 0 ? C.white : C.navy,
      bold: true, align: "center", valign: "middle", margin: 0,
    });

    // Title
    slide.addText(s.title, {
      x: 3.9, y: y + 0.02, w: 5, h: 0.35,
      fontSize: 17, fontFace: FONT, color: C.text, bold: true, margin: 0, valign: "middle",
    });
    // Desc
    slide.addText(s.desc, {
      x: 3.9, y: y + 0.38, w: 6, h: 0.28,
      fontSize: 10.5, fontFace: FONT, color: C.textGray, margin: 0, valign: "middle",
    });
  });

  footer(slide, 2);
})();

// ============================================================
// SLIDE 3: Section Divider — 研究背景
// ============================================================
sectionSlide("研究背景与意义", "人工智能时代制造业就业面临的机遇与挑战", 3);

// ============================================================
// SLIDE 4: 研究背景
// ============================================================
(() => {
  const slide = contentSlide("研究背景", "Research Background");

  const leftX = 0.7;
  const colW = 5.8;

  // Left card: 现实背景
  slide.addShape(pres.shapes.RECTANGLE, {
    x: leftX, y: 1.4, w: colW, h: 3.7,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: leftX, y: 1.4, w: 0.07, h: 3.7, fill: { color: C.navy },
  });

  slide.addText("现实背景", {
    x: leftX + 0.35, y: 1.6, w: colW - 0.6, h: 0.4,
    fontSize: 18, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  const realityBullets = [
    "全球AI产业规模快速增长，预计2030年将达15.7万亿美元",
    "中国制造业正处于智能化转型升级关键期",
    "\"机器换人\"引发结构性就业矛盾，就业质量成为紧迫议题",
    "二十大报告明确提出\"促进高质量充分就业\"",
    "制造业就业从\"数量优先\"向\"质量导向\"转变",
  ];
  slide.addText(realityBullets.map((t, i) => ({
    text: t,
    options: { bullet: true, breakLine: i < realityBullets.length - 1, fontSize: 13, fontFace: FONT, color: C.text },
  })), {
    x: leftX + 0.35, y: 2.15, w: colW - 0.7, h: 2.7,
    lineSpacingMultiple: 1.65, margin: 0,
  });

  // Right card: 理论背景
  const rightX = 6.8;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rightX, y: 1.4, w: colW, h: 3.7,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rightX, y: 1.4, w: 0.07, h: 3.7, fill: { color: C.navy },
  });

  slide.addText("理论背景", {
    x: rightX + 0.35, y: 1.6, w: colW - 0.6, h: 0.4,
    fontSize: 18, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  const theoryBullets = [
    "技能偏向型技术进步(SBTC)理论重塑劳动力需求结构",
    "AI对就业存在\"创造—替代—补偿\"三重效应",
    "现有研究多聚焦就业数量，就业质量系统分析较少",
    "中国情境下区域—行业—技能三维异质性实证证据不足",
    "中介传导路径的理论机制尚待深入验证",
  ];
  slide.addText(theoryBullets.map((t, i) => ({
    text: t,
    options: { bullet: true, breakLine: i < theoryBullets.length - 1, fontSize: 13, fontFace: FONT, color: C.text },
  })), {
    x: rightX + 0.35, y: 2.15, w: colW - 0.7, h: 2.7,
    lineSpacingMultiple: 1.65, margin: 0,
  });

  // Gap callout at bottom
  slide.addShape(pres.shapes.RECTANGLE, {
    x: leftX, y: 5.45, w: 11.9, h: 0.7,
    fill: { color: "FEF9E7" }, line: { color: C.gold, width: 1 },
  });
  slide.addText([
    { text: "研究切入点：", options: { bold: true, color: C.navy } },
    { text: "将AI、制造业升级与就业质量纳入统一框架，系统分析多维影响、传导机制与异质性特征", options: { color: C.text } },
  ], {
    x: leftX + 0.3, y: 5.5, w: 11.3, h: 0.6,
    fontSize: 13, fontFace: FONT, margin: 0, valign: "middle",
  });

  footer(slide, 4);
})();

// ============================================================
// SLIDE 5: 研究问题与意义
// ============================================================
(() => {
  const slide = contentSlide("研究问题与意义", "Research Questions & Significance");

  // Core question — prominent box
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.4, w: 11.9, h: 1.25,
    fill: { color: C.navy }, shadow: shadow(),
  });

  slide.addText("核心研究问题", {
    x: 1.0, y: 1.5, w: 3, h: 0.35,
    fontSize: 13, fontFace: FONT, color: C.gold, bold: true, margin: 0,
  });
  slide.addText("人工智能驱动制造业产业升级的同时，如何影响就业质量？通过什么路径和机制传导？在不同区域、行业和技能群体间表现为何种差异化的异质性效应？", {
    x: 1.0, y: 1.85, w: 11.3, h: 0.65,
    fontSize: 15, fontFace: FONT, color: C.white, margin: 0, lineSpacingMultiple: 1.4,
  });

  // Two cards below
  const cardY = 3.0;
  const cardH = 3.2;

  // Left: 理论意义
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: cardY, w: 5.8, h: cardH,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: cardY, w: 5.8, h: 0.06, fill: { color: C.navy },
  });

  slide.addText("理论意义", {
    x: 1.0, y: cardY + 0.2, w: 5.3, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  slide.addText([
    { text: "丰富SBTC理论在就业质量维度的应用与验证", options: { bullet: true, breakLine: true } },
    { text: "构建四维就业质量综合评价体系，拓展测度方法", options: { bullet: true, breakLine: true } },
    { text: "揭示AI影响就业质量的传导机制\"黑箱\"", options: { bullet: true, breakLine: true } },
    { text: "为劳动力市场分割理论提供AI时代的中国证据", options: { bullet: true, breakLine: true } },
  ], {
    x: 1.0, y: cardY + 0.7, w: 5.3, h: 2.2,
    fontSize: 13, fontFace: FONT, color: C.text, lineSpacingMultiple: 1.8, margin: 0,
  });

  // Right: 现实意义
  const rx = 6.8;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: cardY, w: 5.8, h: cardH,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: cardY, w: 5.8, h: 0.06, fill: { color: C.navy },
  });

  slide.addText("现实意义", {
    x: rx + 0.3, y: cardY + 0.2, w: 5.3, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  slide.addText([
    { text: "为\"稳就业\"与\"促升级\"政策协调提供实证依据", options: { bullet: true, breakLine: true } },
    { text: "为分区域、分行业、分技能的精准施策提供参考", options: { bullet: true, breakLine: true } },
    { text: "为制造业职业技能培训体系优化提供方向", options: { bullet: true, breakLine: true } },
    { text: "助力共同富裕目标下的就业质量协同提升", options: { bullet: true, breakLine: true } },
  ], {
    x: rx + 0.3, y: cardY + 0.7, w: 5.3, h: 2.2,
    fontSize: 13, fontFace: FONT, color: C.text, lineSpacingMultiple: 1.8, margin: 0,
  });

  footer(slide, 5);
})();

// ============================================================
// SLIDE 6: Section — 文献综述与理论框架
// ============================================================
sectionSlide("文献综述与理论框架", "从文献脉络梳理到理论基石构建", 6);

// ============================================================
// SLIDE 7: 文献综述
// ============================================================
(() => {
  const slide = contentSlide("文献综述", "Literature Review — 三条研究脉络");

  const streams = [
    {
      title: "脉络一：AI对就业数量的影响",
      body: "早期聚焦\"替代效应\"与\"创造效应\"的净效果。Autor等(2015)提出任务模型框架；Acemoglu & Restrepo(2018)发现自动化减少就业；Frey & Osborne(2017)估计47%岗位面临高风险。中国情境下，孙早等(2019)发现制造业岗位呈\"极化\"趋势——高技能与低技能岗位扩张，中等技能岗位收缩。",
    },
    {
      title: "脉络二：就业质量的测度与影响因素",
      body: "国际劳工组织(ILO)提出体面劳动框架；欧洲基金会构建四维度指数。国内学者赖德胜(2011)、张车伟(2018)等从收入、工作环境、社会保障等维度构建中国就业质量指标体系。但现有测度框架尚未系统性纳入技术冲击维度，缺乏对AI影响的敏感性。",
    },
    {
      title: "脉络三：技术进步与劳动力市场结构",
      body: "Goldin & Katz(2008)提出SBTC理论，Acemoglu & Autor(2011)发展为任务偏向型技术进步(RBTC)框架。近年AI偏向高技能的特征得到实证支持(王林辉等，2020)。劳动力市场分割理论为理解技术冲击的群体差异性提供了结构性视角。",
    },
  ];

  streams.forEach((s, i) => {
    const y = 1.35 + i * 1.8;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.7, y: y, w: 11.9, h: 1.55,
      fill: { color: C.iceBlue }, shadow: shadow(),
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.7, y: y, w: 0.07, h: 1.55, fill: { color: C.blue },
    });

    slide.addText(s.title, {
      x: 1.1, y: y + 0.15, w: 11.2, h: 0.32,
      fontSize: 15, fontFace: FONT, color: C.navy, bold: true, margin: 0,
    });
    slide.addText(s.body, {
      x: 1.1, y: y + 0.52, w: 11.2, h: 0.9,
      fontSize: 12, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.45,
    });
  });

  // Gap box
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 6.55, w: 11.9, h: 0.7,
    fill: { color: "FEF9E7" }, line: { color: C.gold, width: 1.2 },
  });
  slide.addText([
    { text: "研究缺口：", options: { bold: true, color: C.navy } },
    { text: "现有研究多聚焦AI对就业数量的影响，对多维度就业质量的系统性分析不足；中国省级面板数据的实证证据有限；传导机制和三维异质性分析有待系统深入。", options: { color: C.text } },
  ], {
    x: 1.0, y: 6.6, w: 11.3, h: 0.6,
    fontSize: 12, fontFace: FONT, margin: 0, valign: "middle", lineSpacingMultiple: 1.3,
  });

  footer(slide, 7);
})();

// ============================================================
// SLIDE 8: 理论框架
// ============================================================
(() => {
  const slide = contentSlide("理论框架", "Theoretical Framework — 四大理论支柱");

  const theories = [
    {
      name: "配第-克拉克定理",
      desc: "产业结构从农业→工业→服务业演进，劳动力随之转移。AI加速制造业智能化转型，深刻改变劳动力在产业间的分布结构与质量需求层次。",
    },
    {
      name: "技能偏向型技术进步 (SBTC)",
      desc: "技术进步提高高技能劳动相对需求，降低低技能劳动需求。AI作为典型技能偏向型技术，可能导致就业质量\"技能分层\"加剧，扩大群体间差距。",
    },
    {
      name: "人力资本理论",
      desc: "教育投资提高劳动者生产率与适应能力。AI环境下，人力资本积累是劳动者适应技术变革、提升就业质量的关键中介路径和个体护盾。",
    },
    {
      name: "劳动力市场分割理论",
      desc: "市场分割为一级市场（高工资、高稳定）和二级市场（低工资、高流动）。AI可能加剧或缓解这种分割，导致不同群体的差异化就业质量影响。",
    },
  ];

  theories.forEach((t, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.7 + col * 6.15;
    const y = 1.35 + row * 2.8;
    const w = 5.8;
    const h = 2.5;

    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w, h,
      fill: { color: C.white },
      line: { color: C.paleBlue, width: 1.2 },
      shadow: shadow(),
    });

    // Top accent
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w, h: 0.06, fill: { color: C.navy },
    });

    // Number circle
    slide.addShape(pres.shapes.OVAL, {
      x: x + 0.3, y: y + 0.35, w: 0.5, h: 0.5,
      fill: { color: C.navy },
    });
    slide.addText(String(i + 1), {
      x: x + 0.3, y: y + 0.35, w: 0.5, h: 0.5,
      fontSize: 16, fontFace: FONT, color: C.white, bold: true,
      align: "center", valign: "middle", margin: 0,
    });

    slide.addText(t.name, {
      x: x + 1.0, y: y + 0.35, w: w - 1.3, h: 0.5,
      fontSize: 16, fontFace: FONT, color: C.navy, bold: true, margin: 0, valign: "middle",
    });

    slide.addText(t.desc, {
      x: x + 0.3, y: y + 1.05, w: w - 0.6, h: 1.2,
      fontSize: 12, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.5,
    });
  });

  footer(slide, 8);
})();

// ============================================================
// SLIDE 9: Section — 研究设计
// ============================================================
sectionSlide("研究设计与变量测度", "模型构建 · 指标测度 · 数据来源", 9);

// ============================================================
// SLIDE 10: 研究设计
// ============================================================
(() => {
  const slide = contentSlide("研究设计", "Research Design: Model, Variables & Data");

  // Data bar
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.3, w: 11.9, h: 0.65,
    fill: { color: C.iceBlue },
  });
  slide.addText([
    { text: "数据：", options: { bold: true, color: C.navy } },
    { text: "2010-2023年中国30个省份面板数据（不含西藏及港澳台），来源：中国统计年鉴、中国劳动统计年鉴、中国科技统计年鉴、CNRDS数据库", options: { color: C.text } },
  ], {
    x: 0.9, y: 1.33, w: 11.5, h: 0.58,
    fontSize: 11.5, fontFace: FONT, margin: 0, valign: "middle",
  });

  // 4 method cards
  const methods = [
    {
      title: "熵值法",
      desc: "客观赋权法，基于数据离散程度确定权重，避免主观偏差。分别测度AI发展水平指数和就业质量综合指数及各维度分指数。",
    },
    {
      title: "双向固定效应模型",
      desc: "基准模型：EQᵢₜ = α + β·AIᵢₜ + γ·Xᵢₜ + μᵢ + λₜ + εᵢₜ\n控制省份个体效应与时间效应，缓解遗漏变量偏误。",
    },
    {
      title: "中介效应模型",
      desc: "逐步回归法检验劳动生产率和人力资本积累两条中介路径。辅以Bootstrap方法增强检验效力。",
    },
    {
      title: "分组回归 + 工具变量",
      desc: "按东中西区域、高/传统技术行业、高/中/低技能分组检验异质性。以互联网普及率历史值为工具变量处理内生性。",
    },
  ];

  methods.forEach((m, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.7 + col * 6.15;
    const y = 2.25 + row * 2.4;
    const w = 5.8;
    const h = 2.15;

    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w, h,
      fill: { color: C.white },
      line: { color: C.paleBlue, width: 1 },
      shadow: shadow(),
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w, h: 0.06, fill: { color: C.blue },
    });

    slide.addText(m.title, {
      x: x + 0.3, y: y + 0.2, w: w - 0.6, h: 0.35,
      fontSize: 16, fontFace: FONT, color: C.navy, bold: true, margin: 0,
    });
    slide.addText(m.desc, {
      x: x + 0.3, y: y + 0.65, w: w - 0.6, h: 1.3,
      fontSize: 12, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.45,
    });
  });

  // Robustness note
  slide.addText("稳健性策略：工具变量法 (IV-2SLS)  ·  滞后变量处理  ·  缩尾处理 (1%/99%)  ·  替换被解释变量 (PCA)", {
    x: 0.7, y: 7.03, w: 11.9, h: 0.3,
    fontSize: 10.5, fontFace: FONT, color: C.textGray, margin: 0,
  });

  footer(slide, 10);
})();

// ============================================================
// SLIDE 11: 变量测度
// ============================================================
(() => {
  const slide = contentSlide("AI发展水平与就业质量测度", "Measurement of Key Variables");

  // Left: AI
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.35, w: 5.8, h: 5.0,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.35, w: 5.8, h: 0.06, fill: { color: C.navy },
  });

  slide.addText("AI发展水平测度体系", {
    x: 1.0, y: 1.55, w: 5.3, h: 0.4,
    fontSize: 17, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  const aiIndicators = [
    ["AI企业数量", "各省人工智能相关企业注册数量"],
    ["AI专利授权量", "人工智能领域发明专利授权数"],
    ["信息化从业人数", "信息传输、软件业从业人员规模"],
    ["互联网普及率", "各省互联网宽带接入用户比例"],
    ["软件业务收入", "软件和信息技术服务业收入"],
  ];

  aiIndicators.forEach((ind, i) => {
    const y = 2.15 + i * 0.78;
    slide.addShape(pres.shapes.OVAL, {
      x: 1.1, y: y + 0.08, w: 0.36, h: 0.36,
      fill: { color: C.navy },
    });
    slide.addText(String(i + 1), {
      x: 1.1, y: y + 0.08, w: 0.36, h: 0.36,
      fontSize: 12, fontFace: FONT, color: C.white, bold: true,
      align: "center", valign: "middle", margin: 0,
    });

    slide.addText(ind[0], {
      x: 1.7, y: y, w: 1.8, h: 0.28,
      fontSize: 13, fontFace: FONT, color: C.text, bold: true, margin: 0, valign: "middle",
    });
    slide.addText(ind[1], {
      x: 3.5, y: y, w: 2.8, h: 0.28,
      fontSize: 10.5, fontFace: FONT, color: C.textGray, margin: 0, valign: "middle",
    });
  });

  slide.addText("↓ 熵值法客观赋权 → AI发展水平综合指数", {
    x: 1.0, y: 5.85, w: 5.3, h: 0.3,
    fontSize: 11, fontFace: FONT, color: C.lightBlue, italic: true, margin: 0,
  });

  // Right: Employment Quality
  const rx = 6.8;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: 1.35, w: 5.8, h: 5.0,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: 1.35, w: 5.8, h: 0.06, fill: { color: C.navy },
  });

  slide.addText("就业质量综合评价体系", {
    x: rx + 0.3, y: 1.55, w: 5.3, h: 0.4,
    fontSize: 17, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  const eqDims = [
    { name: "就业环境", items: "城镇失业率 / 制造业从业占比 / 工作事故率" },
    { name: "就业能力", items: "人均受教育年限 / 职业培训 / 专业技术人员占比" },
    { name: "劳动报酬", items: "制造业平均工资 / 工资增长率 / 行业收入差距" },
    { name: "社会保障", items: "养老保险 / 医疗保险 / 工伤保险覆盖率" },
  ];

  eqDims.forEach((dim, i) => {
    const y = 2.15 + i * 1.1;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: rx + 0.3, y, w: 0.07, h: 0.7, fill: { color: C.lightBlue },
    });
    slide.addText(dim.name, {
      x: rx + 0.6, y: y - 0.02, w: 4.8, h: 0.3,
      fontSize: 15, fontFace: FONT, color: C.navy, bold: true, margin: 0,
    });
    slide.addText(dim.items, {
      x: rx + 0.6, y: y + 0.32, w: 4.8, h: 0.25,
      fontSize: 10.5, fontFace: FONT, color: C.textGray, margin: 0,
    });
  });

  slide.addText("↓ 熵值法客观赋权 → 就业质量综合指数 + 四维分指数", {
    x: rx + 0.3, y: 5.85, w: 5.3, h: 0.3,
    fontSize: 11, fontFace: FONT, color: C.lightBlue, italic: true, margin: 0,
  });

  footer(slide, 11);
})();

// ============================================================
// SLIDE 12: Section — 实证结果
// ============================================================
sectionSlide("实证结果与分析", "基准回归 · 稳健性检验 · 异质性分析", 12);

// ============================================================
// SLIDE 13: 基准回归
// ============================================================
(() => {
  const slide = contentSlide("基准回归结果", "Baseline Regression: AI对就业质量各维度的影响");

  // Key finding
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.35, w: 11.9, h: 0.7,
    fill: { color: C.navy },
  });
  slide.addText([
    { text: "核心发现：", options: { bold: true, color: C.gold } },
    { text: "AI发展水平每提高1个百分点，制造业就业质量综合指数显著提升0.163个百分点（p < 0.01）", options: { color: C.white } },
  ], {
    x: 0.9, y: 1.38, w: 11.5, h: 0.6,
    fontSize: 15, fontFace: FONT, margin: 0, valign: "middle",
  });

  // Table
  const tableHeader = [
    { text: "变量", options: { bold: true, color: C.white, fill: { color: C.tableHead }, fontSize: 10.5, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "综合指数", options: { bold: true, color: C.white, fill: { color: C.tableHead }, fontSize: 10.5, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "就业环境", options: { bold: true, color: C.white, fill: { color: C.tableHead }, fontSize: 10.5, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "就业能力", options: { bold: true, color: C.white, fill: { color: C.tableHead }, fontSize: 10.5, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "劳动报酬", options: { bold: true, color: C.white, fill: { color: C.tableHead }, fontSize: 10.5, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "社会保障", options: { bold: true, color: C.white, fill: { color: C.tableHead }, fontSize: 10.5, fontFace: FONT, align: "center", valign: "middle" } },
  ];

  const makeRow = (label, values, highlight) =>
    values.map((v, i) => ({
      text: i === 0 ? label : v,
      options: {
        fontSize: 10.5, fontFace: FONT, color: C.text, align: i === 0 ? "left" : "center",
        valign: "middle", bold: highlight || false,
        fill: { color: highlight ? "EBF5FB" : (i === 0 ? C.iceBlue : C.white) },
      },
    }));

  const tableData = [
    tableHeader,
    makeRow("AI发展水平", ["0.163***", "0.198***", "0.145***", "0.152***", "0.127**"], false),
    makeRow("", ["(0.042)", "(0.051)", "(0.038)", "(0.045)", "(0.055)"], false),
    makeRow("控制变量", ["是", "是", "是", "是", "是"], false),
    makeRow("省份固定效应", ["是", "是", "是", "是", "是"], false),
    makeRow("年份固定效应", ["是", "是", "是", "是", "是"], false),
    makeRow("样本量", ["420", "420", "420", "420", "420"], false),
    makeRow("R²", ["0.684", "0.632", "0.597", "0.645", "0.558"], false),
  ];

  slide.addTable(tableData, {
    x: 0.7, y: 2.3, w: 11.9,
    colW: [2.2, 1.94, 1.94, 1.94, 1.94, 1.94],
    rowH: [0.38, 0.32, 0.28, 0.28, 0.28, 0.28, 0.28],
    border: { pt: 0.5, color: C.paleBlue },
    margin: [2, 6, 2, 6],
  });

  // Dimension highlights
  slide.addText("结构性差异：就业环境影响最明显 (0.198) > 劳动报酬 (0.152) > 就业能力 (0.145) > 社会保障 (0.127)", {
    x: 0.7, y: 5.05, w: 11.9, h: 0.3,
    fontSize: 11, fontFace: FONT, color: C.text, margin: 0,
  });

  slide.addText("注：*** p<0.01, ** p<0.05, * p<0.1；括号内为省份聚类稳健标准误。控制变量：经济发展水平、城镇化率、外商直接投资、政府干预度、基础设施水平。", {
    x: 0.7, y: 5.4, w: 11.9, h: 0.25,
    fontSize: 9, fontFace: FONT, color: C.textGray, margin: 0,
  });

  footer(slide, 13);
})();

// ============================================================
// SLIDE 14: 稳健性检验
// ============================================================
(() => {
  const slide = contentSlide("稳健性检验", "Robustness Checks — 四重验证");

  const checks = [
    {
      title: "工具变量法 (IV-2SLS)",
      items: "工具变量：1998年各省互联网普及率 × 全国AI专利数量年度增长\n满足相关性与外生性；Kleibergen-Paap F > 10\n结果：AI系数方向与显著性一致",
    },
    {
      title: "滞后变量处理",
      items: "核心解释变量（AI发展水平）滞后一期\n缓解逆向因果导致的内生性偏误\n结果：滞后项系数 0.148***",
    },
    {
      title: "缩尾处理 (Winsorize)",
      items: "所有连续变量在1%和99%分位缩尾\n排除极端值对回归结果的干扰\n结果：AI系数 0.157***",
    },
    {
      title: "替换被解释变量",
      items: "使用主成分分析法(PCA)替代熵值法重新测算就业质量\n改变权重构造方式以检验测度敏感性\n结果：AI系数依然显著为正",
    },
  ];

  checks.forEach((c, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.7 + col * 6.15;
    const y = 1.4 + row * 2.85;
    const w = 5.8;
    const h = 2.55;

    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w, h,
      fill: { color: C.white },
      line: { color: C.paleBlue, width: 1.2 },
      shadow: shadow(),
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w, h: 0.06, fill: { color: C.navy },
    });

    slide.addText(c.title, {
      x: x + 0.3, y: y + 0.2, w: w - 0.6, h: 0.35,
      fontSize: 15, fontFace: FONT, color: C.navy, bold: true, margin: 0,
    });
    slide.addText(c.items, {
      x: x + 0.3, y: y + 0.65, w: w - 0.6, h: 1.7,
      fontSize: 12, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.5,
    });
  });

  // Bottom conclusion
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 6.8, w: 11.9, h: 0.5,
    fill: { color: C.navy },
  });
  slide.addText("结论：基准回归结果经四重稳健性检验后依然稳健成立，AI对制造业就业质量的正向促进效应具有统计可靠性。", {
    x: 0.9, y: 6.82, w: 11.5, h: 0.46,
    fontSize: 12, fontFace: FONT, color: C.white, margin: 0, valign: "middle",
  });

  footer(slide, 14);
})();

// ============================================================
// SLIDE 15: 区域+行业异质性
// ============================================================
(() => {
  const slide = contentSlide("异质性分析：区域与行业", "Heterogeneity Analysis: Region & Industry");

  // Regional (left half)
  slide.addText("区域异质性", {
    x: 0.7, y: 1.35, w: 5.8, h: 0.4,
    fontSize: 18, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  const regions = [
    { name: "东部地区", val: "0.082*", note: "影响较弱", color: "95A5A6" },
    { name: "中部地区", val: "0.156**", note: "影响中等", color: "5DADE2" },
    { name: "西部地区", val: "0.241***", note: "影响最强", color: C.navy },
  ];

  regions.forEach((r, i) => {
    const x = 0.7 + i * 2.0;
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.95, w: 1.75, h: 2.0,
      fill: { color: C.white },
      line: { color: r.color, width: 2 },
      shadow: shadow(),
    });
    slide.addText(r.val, {
      x, y: 2.05, w: 1.75, h: 0.65,
      fontSize: 19, fontFace: FONT, color: r.color, bold: true,
      align: "center", valign: "middle", margin: 0,
    });
    slide.addText(r.name, {
      x, y: 2.75, w: 1.75, h: 0.3,
      fontSize: 11, fontFace: FONT, color: C.text, align: "center", margin: 0,
    });
    slide.addText(r.note, {
      x, y: 3.1, w: 1.75, h: 0.25,
      fontSize: 10, fontFace: FONT, color: r.color, align: "center", italic: true, margin: 0,
    });
  });

  slide.addText("\"西高东低\"格局：西部地区AI发展基数低、边际效应大；东部产业结构已较高端，AI边际改善空间有限。", {
    x: 0.7, y: 4.2, w: 5.8, h: 0.7,
    fontSize: 11, fontFace: FONT, color: C.textGray, margin: 0, lineSpacingMultiple: 1.3,
  });

  // Industry (right half)
  slide.addText("行业异质性", {
    x: 6.8, y: 1.35, w: 5.8, h: 0.4,
    fontSize: 18, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  const industries = [
    {
      name: "高技术制造业",
      val: "0.218***",
      items: "计算机/通信/电子设备、医药制造、航空航天等",
      color: C.navy,
    },
    {
      name: "传统制造业",
      val: "0.067",
      items: "纺织/服装、金属制品、食品加工等",
      color: "95A5A6",
    },
  ];

  industries.forEach((ind, i) => {
    const y = 1.95 + i * 1.65;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 6.8, y, w: 5.8, h: 1.35,
      fill: { color: C.white },
      line: { color: ind.color, width: 1.5 },
      shadow: shadow(),
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 6.8, y, w: 0.07, h: 1.35, fill: { color: ind.color },
    });

    slide.addText(ind.name, {
      x: 7.1, y: y + 0.15, w: 3.2, h: 0.3,
      fontSize: 14, fontFace: FONT, color: C.text, bold: true, margin: 0,
    });
    slide.addText(ind.val, {
      x: 10.3, y: y + 0.15, w: 2, h: 0.3,
      fontSize: 16, fontFace: FONT, color: ind.color, bold: true, align: "right", margin: 0,
    });
    slide.addText(ind.items, {
      x: 7.1, y: y + 0.55, w: 5.2, h: 0.6,
      fontSize: 11, fontFace: FONT, color: C.textGray, margin: 0, lineSpacingMultiple: 1.3,
    });
  });

  slide.addText("行业分化：技术密集型行业更能吸收和转化AI的生产率增益，传统制造业缺乏技术承载能力。", {
    x: 6.8, y: 5.3, w: 5.8, h: 0.7,
    fontSize: 11, fontFace: FONT, color: C.textGray, margin: 0, lineSpacingMultiple: 1.3,
  });

  footer(slide, 15);
})();

// ============================================================
// SLIDE 16: 技能异质性
// ============================================================
(() => {
  const slide = contentSlide("异质性分析：技能群体", "Heterogeneity Analysis: Skill Groups");

  // Three skill group cards
  const skills = [
    { name: "高技能群体", val: "0.231***", change: "+23.1%", color: C.navy, highlight: true },
    { name: "中技能群体", val: "0.112**", change: "+11.2%", color: C.lightBlue, highlight: false },
    { name: "低技能群体", val: "0.043", change: "+4.3%\n（不显著）", color: "95A5A6", highlight: false },
  ];

  skills.forEach((s, i) => {
    const x = 0.7 + i * 4.1;

    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.4, w: 3.8, h: 2.6,
      fill: { color: C.white },
      line: { color: s.highlight ? C.navy : C.paleBlue, width: s.highlight ? 2.5 : 1.2 },
      shadow: s.highlight ? shadow() : undefined,
    });

    // Header accent for highlighted card
    if (s.highlight) {
      slide.addShape(pres.shapes.RECTANGLE, {
        x, y: 1.4, w: 3.8, h: 0.06, fill: { color: C.navy },
      });
    }

    slide.addText(s.name, {
      x: x + 0.3, y: 1.6, w: 3.2, h: 0.35,
      fontSize: 15, fontFace: FONT, color: C.text, bold: true, align: "center", margin: 0,
    });
    slide.addText(s.val, {
      x: x + 0.3, y: 2.05, w: 3.2, h: 0.7,
      fontSize: 26, fontFace: FONT, color: s.color, bold: true, align: "center", valign: "middle", margin: 0,
    });
    slide.addText(s.change, {
      x: x + 0.3, y: 2.8, w: 3.2, h: 0.5,
      fontSize: 12, fontFace: FONT, color: s.color, align: "center", margin: 0, lineSpacingMultiple: 1.3,
    });
  });

  // Analysis
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 4.35, w: 11.9, h: 2.8,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });

  slide.addText("分析与启示", {
    x: 1.0, y: 4.55, w: 11.3, h: 0.35,
    fontSize: 16, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  const analysisItems = [
    { label: "技能偏向效应显著", desc: "AI对就业质量的提升效应随技能水平递增，高技能群体受益约为低技能群体的5倍以上。" },
    { label: "就业极化风险加剧", desc: "AI可能拉大不同技能群体间的就业质量差距，低技能劳动者面临\"技术排斥\"和\"边缘化\"风险。" },
    { label: "政策干预必要", desc: "需加强中低技能群体技能培训与就业保障，避免技术进步带来的\"数字鸿沟\"进一步深化。" },
  ];

  analysisItems.forEach((item, i) => {
    const y = 5.0 + i * 0.65;
    slide.addText([
      { text: `▸ ${item.label}：`, options: { bold: true, color: C.navy, fontSize: 12, fontFace: FONT } },
      { text: item.desc, options: { color: C.text, fontSize: 12, fontFace: FONT } },
    ], {
      x: 1.0, y, w: 11.3, h: 0.55,
      margin: 0,
    });
  });

  footer(slide, 16);
})();

// ============================================================
// SLIDE 17: Section — 机制检验
// ============================================================
sectionSlide("机制检验：中介效应分析", "劳动生产率 · 人力资本积累 · 传导路径验证", 17);

// ============================================================
// SLIDE 18: 中介效应
// ============================================================
(() => {
  const slide = contentSlide("中介效应检验结果", "Mediating Effect: Two Transmission Paths Verified");

  // Path 1
  const leftX = 0.7;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: leftX, y: 1.4, w: 5.8, h: 4.5,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: leftX, y: 1.4, w: 5.8, h: 0.06, fill: { color: C.navy },
  });

  slide.addText("路径一：劳动生产率提升", {
    x: leftX + 0.3, y: 1.6, w: 5.2, h: 0.4,
    fontSize: 16, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  // Flow boxes
  const flowY = 2.3;
  const flowBoxH = 0.65;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: leftX + 0.3, y: flowY, w: 1.4, h: flowBoxH,
    fill: { color: C.navy },
  });
  slide.addText("AI技术应用", {
    x: leftX + 0.3, y: flowY, w: 1.4, h: flowBoxH,
    fontSize: 11, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
  });

  slide.addText("→", {
    x: leftX + 1.75, y: flowY, w: 0.35, h: flowBoxH,
    fontSize: 20, color: C.navy, align: "center", valign: "middle", margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: leftX + 2.1, y: flowY, w: 1.6, h: flowBoxH,
    fill: { color: C.lightBlue },
  });
  slide.addText("劳动生产率\n提高", {
    x: leftX + 2.1, y: flowY, w: 1.6, h: flowBoxH,
    fontSize: 11, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2,
  });

  slide.addText("→", {
    x: leftX + 3.75, y: flowY, w: 0.35, h: flowBoxH,
    fontSize: 20, color: C.navy, align: "center", valign: "middle", margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: leftX + 4.1, y: flowY, w: 1.5, h: flowBoxH,
    fill: { color: C.navy },
  });
  slide.addText("就业质量\n提升", {
    x: leftX + 4.1, y: flowY, w: 1.5, h: flowBoxH,
    fontSize: 11, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2,
  });

  slide.addText("AI → 自动化生产流程 → 单位劳动产出增加 → 企业利润改善 → 工资福利提升 → 就业质量提高", {
    x: leftX + 0.3, y: 3.25, w: 5.2, h: 0.6,
    fontSize: 11, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
  });

  // Stats box
  slide.addShape(pres.shapes.RECTANGLE, {
    x: leftX + 0.3, y: 4.1, w: 5.2, h: 0.8,
    fill: { color: C.white },
  });
  slide.addText([
    { text: "Sobel Z = 3.24***\n", options: { bold: true, color: C.navy, fontSize: 13 } },
    { text: "中介效应占比：31.7%", options: { bold: true, color: C.accent, fontSize: 14 } },
  ], {
    x: leftX + 0.5, y: 4.15, w: 5.0, h: 0.7,
    fontFace: FONT, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.3,
  });

  // Path 2
  const rx = 6.8;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: 1.4, w: 5.8, h: 4.5,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: 1.4, w: 5.8, h: 0.06, fill: { color: C.navy },
  });

  slide.addText("路径二：人力资本积累", {
    x: rx + 0.3, y: 1.6, w: 5.2, h: 0.4,
    fontSize: 16, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx + 0.3, y: flowY, w: 1.4, h: flowBoxH,
    fill: { color: C.navy },
  });
  slide.addText("AI技术应用", {
    x: rx + 0.3, y: flowY, w: 1.4, h: flowBoxH,
    fontSize: 11, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
  });

  slide.addText("→", {
    x: rx + 1.75, y: flowY, w: 0.35, h: flowBoxH,
    fontSize: 20, color: C.navy, align: "center", valign: "middle", margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx + 2.1, y: flowY, w: 1.6, h: flowBoxH,
    fill: { color: C.lightBlue },
  });
  slide.addText("人力资本\n积累", {
    x: rx + 2.1, y: flowY, w: 1.6, h: flowBoxH,
    fontSize: 11, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2,
  });

  slide.addText("→", {
    x: rx + 3.75, y: flowY, w: 0.35, h: flowBoxH,
    fontSize: 20, color: C.navy, align: "center", valign: "middle", margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx + 4.1, y: flowY, w: 1.5, h: flowBoxH,
    fill: { color: C.navy },
  });
  slide.addText("就业质量\n提升", {
    x: rx + 4.1, y: flowY, w: 1.5, h: flowBoxH,
    fontSize: 11, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2,
  });

  slide.addText("AI → 创造新岗位和技能需求 → 激励教育培训投资 → 人力资本水平提升 → 劳动者议价能力增强 → 就业质量提升", {
    x: rx + 0.3, y: 3.25, w: 5.2, h: 0.6,
    fontSize: 11, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx + 0.3, y: 4.1, w: 5.2, h: 0.8,
    fill: { color: C.white },
  });
  slide.addText([
    { text: "Sobel Z = 2.87***\n", options: { bold: true, color: C.navy, fontSize: 13 } },
    { text: "中介效应占比：24.5%", options: { bold: true, color: C.accent, fontSize: 14 } },
  ], {
    x: rx + 0.5, y: 4.15, w: 5.0, h: 0.7,
    fontFace: FONT, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.3,
  });

  // Summary bar
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 6.2, w: 11.9, h: 0.6,
    fill: { color: C.navy },
  });
  slide.addText("两条路径均通过显著性检验。劳动生产率传导效应（31.7%）强于人力资本积累（24.5%），二者共同构成AI影响就业质量的核心传导机制。", {
    x: 0.9, y: 6.22, w: 11.5, h: 0.55,
    fontSize: 12, fontFace: FONT, color: C.white, margin: 0, valign: "middle",
  });

  footer(slide, 18);
})();

// ============================================================
// SLIDE 19: Section — 结论与建议
// ============================================================
sectionSlide("研究结论与政策建议", "核心发现 · 政策启示 · 研究展望", 19);

// ============================================================
// SLIDE 20: 核心结论
// ============================================================
(() => {
  const slide = contentSlide("核心研究结论", "Key Findings — 六项主要发现");

  const findings = [
    { num: "01", title: "AI显著提升制造业就业质量", desc: "AI每提高1个百分点，就业质量综合指数提升0.163，通过多重稳健性检验。" },
    { num: "02", title: "结构性差异：重环境、稳保障", desc: "就业环境影响最明显(0.198)，劳动报酬(0.152)和就业能力(0.145)次之，社会保障改善稳定(0.127)。" },
    { num: "03", title: "\"西高东低\"的区域异质性", desc: "西部效应最强(0.241)，中部次之(0.156)，东部最弱(0.082)。AI边际效应在技术基础薄弱地区更大。" },
    { num: "04", title: "技能偏向与就业极化风险", desc: "高技能(0.231) > 中技能(0.112) > 低技能(0.043)。AI可能扩大群体间就业质量差距。" },
    { num: "05", title: "双重中介传导路径", desc: "劳动生产率(31.7%)和人力资本积累(24.5%)是两条关键传导路径，前者效应更强。" },
    { num: "06", title: "行业分化：高技术 vs 传统", desc: "高技术制造业显著提升(0.218)，传统制造业不显著。技术密集度决定AI吸收转化能力。" },
  ];

  findings.forEach((f, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const x = 0.55 + col * 4.15;
    const y = 1.35 + row * 2.95;
    const w = 3.9;
    const h = 2.65;

    slide.addShape(pres.shapes.RECTANGLE, {
      x, y, w, h,
      fill: { color: C.white },
      line: { color: C.paleBlue, width: 1 },
      shadow: shadow(),
    });

    // Number
    slide.addShape(pres.shapes.OVAL, {
      x: x + 0.2, y: y + 0.2, w: 0.45, h: 0.45,
      fill: { color: C.navy },
    });
    slide.addText(f.num, {
      x: x + 0.2, y: y + 0.2, w: 0.45, h: 0.45,
      fontSize: 14, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
    });

    slide.addText(f.title, {
      x: x + 0.85, y: y + 0.25, w: w - 1.1, h: 0.35,
      fontSize: 13, fontFace: FONT, color: C.navy, bold: true, margin: 0, valign: "middle",
    });

    slide.addText(f.desc, {
      x: x + 0.2, y: y + 0.8, w: w - 0.4, h: 1.7,
      fontSize: 11.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
    });
  });

  footer(slide, 20);
})();

// ============================================================
// SLIDE 21: 政策建议
// ============================================================
(() => {
  const slide = contentSlide("政策建议", "Policy Implications — 五大政策着力点");

  const policies = [
    {
      num: "01",
      title: "区域差异化AI发展策略",
      desc: "西部充分释放AI边际红利，东部聚焦高端化应用。建立跨区域技术转移和产业协作机制，避免\"一刀切\"政策。",
    },
    {
      num: "02",
      title: "分行业分技能的精准干预",
      desc: "高技术制造业深化\"AI+制造\"融合；传统制造业侧重技术帮扶和员工转岗培训。低技能群体建立专项技能提升计划。",
    },
    {
      num: "03",
      title: "完善收入分配与社会保障体系",
      desc: "确保AI生产率红利惠及全体劳动者。扩大失业保险覆盖面，建立灵活就业人员社会保障衔接机制，兜住民生底线。",
    },
    {
      num: "04",
      title: "健全终身职业技能培训体系",
      desc: "强化人力资本积累传导路径。鼓励校企合作、产教融合，构建AI时代\"培训—就业—再培训\"良性循环机制。",
    },
    {
      num: "05",
      title: "关注弱势群体，防止数字鸿沟",
      desc: "建立AI就业影响监测预警系统。对受冲击较大的传统制造业集中区域和低技能群体实施专项就业援助与转岗安置。",
    },
  ];

  policies.forEach((p, i) => {
    const y = 1.35 + i * 1.18;

    // Number circle
    slide.addShape(pres.shapes.OVAL, {
      x: 0.7, y: y + 0.12, w: 0.42, h: 0.42,
      fill: { color: C.navy },
    });
    slide.addText(p.num, {
      x: 0.7, y: y + 0.12, w: 0.42, h: 0.42,
      fontSize: 13, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
    });

    // Vertical connector
    if (i < policies.length - 1) {
      slide.addShape(pres.shapes.RECTANGLE, {
        x: 0.9, y: y + 0.55, w: 0.025, h: 0.72,
        fill: { color: C.paleBlue },
      });
    }

    slide.addText(p.title, {
      x: 1.4, y: y + 0.05, w: 11.2, h: 0.33,
      fontSize: 15, fontFace: FONT, color: C.navy, bold: true, margin: 0, valign: "middle",
    });
    slide.addText(p.desc, {
      x: 1.4, y: y + 0.42, w: 11.2, h: 0.5,
      fontSize: 11.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.3, valign: "middle",
    });
  });

  footer(slide, 21);
})();

// ============================================================
// SLIDE 22: 研究创新与不足
// ============================================================
(() => {
  const slide = contentSlide("研究创新与不足", "Contributions & Limitations");

  // Contributions
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.35, w: 5.8, h: 5.6,
    fill: { color: C.iceBlue }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.35, w: 5.8, h: 0.06, fill: { color: C.navy },
  });

  slide.addText("研究创新与贡献", {
    x: 1.0, y: 1.55, w: 5.3, h: 0.4,
    fontSize: 17, fontFace: FONT, color: C.navy, bold: true, margin: 0,
  });

  const contributions = [
    "构建\"就业环境—就业能力—劳动报酬—社会保障\"四维就业质量综合评价体系",
    "从区域、行业、技能三维度系统揭示AI对就业质量的异质性影响",
    "验证劳动生产率和人力资本积累两条中介传导路径，打开机制\"黑箱\"",
    "为SBTC和劳动力市场分割理论提供中国制造业实证证据",
  ];

  contributions.forEach((c, i) => {
    slide.addText([
      { text: `(${i + 1}) `, options: { bold: true, color: C.navy } },
      { text: c, options: { color: C.text } },
    ], {
      x: 1.0, y: 2.2 + i * 1.1, w: 5.3, h: 0.9,
      fontSize: 12.5, fontFace: FONT, margin: 0, lineSpacingMultiple: 1.35,
    });
  });

  // Limitations
  const rx = 6.8;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: 1.35, w: 5.8, h: 5.6,
    fill: { color: "FEF9E7" }, shadow: shadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: 1.35, w: 5.8, h: 0.06, fill: { color: C.gold },
  });

  slide.addText("研究不足与展望", {
    x: rx + 0.3, y: 1.55, w: 5.3, h: 0.4,
    fontSize: 17, fontFace: FONT, color: C.text, bold: true, margin: 0,
  });

  const limitations = [
    "省级面板数据可能掩盖城市和企业内部差异，未来可采用更微观层面数据",
    "就业质量指标体系可进一步丰富，纳入工作满意度、职业发展空间等主观维度",
    "中介机制仅验证两条路径，未来可探索技术创新模式、产业结构升级等更多渠道",
    "未充分讨论AI对不同性别、年龄等人口学群体的差异化影响",
  ];

  limitations.forEach((l, i) => {
    slide.addText([
      { text: `(${i + 1}) `, options: { bold: true, color: C.gold } },
      { text: l, options: { color: C.text } },
    ], {
      x: rx + 0.3, y: 2.2 + i * 1.1, w: 5.3, h: 0.9,
      fontSize: 12.5, fontFace: FONT, margin: 0, lineSpacingMultiple: 1.35,
    });
  });

  footer(slide, 22);
})();

// ============================================================
// SLIDE 23: 致谢
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.dark };

  // Decorative
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 13.3, h: 0.08, fill: { color: C.blue },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0.08, w: 13.3, h: 0.04, fill: { color: C.gold },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 7.38, w: 13.3, h: 0.04, fill: { color: C.gold },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 7.42, w: 13.3, h: 0.08, fill: { color: C.blue },
  });

  // Subtle circles
  slide.addShape(pres.shapes.OVAL, {
    x: 10, y: 1, w: 4, h: 4,
    fill: { color: C.navy, transparency: 50 },
  });
  slide.addShape(pres.shapes.OVAL, {
    x: -1.5, y: 3, w: 3, h: 3,
    fill: { color: C.navy, transparency: 60 },
  });

  slide.addText("致 谢", {
    x: 1, y: 1.5, w: 11.3, h: 1,
    fontSize: 44, fontFace: FONT, color: C.white, bold: true, align: "center", margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 5.5, y: 2.65, w: 2.3, h: 0.03, fill: { color: C.gold },
  });

  slide.addText([
    { text: "衷心感谢导师在学术研究与论文写作中的悉心指导", options: { breakLine: true } },
    { text: "感谢答辩委员会各位专家拨冗审阅并提出宝贵意见", options: { breakLine: true } },
    { text: "感谢同门、同学在学术讨论与日常生活中的无私帮助", options: { breakLine: true } },
    { text: "感谢家人多年来的理解、支持与陪伴", options: {} },
  ], {
    x: 2, y: 3.0, w: 9.3, h: 2.5,
    fontSize: 16, fontFace: FONT, color: C.paleBlue, align: "center",
    lineSpacingMultiple: 2.0, margin: 0,
  });

  slide.addText("敬请各位专家批评指正", {
    x: 2, y: 6.2, w: 9.3, h: 0.6,
    fontSize: 15, fontFace: FONT, color: C.gold, align: "center", margin: 0,
  });

  footer(slide, 23);
})();

// ============================================================
// Write
// ============================================================
pres.writeFile({ fileName: "d:/1master/VScode/输出/xy-ppt/答辩PPT_AI制造业就业质量_v2.pptx" })
  .then(() => console.log("v2 PPT生成完成"))
  .catch((err) => console.error("Error:", err));

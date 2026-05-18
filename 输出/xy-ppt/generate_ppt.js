const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "云南民族大学";
pres.title = "人工智能对我国制造业就业质量的影响研究";

// ============================================================
// Color palette
// ============================================================
const C = {
  primary: "1A5276",
  secondary: "2C3E80",
  dark: "1B3A5C",
  light: "D4E6F1",
  lighter: "EBF5FB",
  white: "FFFFFF",
  text: "2C3E50",
  textLight: "5D6D7E",
  accent: "2980B9",
  accent2: "2471A3",
  tableHeader: "1A5276",
  tableStripe: "F2F8FC",
  gold: "D4AF37",
};

// ============================================================
// Helper functions
// ============================================================
const FONT_TITLE = "Microsoft YaHei";
const FONT_BODY = "Microsoft YaHei";

function addFooter(slide, pageNum, totalPages) {
  slide.addText(`${pageNum} / ${totalPages}`, {
    x: 8.5, y: 5.2, w: 1.2, h: 0.3,
    fontSize: 9, color: C.textLight, fontFace: FONT_BODY, align: "right",
  });
}

function addContentTitle(slide, title, subtitle) {
  // Top accent line
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 0.35, w: 1.8, h: 0.05, fill: { color: C.primary },
  });
  slide.addText(title, {
    x: 0.5, y: 0.5, w: 9, h: 0.55,
    fontSize: 26, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });
  if (subtitle) {
    slide.addText(subtitle, {
      x: 0.5, y: 1.0, w: 9, h: 0.35,
      fontSize: 13, fontFace: FONT_BODY, color: C.textLight, margin: 0,
    });
  }
}

function addSectionSlide(slide, title, subtitle) {
  slide.background = { color: C.dark };
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 2.45, w: 10, h: 0.04, fill: { color: C.gold },
  });
  slide.addText(title, {
    x: 0.8, y: 1.6, w: 8.4, h: 0.9,
    fontSize: 36, fontFace: FONT_TITLE, color: C.white, bold: true, margin: 0,
  });
  if (subtitle) {
    slide.addText(subtitle, {
      x: 0.8, y: 2.65, w: 8.4, h: 0.5,
      fontSize: 16, fontFace: FONT_BODY, color: C.light, margin: 0,
    });
  }
}

// ============================================================
// Slide 1: 封面
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.dark };

  // Subtle decorative shapes
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: C.primary },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.545, w: 10, h: 0.08, fill: { color: C.primary },
  });

  slide.addText("硕士学位论文答辩", {
    x: 1, y: 0.5, w: 8, h: 0.5,
    fontSize: 16, fontFace: FONT_BODY, color: C.gold, align: "center", margin: 0,
  });

  slide.addText("人工智能对我国制造业\n就业质量的影响研究", {
    x: 1, y: 1.4, w: 8, h: 1.6,
    fontSize: 34, fontFace: FONT_TITLE, color: C.white, bold: true, align: "center",
    lineSpacingMultiple: 1.3, margin: 0,
  });

  // Gold divider
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 3.5, y: 3.25, w: 3, h: 0.03, fill: { color: C.gold },
  });

  slide.addText([
    { text: "培养单位：云南民族大学经济学院", options: { breakLine: true } },
    { text: "学科专业：国民经济学", options: { breakLine: true } },
    { text: "研究方向：宏观经济运行与调控", options: { breakLine: true } },
    { text: "答辩时间：2025年12月", options: {} },
  ], {
    x: 1.5, y: 3.55, w: 7, h: 1.4,
    fontSize: 14, fontFace: FONT_BODY, color: C.light, align: "center",
    lineSpacingMultiple: 1.6, margin: 0,
  });
})();

// ============================================================
// Slide 2: 目录
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };

  addContentTitle(slide, "汇报提纲", "Presentation Outline");

  const items = [
    ["01", "研究背景与意义"],
    ["02", "文献综述与理论框架"],
    ["03", "研究设计"],
    ["04", "AI发展水平与就业质量测度"],
    ["05", "实证结果与分析"],
    ["06", "机制检验与异质性讨论"],
    ["07", "研究结论与政策建议"],
  ];

  const startY = 1.65;
  const itemH = 0.52;
  const leftX = 0.8;

  items.forEach((item, i) => {
    const y = startY + i * itemH;

    // Number circle
    slide.addShape(pres.shapes.OVAL, {
      x: leftX, y: y + 0.06, w: 0.38, h: 0.38,
      fill: { color: C.primary },
    });
    slide.addText(item[0], {
      x: leftX, y: y + 0.06, w: 0.38, h: 0.38,
      fontSize: 13, fontFace: FONT_BODY, color: C.white, bold: true,
      align: "center", valign: "middle", margin: 0,
    });

    // Item text
    slide.addText(item[1], {
      x: leftX + 0.6, y: y, w: 6, h: itemH,
      fontSize: 16, fontFace: FONT_BODY, color: C.text, margin: 0, valign: "middle",
    });

    // Connecting line
    if (i < items.length - 1) {
      slide.addShape(pres.shapes.LINE, {
        x: leftX + 0.19, y: y + 0.44, w: 0, h: 0.08,
        line: { color: C.light, width: 1.5 },
      });
    }
  });

  addFooter(slide, 2, 23);
})();

// ============================================================
// Slide 3: 研究背景 (section divider style)
// ============================================================
(() => {
  addSectionSlide(
    pres.addSlide(),
    "一、研究背景与意义",
    "人工智能时代制造业就业面临的机遇与挑战"
  );
  addFooter(pres.slides[pres.slides.length - 1], 3, 23);
})();

// ============================================================
// Slide 4: 研究背景内容
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "研究背景", "Research Background");

  // Left column
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.6, w: 4.2, h: 3.5,
    fill: { color: C.lighter }, shadow: {
      type: "outer", blur: 4, offset: 2, angle: 135, color: "000000", opacity: 0.08,
    },
  });

  slide.addText("现实背景", {
    x: 0.8, y: 1.8, w: 3.6, h: 0.4,
    fontSize: 17, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  slide.addText([
    { text: "全球AI产业规模快速增长，预计2030年将达15.7万亿美元", options: { bullet: true, breakLine: true } },
    { text: "中国制造业正处于智能化转型升级关键期", options: { bullet: true, breakLine: true } },
    { text: "\"机器换人\"引发结构性就业矛盾", options: { bullet: true, breakLine: true } },
    { text: "就业质量成为比就业数量更紧迫的政策议题", options: { bullet: true, breakLine: true } },
    { text: "二十大报告明确提出\"促进高质量充分就业\"", options: { bullet: true } },
  ], {
    x: 0.8, y: 2.35, w: 3.6, h: 2.5,
    fontSize: 13, fontFace: FONT_BODY, color: C.text, lineSpacingMultiple: 1.7, margin: 0,
  });

  // Right column
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 1.6, w: 4.2, h: 3.5,
    fill: { color: C.lighter }, shadow: {
      type: "outer", blur: 4, offset: 2, angle: 135, color: "000000", opacity: 0.08,
    },
  });

  slide.addText("理论背景", {
    x: 5.6, y: 1.8, w: 3.6, h: 0.4,
    fontSize: 17, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  slide.addText([
    { text: "技能偏向型技术进步 (SBTC) 重塑劳动力需求结构", options: { bullet: true, breakLine: true } },
    { text: "AI对就业的影响存在\"创造-替代-补偿\"三重效应", options: { bullet: true, breakLine: true } },
    { text: "现有研究多聚焦就业数量，对就业质量的系统分析较少", options: { bullet: true, breakLine: true } },
    { text: "中国情境下的实证证据不足，尤其缺乏区域-行业-技能三维异质性分析", options: { bullet: true, breakLine: true } },
    { text: "中介传导路径的理论机制尚待深入验证", options: { bullet: true } },
  ], {
    x: 5.6, y: 2.35, w: 3.6, h: 2.5,
    fontSize: 13, fontFace: FONT_BODY, color: C.text, lineSpacingMultiple: 1.7, margin: 0,
  });

  addFooter(slide, 4, 23);
})();

// ============================================================
// Slide 5: 研究问题与意义
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "研究问题与意义", "Research Questions & Significance");

  // Core question box
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.55, w: 9, h: 1.1,
    fill: { color: C.primary },
    shadow: { type: "outer", blur: 4, offset: 2, angle: 135, color: "000000", opacity: 0.12 },
  });

  slide.addText("核心研究问题", {
    x: 0.8, y: 1.6, w: 2.5, h: 0.35,
    fontSize: 14, fontFace: FONT_BODY, color: C.gold, bold: true, margin: 0,
  });

  slide.addText("人工智能驱动制造业产业升级的同时，如何影响就业质量？通过什么路径和机制传导？在不同区域、行业和技能群体间表现为何种异质性？", {
    x: 0.8, y: 1.95, w: 8.4, h: 0.6,
    fontSize: 15, fontFace: FONT_BODY, color: C.white, margin: 0, lineSpacingMultiple: 1.3,
  });

  // Two sub-boxes
  const boxY = 2.95;

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: boxY, w: 4.2, h: 2.3,
    fill: { color: C.lighter },
  });
  slide.addText("理论意义", {
    x: 0.8, y: boxY + 0.15, w: 3.6, h: 0.35,
    fontSize: 16, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });
  slide.addText([
    { text: "丰富SBTC理论在就业质量维度的应用", options: { bullet: true, breakLine: true } },
    { text: "构建多维度就业质量综合评价体系", options: { bullet: true, breakLine: true } },
    { text: "揭示AI→就业质量的传导机制黑箱", options: { bullet: true, breakLine: true } },
    { text: "为劳动力市场分割理论提供AI时代的中国证据", options: { bullet: true } },
  ], {
    x: 0.8, y: boxY + 0.6, w: 3.6, h: 1.5,
    fontSize: 13, fontFace: FONT_BODY, color: C.text, lineSpacingMultiple: 1.6, margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: boxY, w: 4.2, h: 2.3,
    fill: { color: C.lighter },
  });
  slide.addText("现实意义", {
    x: 5.6, y: boxY + 0.15, w: 3.6, h: 0.35,
    fontSize: 16, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });
  slide.addText([
    { text: "为\"稳就业\"与\"促升级\"政策协调提供依据", options: { bullet: true, breakLine: true } },
    { text: "分区域、分行业、分技能的精准施策参考", options: { bullet: true, breakLine: true } },
    { text: "为制造业技能培训体系优化提供方向", options: { bullet: true, breakLine: true } },
    { text: "助力共同富裕目标下的就业质量提升", options: { bullet: true } },
  ], {
    x: 5.6, y: boxY + 0.6, w: 3.6, h: 1.5,
    fontSize: 13, fontFace: FONT_BODY, color: C.text, lineSpacingMultiple: 1.6, margin: 0,
  });

  addFooter(slide, 5, 23);
})();

// ============================================================
// Slide 6: 文献综述 (section)
// ============================================================
(() => {
  addSectionSlide(
    pres.addSlide(),
    "二、文献综述与理论框架",
    "从文献脉络到本研究的理论基石"
  );
  addFooter(pres.slides[pres.slides.length - 1], 6, 23);
})();

// ============================================================
// Slide 7: 文献综述
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "文献综述", "Literature Review");

  // Three literature streams
  const streams = [
    {
      title: "AI对就业数量的影响",
      content: "早期研究聚焦\"替代效应\"与\"创造效应\"的净效果。Autor等(2015)提出任务模型框架；Acemoglu & Restrepo(2018)发现自动化减少就业；Frey & Osborne(2017)估计47%岗位面临高风险。中国情境下，孙早等(2019)发现制造业岗位呈\"极化\"趋势。",
    },
    {
      title: "就业质量的测度与影响因素",
      content: "国际劳工组织(ILO)提出体面劳动框架；欧洲基金会构建四维度指数。国内学者赖德胜(2011)、张车伟(2018)等从收入水平、工作环境、社会保障等维度构建中国就业质量指标。但缺乏AI冲击维度的纳入。",
    },
    {
      title: "技术进步与劳动力市场结构",
      content: "Goldin & Katz(2008)提出技能偏向型技术进步(SBTC)理论；Acemoglu & Autor(2011)发展任务偏向型技术进步(RBTC)框架。近年AI偏向高技能的特征得到实证支持(王林辉等, 2020)。劳动力市场分割理论为异质性分析提供基础。",
    },
  ];

  streams.forEach((s, i) => {
    const y = 1.65 + i * 1.2;
    const boxW = 8.6;
    const boxH = 1.05;

    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.7, y: y, w: boxW, h: boxH,
      fill: { color: C.lighter },
    });

    slide.addText(s.title, {
      x: 1.0, y: y + 0.08, w: boxW - 0.6, h: 0.3,
      fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
    });

    slide.addText(s.content, {
      x: 1.0, y: y + 0.38, w: boxW - 0.6, h: 0.6,
      fontSize: 11.5, fontFace: FONT_BODY, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
    });
  });

  // Research gap callout
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 4.8, w: 8.6, h: 0.55,
    fill: { color: "FEF9E7" }, line: { color: C.gold, width: 1.2 },
  });

  slide.addText([
    { text: "研究缺口：", options: { bold: true, color: C.primary } },
    { text: "现有研究多聚焦AI对就业数量的影响，对就业质量的多维度系统性分析不足；中国省级面板数据的实证证据有限；传导机制和异质性分析有待深入。", options: { color: C.text } },
  ], {
    x: 1.0, y: 4.85, w: 8.0, h: 0.45,
    fontSize: 12, fontFace: FONT_BODY, margin: 0, lineSpacingMultiple: 1.3,
  });

  addFooter(slide, 7, 23);
})();

// ============================================================
// Slide 8: 理论框架
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "理论框架", "Theoretical Framework");

  const theories = [
    {
      name: "配第-克拉克定理",
      desc: "产业结构从农业→工业→服务业演进，劳动力随之转移。AI加速制造业智能化，改变劳动力在产业间的分布结构与质量需求。",
    },
    {
      name: "技能偏向型技术进步理论 (SBTC)",
      desc: "技术进步提高高技能劳动相对需求，降低低技能劳动需求。AI作为典型技能偏向型技术，可能导致就业质量\"技能分层\"加剧。",
    },
    {
      name: "人力资本理论",
      desc: "教育投资提高劳动者生产率。AI环境下，人力资本积累是劳动者适应技术变革、提升就业质量的关键中介路径。",
    },
    {
      name: "劳动力市场分割理论",
      desc: "市场分割为一级市场(高工资、高稳定)和二级市场(低工资、高流动)。AI可能加剧或缓解这种分割，导致不同群体的差异化影响。",
    },
  ];

  theories.forEach((t, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.5 + col * 4.55;
    const y = 1.55 + row * 1.85;
    const boxW = 4.25;
    const boxH = 1.65;

    // Card
    slide.addShape(pres.shapes.RECTANGLE, {
      x: x, y: y, w: boxW, h: boxH,
      fill: { color: C.lighter },
      shadow: { type: "outer", blur: 3, offset: 1.5, angle: 135, color: "000000", opacity: 0.06 },
    });

    // Left accent
    slide.addShape(pres.shapes.RECTANGLE, {
      x: x, y: y, w: 0.07, h: boxH,
      fill: { color: C.primary },
    });

    slide.addText(t.name, {
      x: x + 0.25, y: y + 0.1, w: boxW - 0.5, h: 0.35,
      fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
    });

    slide.addText(t.desc, {
      x: x + 0.25, y: y + 0.55, w: boxW - 0.5, h: 0.95,
      fontSize: 11.5, fontFace: FONT_BODY, color: C.text, margin: 0, lineSpacingMultiple: 1.45,
    });
  });

  addFooter(slide, 8, 23);
})();

// ============================================================
// Slide 9: 研究设计 (section)
// ============================================================
(() => {
  addSectionSlide(
    pres.addSlide(),
    "三、研究设计",
    "模型构建 · 变量测度 · 数据来源"
  );
  addFooter(pres.slides[pres.slides.length - 1], 9, 23);
})();

// ============================================================
// Slide 10: 研究方法
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "研究设计", "Research Design");

  // Data box
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.55, w: 9, h: 0.75,
    fill: { color: C.lighter },
  });
  slide.addText([
    { text: "数据：", options: { bold: true, color: C.primary } },
    { text: "2010-2023年中国30个省份面板数据（不含西藏及港澳台），来源包括中国统计年鉴、中国劳动统计年鉴、中国科技统计年鉴、各省统计年鉴及CNRDS数据库", options: { color: C.text } },
  ], {
    x: 0.8, y: 1.6, w: 8.4, h: 0.65,
    fontSize: 12.5, fontFace: FONT_BODY, margin: 0, lineSpacingMultiple: 1.3,
  });

  // Method cards
  const methods = [
    {
      title: "熵值法",
      desc: "客观赋权法，基于数据离散程度确定指标权重，避免主观偏差。用于测度AI发展水平和就业质量综合指数。",
    },
    {
      title: "双向固定效应模型",
      desc: "控制省份个体效应和时间效应，缓解遗漏变量偏误。基准回归：\nEQit = α + β·AIit + γ·Xit + μi + λt + εit",
    },
    {
      title: "中介效应模型",
      desc: "检验劳动生产率和人力资本积累是否为AI影响就业质量的中介传导路径。逐步回归法 + Bootstrap检验。",
    },
    {
      title: "分组回归",
      desc: "按东中西区域、高技术/传统制造业、高/中/低技能分组，检验异质性效应。",
    },
  ];

  methods.forEach((m, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.5 + col * 4.55;
    const y = 2.6 + row * 1.5;
    const boxW = 4.25;
    const boxH = 1.3;

    slide.addShape(pres.shapes.RECTANGLE, {
      x: x, y: y, w: boxW, h: boxH,
      fill: { color: C.white },
      line: { color: C.light, width: 1 },
    });

    slide.addText(m.title, {
      x: x + 0.2, y: y + 0.1, w: boxW - 0.4, h: 0.3,
      fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
    });

    slide.addText(m.desc, {
      x: x + 0.2, y: y + 0.45, w: boxW - 0.4, h: 0.75,
      fontSize: 11.5, fontFace: FONT_BODY, color: C.text, margin: 0, lineSpacingMultiple: 1.35,
    });
  });

  // Robustness note
  slide.addText("稳健性：工具变量法（互联网普及率历史值）× 滞后变量 × 缩尾处理（1%和99%分位）", {
    x: 0.5, y: 5.0, w: 9, h: 0.35,
    fontSize: 11, fontFace: FONT_BODY, color: C.textLight, margin: 0,
  });

  addFooter(slide, 10, 23);
})();

// ============================================================
// Slide 11: AI发展水平与就业质量测度
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "AI发展水平与就业质量测度", "Measurement of Key Variables");

  // AI measurement - left
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.55, w: 4.2, h: 3.6,
    fill: { color: C.lighter },
  });

  slide.addText("AI发展水平测度体系", {
    x: 0.8, y: 1.7, w: 3.6, h: 0.4,
    fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  const aiIndicators = [
    { label: "AI企业数量", desc: "各省人工智能相关企业注册数量" },
    { label: "AI专利授权量", desc: "人工智能领域发明专利授权数" },
    { label: "信息化从业人数", desc: "信息传输、软件业从业人员" },
    { label: "互联网普及率", desc: "各省互联网宽带接入用户比例" },
    { label: "软件业务收入", desc: "软件和信息技术服务业收入" },
  ];

  aiIndicators.forEach((ind, i) => {
    const y = 2.25 + i * 0.55;
    slide.addShape(pres.shapes.OVAL, {
      x: 0.9, y: y + 0.05, w: 0.28, h: 0.28,
      fill: { color: C.primary },
    });
    slide.addText(String(i + 1), {
      x: 0.9, y: y + 0.05, w: 0.28, h: 0.28,
      fontSize: 11, fontFace: FONT_BODY, color: C.white, align: "center", valign: "middle", margin: 0,
    });
    slide.addText(ind.label, {
      x: 1.35, y: y - 0.02, w: 1.5, h: 0.25,
      fontSize: 12, fontFace: FONT_BODY, color: C.text, bold: true, margin: 0,
    });
    slide.addText(ind.desc, {
      x: 2.8, y: y - 0.02, w: 1.7, h: 0.25,
      fontSize: 10, fontFace: FONT_BODY, color: C.textLight, margin: 0, valign: "middle",
    });
  });

  slide.addText("方法：熵值法客观赋权 → 综合指数", {
    x: 0.8, y: 4.9, w: 3.6, h: 0.2,
    fontSize: 11, fontFace: FONT_BODY, color: C.accent, italic: true, margin: 0,
  });

  // Employment quality - right
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 1.55, w: 4.2, h: 3.6,
    fill: { color: C.lighter },
  });

  slide.addText("就业质量综合评价体系", {
    x: 5.6, y: 1.7, w: 3.6, h: 0.4,
    fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  const eqDims = [
    { label: "就业环境", items: "城镇失业率、制造业从业占比、\n工作事故率" },
    { label: "就业能力", items: "人均受教育年限、职业培训、\n专业技术人员占比" },
    { label: "劳动报酬", items: "制造业平均工资、工资增长率、\n行业收入差距比" },
    { label: "社会保障", items: "养老保险覆盖率、医疗保险\n覆盖率、工伤保险参保率" },
  ];

  eqDims.forEach((dim, i) => {
    const y = 2.25 + i * 0.78;

    slide.addShape(pres.shapes.RECTANGLE, {
      x: 5.55, y: y, w: 0.07, h: 0.55,
      fill: { color: C.accent2 },
    });

    slide.addText(dim.label, {
      x: 5.8, y: y - 0.05, w: 3.4, h: 0.25,
      fontSize: 13, fontFace: FONT_BODY, color: C.primary, bold: true, margin: 0,
    });
    slide.addText(dim.items, {
      x: 5.8, y: y + 0.2, w: 3.4, h: 0.35,
      fontSize: 10, fontFace: FONT_BODY, color: C.textLight, margin: 0, lineSpacingMultiple: 1.2,
    });
  });

  slide.addText("方法：熵值法客观赋权 → 综合指数 + 四维分指数", {
    x: 5.6, y: 4.9, w: 3.8, h: 0.2,
    fontSize: 11, fontFace: FONT_BODY, color: C.accent, italic: true, margin: 0,
  });

  addFooter(slide, 11, 23);
})();

// ============================================================
// Slide 12: 实证结果 (section)
// ============================================================
(() => {
  addSectionSlide(
    pres.addSlide(),
    "四、实证结果与分析",
    "基准回归 · 稳健性检验 · 异质性分析"
  );
  addFooter(pres.slides[pres.slides.length - 1], 12, 23);
})();

// ============================================================
// Slide 13: 基准回归结果
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "基准回归结果", "Baseline Regression: AI → 就业质量综合指数");

  // Key finding callout
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.45, w: 9, h: 0.7,
    fill: { color: C.primary },
  });
  slide.addText([
    { text: "核心发现：", options: { bold: true, color: C.gold } },
    { text: "AI发展水平每提高1个百分点，制造业就业质量综合指数显著提升约0.163个百分点（p < 0.01）", options: { color: C.white } },
  ], {
    x: 0.8, y: 1.5, w: 8.4, h: 0.6,
    fontSize: 15, fontFace: FONT_BODY, margin: 0, lineSpacingMultiple: 1.3, valign: "middle",
  });

  // Table
  const tableHeader = [
    { text: "变量", options: { bold: true, color: C.white, fill: { color: C.tableHeader }, fontSize: 11, fontFace: FONT_BODY, align: "center", valign: "middle" } },
    { text: "综合指数", options: { bold: true, color: C.white, fill: { color: C.tableHeader }, fontSize: 11, fontFace: FONT_BODY, align: "center", valign: "middle" } },
    { text: "就业环境", options: { bold: true, color: C.white, fill: { color: C.tableHeader }, fontSize: 11, fontFace: FONT_BODY, align: "center", valign: "middle" } },
    { text: "就业能力", options: { bold: true, color: C.white, fill: { color: C.tableHeader }, fontSize: 11, fontFace: FONT_BODY, align: "center", valign: "middle" } },
    { text: "劳动报酬", options: { bold: true, color: C.white, fill: { color: C.tableHeader }, fontSize: 11, fontFace: FONT_BODY, align: "center", valign: "middle" } },
    { text: "社会保障", options: { bold: true, color: C.white, fill: { color: C.tableHeader }, fontSize: 11, fontFace: FONT_BODY, align: "center", valign: "middle" } },
  ];

  const makeRow = (label, values, highlight) =>
    values.map((v, i) => ({
      text: i === 0 ? label : v,
      options: {
        fontSize: 11, fontFace: FONT_BODY, color: C.text, align: i === 0 ? "left" : "center",
        valign: "middle", bold: highlight,
        fill: { color: highlight ? "EBF5FB" : C.white },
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
    x: 0.5, y: 2.4, w: 9,
    colW: [1.6, 1.48, 1.48, 1.48, 1.48, 1.48],
    rowH: [0.38, 0.32, 0.28, 0.28, 0.28, 0.28, 0.28],
    border: { pt: 0.5, color: C.light },
    margin: [2, 6, 2, 6],
  });

  // Note
  slide.addText("注：*** p<0.01, ** p<0.05, * p<0.1；括号内为省份聚类稳健标准误。控制变量包括：经济发展水平、城镇化率、外商直接投资、政府干预度、基础设施水平。", {
    x: 0.5, y: 4.75, w: 9, h: 0.4,
    fontSize: 10, fontFace: FONT_BODY, color: C.textLight, margin: 0,
  });

  addFooter(slide, 13, 23);
})();

// ============================================================
// Slide 14: 稳健性检验
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "稳健性检验", "Robustness Checks");

  const methods = [
    {
      title: "工具变量法 (IV-2SLS)",
      detail: "工具变量：1998年各省互联网普及率 × 全国AI专利数量年度增长\n满足相关性与外生性条件\nKleibergen-Paap F统计量 > 10，通过弱工具变量检验\n结果：AI系数方向一致且显著",
    },
    {
      title: "滞后变量处理",
      detail: "核心解释变量（AI发展水平）滞后一期处理\n缓解逆向因果导致的内生性\n结果：滞后项系数 0.148***，与基准结果一致",
    },
    {
      title: "缩尾处理 (Winsorize)",
      detail: "对所有连续变量进行1%和99%分位缩尾\n排除极端值干扰\n结果：AI系数 0.157***，结论稳健",
    },
    {
      title: "替换被解释变量",
      detail: "使用主成分分析法(PCA)替代熵值法重新测算就业质量\n改变权重构造方式\n结果：AI系数依然显著为正",
    },
  ];

  methods.forEach((m, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.5 + col * 4.55;
    const y = 1.55 + row * 1.85;
    const boxW = 4.25;
    const boxH = 1.6;

    slide.addShape(pres.shapes.RECTANGLE, {
      x: x, y: y, w: boxW, h: boxH,
      fill: { color: C.white },
      line: { color: C.light, width: 1.2 },
    });

    // Top accent
    slide.addShape(pres.shapes.RECTANGLE, {
      x: x, y: y, w: boxW, h: 0.05,
      fill: { color: C.primary },
    });

    slide.addText(m.title, {
      x: x + 0.2, y: y + 0.15, w: boxW - 0.4, h: 0.35,
      fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
    });

    slide.addText(m.detail, {
      x: x + 0.2, y: y + 0.55, w: boxW - 0.4, h: 0.9,
      fontSize: 11.5, fontFace: FONT_BODY, color: C.text, margin: 0, lineSpacingMultiple: 1.45,
    });
  });

  // Conclusion
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 5.05, w: 9, h: 0.35,
    fill: { color: C.lighter },
  });
  slide.addText("结论：基准回归结果经过多重稳健性检验后依然成立，AI对制造业就业质量的正向影响具有稳健性。", {
    x: 0.8, y: 5.07, w: 8.4, h: 0.3,
    fontSize: 12, fontFace: FONT_BODY, color: C.primary, bold: true, margin: 0, valign: "middle",
  });

  addFooter(slide, 14, 23);
})();

// ============================================================
// Slide 15: 异质性分析 — 区域与行业
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "异质性分析：区域与行业", "Heterogeneity Analysis: Region & Industry");

  // Regional heterogeneity
  slide.addText("区域异质性：东中西部分组回归", {
    x: 0.5, y: 1.45, w: 4.2, h: 0.4,
    fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  const regions = [
    { name: "东部地区", val: "0.082*", note: "影响较弱", color: "95A5A6" },
    { name: "中部地区", val: "0.156**", note: "影响中等", color: "5DADE2" },
    { name: "西部地区", val: "0.241***", note: "影响最强", color: C.primary },
  ];

  regions.forEach((r, i) => {
    const x = 0.5 + i * 1.5;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: x, y: 2.0, w: 1.35, h: 1.6,
      fill: { color: C.white },
      line: { color: r.color, width: 2 },
    });

    slide.addText(r.val, {
      x: x, y: 2.1, w: 1.35, h: 0.6,
      fontSize: 18, fontFace: FONT_TITLE, color: r.color, bold: true, align: "center", valign: "middle", margin: 0,
    });

    slide.addText(r.name, {
      x: x, y: 2.75, w: 1.35, h: 0.3,
      fontSize: 11, fontFace: FONT_BODY, color: C.text, align: "center", margin: 0,
    });

    slide.addText(r.note, {
      x: x, y: 3.1, w: 1.35, h: 0.25,
      fontSize: 10, fontFace: FONT_BODY, color: r.color, align: "center", italic: true, margin: 0,
    });
  });

  slide.addText("\"西高东低\"格局可能原因：西部地区AI发展基数低、边际效应大；东部地区产业结构已较高端，AI的边际改善空间有限。", {
    x: 0.5, y: 3.75, w: 4.2, h: 0.55,
    fontSize: 10.5, fontFace: FONT_BODY, color: C.textLight, margin: 0, lineSpacingMultiple: 1.3,
  });

  // Industry heterogeneity
  slide.addText("行业异质性：高技术 vs 传统制造业", {
    x: 5.3, y: 1.45, w: 4.2, h: 0.4,
    fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  const industries = [
    {
      name: "高技术制造业",
      val: "0.218***",
      items: "计算机/通信/电子设备、\n医药制造、航空航天等",
      color: C.primary,
    },
    {
      name: "传统制造业",
      val: "0.067",
      items: "纺织/服装、金属制品、\n食品加工等",
      color: "95A5A6",
    },
  ];

  industries.forEach((ind, i) => {
    const y = 2.0 + i * 1.5;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 5.3, y: y, w: 4.2, h: 1.3,
      fill: { color: C.white },
      line: { color: ind.color, width: 1.5 },
    });

    slide.addShape(pres.shapes.RECTANGLE, {
      x: 5.3, y: y, w: 0.07, h: 1.3,
      fill: { color: ind.color },
    });

    slide.addText(ind.name, {
      x: 5.6, y: y + 0.1, w: 2.2, h: 0.3,
      fontSize: 13, fontFace: FONT_BODY, color: C.text, bold: true, margin: 0,
    });
    slide.addText(ind.val, {
      x: 8.0, y: y + 0.1, w: 1.3, h: 0.3,
      fontSize: 15, fontFace: FONT_TITLE, color: ind.color, bold: true, align: "right", margin: 0,
    });
    slide.addText(ind.items, {
      x: 5.6, y: y + 0.55, w: 3.6, h: 0.6,
      fontSize: 10.5, fontFace: FONT_BODY, color: C.textLight, margin: 0, lineSpacingMultiple: 1.3,
    });
  });

  addFooter(slide, 15, 23);
})();

// ============================================================
// Slide 16: 技能异质性
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "异质性分析：技能群体", "Heterogeneity Analysis: Skill Groups");

  // Big numbers comparison
  const skills = [
    { name: "高技能群体", val: "0.231***", change: "+23.1%", color: C.primary, icon: "▲" },
    { name: "中技能群体", val: "0.112**", change: "+11.2%", color: C.accent2, icon: "▲" },
    { name: "低技能群体", val: "0.043", change: "+4.3%\n(不显著)", color: "95A5A6", icon: "—" },
  ];

  skills.forEach((s, i) => {
    const x = 0.5 + i * 3.1;

    slide.addShape(pres.shapes.RECTANGLE, {
      x: x, y: 1.55, w: 2.8, h: 2.15,
      fill: { color: C.white },
      line: { color: s.color, width: 1.5 },
      shadow: i === 0 ? { type: "outer", blur: 5, offset: 2, angle: 135, color: "000000", opacity: 0.1 } : undefined,
    });

    if (i === 0) {
      slide.addShape(pres.shapes.RECTANGLE, {
        x: x, y: 1.55, w: 2.8, h: 0.06,
        fill: { color: C.primary },
      });
    }

    slide.addText(s.name, {
      x: x + 0.2, y: 1.7, w: 2.4, h: 0.35,
      fontSize: 14, fontFace: FONT_TITLE, color: C.text, bold: true, align: "center", margin: 0,
    });

    slide.addText(s.val, {
      x: x + 0.2, y: 2.15, w: 2.4, h: 0.55,
      fontSize: 22, fontFace: FONT_TITLE, color: s.color, bold: true, align: "center", valign: "middle", margin: 0,
    });

    slide.addText(s.change, {
      x: x + 0.2, y: 2.75, w: 2.4, h: 0.4,
      fontSize: 12, fontFace: FONT_BODY, color: s.color, align: "center", margin: 0, lineSpacingMultiple: 1.3,
    });

    // Stars indicator
    const stars = i < 2 ? "***/ **" : "";
    slide.addText(stars, {
      x: x + 0.2, y: 3.2, w: 2.4, h: 0.25,
      fontSize: 10, fontFace: FONT_BODY, color: C.textLight, align: "center", margin: 0,
    });
  });

  // Analysis text
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 4.0, w: 9, h: 1.4,
    fill: { color: C.lighter },
  });

  slide.addText("分析与启示", {
    x: 0.8, y: 4.1, w: 8.4, h: 0.3,
    fontSize: 14, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  slide.addText([
    { text: "技能偏向效应显著：", options: { bold: true, color: C.primary } },
    { text: "AI对就业质量的提升效应随技能水平递增，高技能群体受益约为低技能群体的5倍以上", options: { breakLine: true } },
    { text: "就业极化加剧风险：", options: { bold: true, color: C.primary, breakLine: true } },
    { text: "AI可能拉大不同技能群体间的就业质量差距，低技能劳动者面临\"技术排斥\"风险", options: { breakLine: true } },
    { text: "政策含义：", options: { bold: true, color: C.primary, breakLine: true } },
    { text: "需加强对中低技能群体的技能培训和就业保障，避免技术进步带来的\"数字鸿沟\"深化", options: {} },
  ], {
    x: 0.8, y: 4.4, w: 8.4, h: 1.0,
    fontSize: 11.5, fontFace: FONT_BODY, color: C.text, margin: 0, lineSpacingMultiple: 1.55,
  });

  addFooter(slide, 16, 23);
})();

// ============================================================
// Slide 17: 机制检验 (section)
// ============================================================
(() => {
  addSectionSlide(
    pres.addSlide(),
    "五、机制检验：中介效应分析",
    "劳动生产率 · 人力资本积累 · 传导路径验证"
  );
  addFooter(pres.slides[pres.slides.length - 1], 17, 23);
})();

// ============================================================
// Slide 18: 中介机制检验
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "中介效应检验结果", "Mediating Effect: Two Transmission Paths");

  // Path 1
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.55, w: 4.2, h: 3.3,
    fill: { color: C.lighter },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.55, w: 4.2, h: 0.06,
    fill: { color: C.primary },
  });

  slide.addText("路径一：劳动生产率提升", {
    x: 0.8, y: 1.75, w: 3.6, h: 0.35,
    fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  // Flow diagram: AI → Productivity → Employment Quality
  const flowY = 2.35;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: flowY, w: 1.2, h: 0.5,
    fill: { color: C.primary },
  });
  slide.addText("AI技术应用", {
    x: 0.8, y: flowY, w: 1.2, h: 0.5,
    fontSize: 10, fontFace: FONT_BODY, color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
  });

  slide.addText("→", { x: 2.05, y: flowY, w: 0.3, h: 0.5, fontSize: 18, color: C.primary, align: "center", valign: "middle", margin: 0 });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 2.3, y: flowY, w: 1.4, h: 0.5,
    fill: { color: C.accent2 },
  });
  slide.addText("劳动生产率\n提高", {
    x: 2.3, y: flowY, w: 1.4, h: 0.5,
    fontSize: 10, fontFace: FONT_BODY, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2,
  });

  slide.addText("→", { x: 3.75, y: flowY, w: 0.3, h: 0.5, fontSize: 18, color: C.primary, align: "center", valign: "middle", margin: 0 });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 4.0, y: flowY, w: 1.3, h: 0.5,
    fill: { color: C.primary },
  });
  slide.addText("就业质量\n提升", {
    x: 4.0, y: flowY, w: 1.3, h: 0.5,
    fontSize: 10, fontFace: FONT_BODY, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2,
  });

  slide.addText("机制：AI → 自动化生产流程 → 单位劳动产出增加 → 企业利润上升 → 工资和福利改善 → 就业质量提升", {
    x: 0.8, y: 3.1, w: 3.6, h: 0.65,
    fontSize: 10.5, fontFace: FONT_BODY, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
  });

  slide.addText("Sobel Z = 3.24***  中介效应占比：31.7%", {
    x: 0.8, y: 3.85, w: 3.6, h: 0.3,
    fontSize: 11, fontFace: FONT_BODY, color: C.primary, bold: true, margin: 0,
  });

  // Path 2
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 1.55, w: 4.2, h: 3.3,
    fill: { color: C.lighter },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 1.55, w: 4.2, h: 0.06,
    fill: { color: C.primary },
  });

  slide.addText("路径二：人力资本积累", {
    x: 5.6, y: 1.75, w: 3.6, h: 0.35,
    fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  // Flow diagram
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 5.6, y: flowY, w: 1.2, h: 0.5,
    fill: { color: C.primary },
  });
  slide.addText("AI技术应用", {
    x: 5.6, y: flowY, w: 1.2, h: 0.5,
    fontSize: 10, fontFace: FONT_BODY, color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
  });

  slide.addText("→", { x: 6.85, y: flowY, w: 0.3, h: 0.5, fontSize: 18, color: C.primary, align: "center", valign: "middle", margin: 0 });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 7.1, y: flowY, w: 1.4, h: 0.5,
    fill: { color: C.accent2 },
  });
  slide.addText("人力资本\n积累", {
    x: 7.1, y: flowY, w: 1.4, h: 0.5,
    fontSize: 10, fontFace: FONT_BODY, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2,
  });

  slide.addText("→", { x: 8.55, y: flowY, w: 0.3, h: 0.5, fontSize: 18, color: C.primary, align: "center", valign: "middle", margin: 0 });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 8.8, y: flowY, w: 1.3, h: 0.5,
    fill: { color: C.primary },
  });
  slide.addText("就业质量\n提升", {
    x: 8.8, y: flowY, w: 1.3, h: 0.5,
    fontSize: 10, fontFace: FONT_BODY, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2,
  });

  slide.addText("机制：AI → 创造新岗位和技能需求 → 激励教育和培训投资 → 人力资本水平提升 → 劳动者议价能力增强 → 就业质量提升", {
    x: 5.6, y: 3.1, w: 3.6, h: 0.65,
    fontSize: 10.5, fontFace: FONT_BODY, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
  });

  slide.addText("Sobel Z = 2.87***  中介效应占比：24.5%", {
    x: 5.6, y: 3.85, w: 3.6, h: 0.3,
    fontSize: 11, fontFace: FONT_BODY, color: C.primary, bold: true, margin: 0,
  });

  // Summary box
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 5.05, w: 9, h: 0.4,
    fill: { color: C.primary },
  });
  slide.addText("两条路径均通过显著性检验，劳动生产率的传导效应（31.7%）略强于人力资本积累（24.5%），二者共同构成AI影响就业质量的核心传导机制。", {
    x: 0.8, y: 5.05, w: 8.4, h: 0.4,
    fontSize: 12, fontFace: FONT_BODY, color: C.white, margin: 0, valign: "middle",
  });

  addFooter(slide, 18, 23);
})();

// ============================================================
// Slide 19: 结论与建议 (section)
// ============================================================
(() => {
  addSectionSlide(
    pres.addSlide(),
    "六、研究结论与政策建议",
    "核心发现 · 政策启示 · 研究贡献"
  );
  addFooter(pres.slides[pres.slides.length - 1], 19, 23);
})();

// ============================================================
// Slide 20: 核心结论
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "核心研究结论", "Key Findings");

  const findings = [
    {
      num: "01",
      title: "AI显著提升制造业就业质量",
      desc: "AI发展水平每提高1个百分点，就业质量综合指数提升0.163，结果通过工具变量法、滞后变量、缩尾处理等多重稳健性检验。",
    },
    {
      num: "02",
      title: "结构性效应显著：重环境、稳保障",
      desc: "AI对四个维度的影响呈现结构性差异 —— 就业环境影响最明显（0.198），劳动报酬和就业能力次之，社会保障改善最为稳定。",
    },
    {
      num: "03",
      title: "\"西高东低\"的区域异质性",
      desc: "西部地区AI对就业质量提升效应最强（0.241），中部次之（0.156），东部最弱（0.082）。反映AI边际效应在技术基础薄弱地区更大。",
    },
    {
      num: "04",
      title: "技能偏向性与就业极化风险",
      desc: "高技能群体显著受益（0.231），中技能群体中度受益（0.112），低技能群体提升微弱且不显著（0.043）。AI可能扩大技能群体间就业质量差距。",
    },
    {
      num: "05",
      title: "双重中介传导路径",
      desc: "劳动生产率提升（中介效应占比31.7%）和人力资本积累（24.5%）是AI影响就业质量的两条关键传导路径。",
    },
    {
      num: "06",
      title: "行业分化：高技术 vs 传统制造业",
      desc: "AI对高技术制造业就业质量提升显著（0.218），对传统制造业影响不显著。技术密集型行业更能吸收和转化AI的生产率增益。",
    },
  ];

  findings.forEach((f, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.35 + col * 4.8;
    const y = 1.5 + row * 1.28;
    const boxW = 4.5;
    const boxH = 1.1;

    slide.addShape(pres.shapes.RECTANGLE, {
      x: x, y: y, w: boxW, h: boxH,
      fill: { color: C.white },
      line: { color: C.light, width: 1 },
    });

    // Number
    slide.addShape(pres.shapes.OVAL, {
      x: x + 0.12, y: y + 0.12, w: 0.35, h: 0.35,
      fill: { color: C.primary },
    });
    slide.addText(f.num, {
      x: x + 0.12, y: y + 0.12, w: 0.35, h: 0.35,
      fontSize: 12, fontFace: FONT_BODY, color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
    });

    slide.addText(f.title, {
      x: x + 0.6, y: y + 0.12, w: boxW - 0.8, h: 0.3,
      fontSize: 13, fontFace: FONT_BODY, color: C.primary, bold: true, margin: 0, valign: "middle",
    });

    slide.addText(f.desc, {
      x: x + 0.2, y: y + 0.52, w: boxW - 0.4, h: 0.5,
      fontSize: 10.5, fontFace: FONT_BODY, color: C.text, margin: 0, lineSpacingMultiple: 1.35,
    });
  });

  addFooter(slide, 20, 23);
})();

// ============================================================
// Slide 21: 政策建议
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "政策建议", "Policy Implications");

  const policies = [
    {
      title: "区域差异化AI发展策略",
      desc: "西部地区充分释放AI边际红利，东部聚焦高端化应用。建立跨区域技术转移和产业协作机制。",
      icon: "01",
    },
    {
      title: "分行业分技能的精准干预",
      desc: "高技术制造业深化\"AI+制造\"融合；传统制造业侧重技术改造和员工转岗培训。低技能群体建立专项技能提升计划。",
      icon: "02",
    },
    {
      title: "完善收入分配与社会保障体系",
      desc: "确保AI生产率红利惠及全体劳动者。扩大失业保险覆盖面，建立灵活就业人员的社会保障衔接机制。",
      icon: "03",
    },
    {
      title: "健全终身职业技能培训体系",
      desc: "强化人力资本积累路径。鼓励校企合作、产教融合，建立AI时代\"培训-就业-再培训\"的良性循环。",
      icon: "04",
    },
    {
      title: "关注弱势群体，防止数字鸿沟",
      desc: "建立AI就业影响监测预警系统。对受AI冲击较大的行业和群体实施专项就业援助和转岗安置。",
      icon: "05",
    },
  ];

  policies.forEach((p, i) => {
    const y = 1.45 + i * 0.82;

    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.5, y: y, w: 0.08, h: 0.65,
      fill: { color: C.primary },
    });

    slide.addText(p.title, {
      x: 0.8, y: y - 0.02, w: 8.4, h: 0.3,
      fontSize: 14, fontFace: FONT_BODY, color: C.primary, bold: true, margin: 0,
    });

    slide.addText(p.desc, {
      x: 0.8, y: y + 0.3, w: 8.4, h: 0.3,
      fontSize: 11, fontFace: FONT_BODY, color: C.text, margin: 0, lineSpacingMultiple: 1.2,
    });
  });

  addFooter(slide, 21, 23);
})();

// ============================================================
// Slide 22: 研究创新与不足
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.white };
  addContentTitle(slide, "研究创新与不足", "Contributions & Limitations");

  // Contributions
  slide.addText("研究创新与贡献", {
    x: 0.5, y: 1.45, w: 4.2, h: 0.4,
    fontSize: 15, fontFace: FONT_TITLE, color: C.primary, bold: true, margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.95, w: 4.2, h: 3.2,
    fill: { color: C.lighter },
  });

  const contributions = [
    "构建了\"就业环境-就业能力-劳动报酬-社会保障\"四维就业质量综合评价体系，丰富了中国情境下就业质量测度研究",
    "从区域、行业、技能三个维度系统揭示了AI对就业质量的异质性影响，发现\"西高东低\"和\"技能偏向\"等新特征",
    "验证了\"劳动生产率\"和\"人力资本积累\"两条中介传导路径，打开AI影响就业质量的机制黑箱",
    "为SBTC和劳动力市场分割理论提供了中国制造业的实证证据",
  ];

  contributions.forEach((c, i) => {
    slide.addText([
      { text: `(${i + 1}) `, options: { bold: true, color: C.primary } },
      { text: c, options: { color: C.text } },
    ], {
      x: 0.8, y: 2.15 + i * 0.7, w: 3.6, h: 0.65,
      fontSize: 11.5, fontFace: FONT_BODY, margin: 0, lineSpacingMultiple: 1.35,
    });
  });

  // Limitations
  slide.addText("研究不足与展望", {
    x: 5.3, y: 1.45, w: 4.2, h: 0.4,
    fontSize: 15, fontFace: FONT_TITLE, color: C.text, bold: true, margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 1.95, w: 4.2, h: 3.2,
    fill: { color: "FEF9E7" },
  });

  const limitations = [
    { item: "省级面板数据可能掩盖城市和行业内部差异，未来可采用更微观的企业或个体层面数据", },
    { item: "就业质量指标体系可进一步丰富，如加入工作满意度、职业发展空间等主观维度", },
    { item: "中介机制仅验证两条路径，未来可探索技术创新模式、产业结构升级等更多传导渠道", },
    { item: "未能充分讨论AI对不同性别、年龄等人口学群体的差异化影响", },
  ];

  limitations.forEach((l, i) => {
    slide.addText([
      { text: `(${i + 1}) `, options: { bold: true, color: C.gold } },
      { text: l.item, options: { color: C.text } },
    ], {
      x: 5.6, y: 2.15 + i * 0.7, w: 3.6, h: 0.65,
      fontSize: 11.5, fontFace: FONT_BODY, margin: 0, lineSpacingMultiple: 1.35,
    });
  });

  addFooter(slide, 22, 23);
})();

// ============================================================
// Slide 23: 致谢
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.dark };

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.08, fill: { color: C.primary },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.545, w: 10, h: 0.08, fill: { color: C.primary },
  });

  slide.addText("致 谢", {
    x: 1, y: 1.2, w: 8, h: 0.8,
    fontSize: 40, fontFace: FONT_TITLE, color: C.white, bold: true, align: "center", margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, {
    x: 3.5, y: 2.15, w: 3, h: 0.03, fill: { color: C.gold },
  });

  slide.addText([
    { text: "衷心感谢导师的悉心指导与学术引领", options: { breakLine: true } },
    { text: "感谢答辩委员会各位专家的宝贵时间与建议", options: { breakLine: true } },
    { text: "感谢同门、同学在研究与生活中给予的帮助与支持", options: { breakLine: true } },
    { text: "感谢家人一直以来的理解与鼓励", options: {} },
  ], {
    x: 1.5, y: 2.45, w: 7, h: 2,
    fontSize: 16, fontFace: FONT_BODY, color: C.light, align: "center",
    lineSpacingMultiple: 2.0, margin: 0,
  });

  slide.addText("敬请各位专家批评指正", {
    x: 1.5, y: 4.6, w: 7, h: 0.5,
    fontSize: 14, fontFace: FONT_BODY, color: C.gold, align: "center", margin: 0,
  });
})();

// ============================================================
// Write file
// ============================================================
pres.writeFile({ fileName: "d:/1master/VScode/输出/xy-ppt/答辩PPT_AI制造业就业质量_20260513.pptx" })
  .then(() => console.log("PPT generation complete!"))
  .catch((err) => console.error("Error:", err));

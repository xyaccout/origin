const pptxgen = require("pptxgenjs");
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.author = "云南民族大学 经济学院";
pres.title = "人工智能对我国制造业就业质量的影响研究";

const LOGO = "d:/1master/VScode/输出/xy-ppt/school_logo.png";
const TOTAL = 28;

// ============================================================
// Color palette
// ============================================================
const C = {
  // Swiss-style: ONE dominant blue family + ONE gold accent
  blue: "0A1F3D",
  blueDark: "060F1F",
  blueMid: "1A3F6E",
  blueLight: "4A7FB5",
  bluePale: "D0DFF0",
  blueIce: "EDF2F8",

  // Base
  white: "FFFFFF",
  offWhite: "F5F7FA",

  // Text
  text: "1A1D23",
  textGray: "6B7280",

  // Single accent — warm gold
  gold: "C4962E",
  goldLight: "F5ECD7",

  // Data highlight backgrounds
  highlight: "E8F0FE",
  highlightGold: "FEF9EE",
};

const FONT = "Microsoft YaHei";
const shadow = () => ({ type: "outer", blur: 4, offset: 2, angle: 135, color: "000000", opacity: 0.08 });

// ============================================================
// Helpers
// ============================================================
function footer(slide, n) {
  slide.addText(String(n), {
    x: 12.2, y: 7.1, w: 0.7, h: 0.25,
    fontSize: 9, fontFace: FONT, color: C.textGray, align: "right", margin: 0,
  });
}

function addLogo(slide) {
  slide.addImage({ path: LOGO, x: 0.3, y: 0.15, w: 1.5, h: 0.37 });
}

function sectionSlide(title, subtitle, num) {
  const slide = pres.addSlide();
  slide.background = { color: C.blueDark };

  // Single hairline gold accent at top
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.3, h: 0.03, fill: { color: C.gold } });

  addLogo(slide);

  // Big section number — data-hero style
  slide.addText(String(num).padStart(2, "0"), {
    x: 0.7, y: 1.2, w: 3, h: 2.0,
    fontSize: 72, fontFace: FONT, color: C.blueLight, bold: true, margin: 0, valign: "middle",
  });
  // Hairline divider
  slide.addShape(pres.shapes.RECTANGLE, { x: 4.0, y: 1.8, w: 0.03, h: 2.4, fill: { color: C.gold } });
  // Title — large
  slide.addText(title, {
    x: 4.5, y: 1.5, w: 8, h: 1.2,
    fontSize: 42, fontFace: FONT, color: C.white, bold: true, margin: 0,
  });
  // Subtitle
  slide.addText(subtitle, {
    x: 4.5, y: 2.8, w: 8, h: 0.5,
    fontSize: 16, fontFace: FONT, color: C.bluePale, margin: 0,
  });

  footer(slide, num);
  return slide;
}

function contentSlide(title, subtitle) {
  const slide = pres.addSlide();
  slide.background = { color: C.white };

  // Swiss-style: thin hairline + compact header
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.3, h: 0.03, fill: { color: C.blue } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0.03, w: 13.3, h: 0.72, fill: { color: C.blue } });

  // Logo
  slide.addImage({ path: LOGO, x: 0.4, y: 0.12, w: 1.3, h: 0.32 });

  // Title — bold, clean
  slide.addText(title, {
    x: 2.0, y: 0.08, w: 10.5, h: 0.43,
    fontSize: 24, fontFace: FONT, color: C.white, bold: true, margin: 0,
  });
  if (subtitle) {
    slide.addText(subtitle, {
      x: 2.0, y: 0.48, w: 10.5, h: 0.22,
      fontSize: 11, fontFace: FONT, color: C.bluePale, margin: 0,
    });
  }

  // Bottom hairline
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 7.47, w: 13.3, h: 0.03, fill: { color: C.blue } });

  return slide;
}

// ============================================================
// SLIDE 1: 封面
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.blueDark };

  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.3, h: 0.08, fill: { color: C.blue } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0.08, w: 13.3, h: 0.04, fill: { color: C.gold } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 7.38, w: 13.3, h: 0.04, fill: { color: C.gold } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 7.42, w: 13.3, h: 0.08, fill: { color: C.blue } });

  // Decorative circles
  slide.addShape(pres.shapes.OVAL, { x: 9.5, y: 0.5, w: 4.5, h: 4.5, fill: { color: C.blue, transparency: 50 } });
  slide.addShape(pres.shapes.OVAL, { x: -1.5, y: 3.5, w: 3.5, h: 3.5, fill: { color: C.blue, transparency: 60 } });

  // Logo
  slide.addImage({ path: LOGO, x: 0.8, y: 0.5, w: 1.8, h: 0.44 });

  slide.addText("硕士学位论文答辩", {
    x: 1.2, y: 1.2, w: 4, h: 0.45,
    fontSize: 14, fontFace: FONT, color: C.gold, margin: 0,
  });

  slide.addText("人工智能对我国制造业\n就业质量的影响研究", {
    x: 1.2, y: 2.0, w: 8.5, h: 2.2,
    fontSize: 38, fontFace: FONT, color: C.white, bold: true,
    lineSpacingMultiple: 1.3, margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, { x: 1.2, y: 4.4, w: 3.5, h: 0.03, fill: { color: C.gold } });

  slide.addText([
    { text: "培养单位：云南民族大学经济学院", options: { breakLine: true } },
    { text: "学科专业：国民经济学", options: { breakLine: true } },
    { text: "研究方向：宏观经济运行与调控", options: { breakLine: true } },
    { text: "2025年12月", options: {} },
  ], {
    x: 1.2, y: 4.7, w: 6, h: 2.0,
    fontSize: 14, fontFace: FONT, color: C.bluePale,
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
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.3, h: 0.06, fill: { color: C.blue } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 7.44, w: 13.3, h: 0.06, fill: { color: C.blue } });

  addLogo(slide);

  slide.addText("汇报提纲", {
    x: 0.7, y: 0.7, w: 4, h: 0.55,
    fontSize: 28, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText("CONTENTS", {
    x: 0.7, y: 1.15, w: 4, h: 0.25,
    fontSize: 12.5, fontFace: FONT, color: C.textGray, margin: 0,
  });

  const sections = [
    { num: "01", title: "选题背景与研究意义", desc: "现实挑战 / 政策导向 / 理论与现实意义" },
    { num: "02", title: "理论基础与研究假设", desc: "配第-克拉克定理 / SBTC / 人力资本 / 劳动力市场分割" },
    { num: "03", title: "研究设计与变量测度", desc: "面板模型 / 熵值法测度 / 2010-2023年30省数据" },
    { num: "04", title: "实证结果与异质性分析", desc: "基准回归 / 稳健性 / 区域-行业-技能三维异质性" },
    { num: "05", title: "机制检验：中介效应", desc: "劳动生产率路径 / 人力资本积累路径" },
    { num: "06", title: "研究结论与政策建议", desc: "六项核心发现 / 五大政策着力点 / 研究展望" },
  ];

  const startY = 1.8;
  const itemH = 0.82;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 3.1, y: startY + 0.45, w: 0.025, h: sections.length * itemH - 0.6,
    fill: { color: C.bluePale },
  });

  sections.forEach((s, i) => {
    const y = startY + i * itemH;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 2.6, y: y + 0.1, w: 1.0, h: 0.42,
      fill: { color: i === 0 ? C.blue : C.bluePale },
    });
    slide.addText(s.num, {
      x: 2.6, y: y + 0.1, w: 1.0, h: 0.42,
      fontSize: 14, fontFace: FONT, color: i === 0 ? C.white : C.blue,
      bold: true, align: "center", valign: "middle", margin: 0,
    });
    slide.addText(s.title, {
      x: 3.9, y: y + 0.02, w: 5, h: 0.35,
      fontSize: 17, fontFace: FONT, color: C.text, bold: true, margin: 0, valign: "middle",
    });
    slide.addText(s.desc, {
      x: 3.9, y: y + 0.38, w: 6, h: 0.28,
      fontSize: 12, fontFace: FONT, color: C.textGray, margin: 0, valign: "middle",
    });
  });

  footer(slide, 2);
})();

// ============================================================
// SLIDE 3: Section — 选题背景
// ============================================================
sectionSlide("选题背景与研究意义", "现实挑战 · 政策导向 · 理论价值 · 实践意义", 3);

// ============================================================
// SLIDE 4: 研究背景 (richer)
// ============================================================
(() => {
  const slide = contentSlide("研究背景", "Research Background — 现实挑战与政策驱动");

  // Left: 现实挑战
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 5.9, h: 4.1, fill: { color: C.blueIce } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 0.07, h: 4.1, fill: { color: C.blue } });
  slide.addText("现实挑战", {
    x: 0.85, y: 1.4, w: 5.2, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });

  slide.addText([
    { text: "全球产业格局重构：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "欧美推动高端制造业回流，东南亚承接劳动密集型产业转移，中国面临\"双向挤压\"", options: { breakLine: true, fontSize: 14 } },
    { text: "技术竞争加剧：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "发达国家加强出口管制，关键技术\"卡脖子\"问题突出，倒逼自主创新", options: { breakLine: true, fontSize: 14 } },
    { text: "市场需求变化：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "全球市场不确定性增加，制造业从\"规模扩张\"转向\"质量效益\"竞争", options: { breakLine: true, fontSize: 14 } },
    { text: "就业结构矛盾：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "\"机器换人\"引发结构性失业担忧，就业质量提升成为更紧迫的政策议题", options: { fontSize: 14 } },
  ], {
    x: 0.85, y: 1.9, w: 5.2, h: 3.2,
    fontFace: FONT, color: C.text, lineSpacingMultiple: 1.55, margin: 0,
  });

  // Right: 政策驱动
  const rx = 6.7;
  slide.addShape(pres.shapes.RECTANGLE, { x: rx, y: 1.25, w: 5.9, h: 4.1, fill: { color: C.blueIce } });
  slide.addShape(pres.shapes.RECTANGLE, { x: rx, y: 1.25, w: 0.07, h: 4.1, fill: { color: C.blue } });
  slide.addText("政策驱动", {
    x: rx + 0.35, y: 1.4, w: 5.2, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });

  slide.addText([
    { text: "国家战略层面：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "习近平总书记强调\"锻长板、补短板\"；2024年国务院做出系统性安全部署", options: { breakLine: true, fontSize: 14 } },
    { text: "AI赋能制造业：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "\"十四五\"规划和《新一代人工智能发展规划》明确要求AI与实体经济深度融合", options: { breakLine: true, fontSize: 14 } },
    { text: "高质量就业目标：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "二十大报告明确\"促进高质量充分就业\"，2024年中央经济工作会议强调保障劳动者权益", options: { breakLine: true, fontSize: 14 } },
    { text: "新质生产力布局：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "加快形成新质生产力，推动制造业智能化、绿色化、高端化转型", options: { fontSize: 14 } },
  ], {
    x: rx + 0.35, y: 1.9, w: 5.2, h: 3.2,
    fontFace: FONT, color: C.text, lineSpacingMultiple: 1.55, margin: 0,
  });

  // Bottom gap
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 5.65, w: 12.1, h: 0.6, fill: { color: C.offWhite }, line: { color: C.gold, width: 1 } });
  slide.addText([
    { text: "研究切入点：", options: { bold: true, color: C.blue } },
    { text: "现有研究多聚焦AI对就业数量的影响，而对多维度就业质量的系统性分析不足。本研究将AI、制造业升级与就业质量纳入统一框架。", options: { color: C.text } },
  ], {
    x: 0.75, y: 5.7, w: 11.6, h: 0.5,
    fontSize: 14, fontFace: FONT, margin: 0, valign: "middle",
  });

  footer(slide, 4);
})();

// ============================================================
// SLIDE 5: 研究意义
// ============================================================
(() => {
  const slide = contentSlide("研究意义", "Research Significance — 理论价值与实践价值");

  // Core question
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 12.1, h: 1.1, fill: { color: C.blue } });
  slide.addText("核心研究问题", {
    x: 0.8, y: 1.32, w: 3, h: 0.35,
    fontSize: 13, fontFace: FONT, color: C.gold, bold: true, margin: 0,
  });
  slide.addText("人工智能驱动制造业产业升级的同时，如何影响就业质量？通过什么路径和机制传导？在不同区域、行业和技能群体间表现为何种差异化的异质性效应？", {
    x: 0.8, y: 1.67, w: 11.5, h: 0.55,
    fontSize: 15, fontFace: FONT, color: C.white, margin: 0, lineSpacingMultiple: 1.3,
  });

  // Two columns
  const cardY = 2.65;

  // 理论意义
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: cardY, w: 5.9, h: 3.8, fill: { color: C.blueIce } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: cardY, w: 5.9, h: 0.06, fill: { color: C.blue } });
  slide.addText("理论意义", {
    x: 0.8, y: cardY + 0.2, w: 5.3, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText([
    { text: "• 丰富SBTC理论在就业质量维度的应用与验证，拓展理论解释边界", options: { breakLine: true } },
    { text: "• 构建\"就业环境—能力—报酬—保障\"四维就业质量评价体系", options: { breakLine: true } },
    { text: "• 揭示AI影响就业质量的\"黑箱\"传导机制", options: { breakLine: true } },
    { text: "• 为劳动力市场分割理论提供AI时代的中国省级面板证据", options: { breakLine: true } },
    { text: "• 推动\"技术—制度—人力资本\"协同分析框架的构建", options: {} },
  ], {
    x: 0.8, y: cardY + 0.7, w: 5.3, h: 2.8,
    fontSize: 14, fontFace: FONT, color: C.text, lineSpacingMultiple: 1.7, margin: 0,
  });

  // 现实意义
  slide.addShape(pres.shapes.RECTANGLE, { x: 6.7, y: cardY, w: 5.9, h: 3.8, fill: { color: C.blueIce } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 6.7, y: cardY, w: 5.9, h: 0.06, fill: { color: C.blue } });
  slide.addText("现实意义", {
    x: 7.0, y: cardY + 0.2, w: 5.3, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText([
    { text: "• 为\"稳就业\"与\"促升级\"政策协调提供实证依据", options: { breakLine: true } },
    { text: "• 为分区域、分行业、分技能的差异化精准施策提供参考", options: { breakLine: true } },
    { text: "• 测度我国制造业就业质量现状，识别短板与薄弱环节", options: { breakLine: true } },
    { text: "• 为制造业职业技能培训体系优化提供方向指引", options: { breakLine: true } },
    { text: "• 助力共同富裕目标下技术进步与就业质量的协同提升", options: {} },
  ], {
    x: 7.0, y: cardY + 0.7, w: 5.3, h: 2.8,
    fontSize: 14, fontFace: FONT, color: C.text, lineSpacingMultiple: 1.7, margin: 0,
  });

  footer(slide, 5);
})();

// ============================================================
// SLIDE 6: 研究方法与路线
// ============================================================
(() => {
  const slide = contentSlide("研究思路与方法", "Research Framework — 技术路线图");

  // Three method boxes
  const methods = [
    { title: "文献研究法", desc: "系统梳理AI与就业质量的国内外文献，归纳理论脉络与研究缺口，奠定理论基础。" },
    { title: "定性分析法", desc: "界定AI发展和就业质量的科学内涵，构建四维度综合评价指标体系框架。" },
    { title: "实证分析法", desc: "熵值法测度 → 双向固定效应基准回归 → 工具变量+稳健性检验 → 分组异质性 → 中介效应机制检验。" },
  ];

  methods.forEach((m, i) => {
    const x = 0.5 + i * 4.2;
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.25, w: 3.9, h: 1.65, fill: { color: C.blueIce } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.25, w: 3.9, h: 0.06, fill: { color: C.blue } });
    slide.addText(m.title, {
      x: x + 0.25, y: 1.35, w: 3.4, h: 0.35,
      fontSize: 15, fontFace: FONT, color: C.blue, bold: true, margin: 0,
    });
    slide.addText(m.desc, {
      x: x + 0.25, y: 1.75, w: 3.4, h: 1.0,
      fontSize: 13, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.45,
    });
  });

  // Data & model summary
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 3.2, w: 12.1, h: 2.0, fill: { color: C.white }, line: { color: C.bluePale, width: 1 } });
  slide.addText("实证技术路线", {
    x: 0.8, y: 3.3, w: 5, h: 0.35,
    fontSize: 15, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText([
    { text: "数据：", options: { bold: true, color: C.blue } },
    { text: "2010-2023年中国30个省份面板数据（不含西藏及港澳台），来源：中国统计年鉴、劳动统计年鉴、科技统计年鉴、CNRDS数据库", options: { breakLine: true, color: C.text, fontSize: 14 } },
    { text: "模型：", options: { bold: true, color: C.blue } },
    { text: "基准：EQᵢₜ = α + β·AIᵢₜ + γ·Xᵢₜ + μᵢ + λₜ + εᵢₜ（双向固定效应）", options: { breakLine: true, color: C.text, fontSize: 14 } },
    { text: "稳健性：", options: { bold: true, color: C.blue } },
    { text: "工具变量法(IV-2SLS) · 滞后变量 · 缩尾处理(1%/99%) · 替换被解释变量(PCA)", options: { breakLine: true, color: C.text, fontSize: 14 } },
    { text: "机制：", options: { bold: true, color: C.blue } },
    { text: "逐步回归法 + Bootstrap中介效应检验 → 劳动生产率路径 & 人力资本积累路径", options: { color: C.text, fontSize: 14 } },
  ], {
    x: 0.8, y: 3.7, w: 11.5, h: 1.4,
    fontFace: FONT, margin: 0, lineSpacingMultiple: 1.55,
  });

  // Hypotheses
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 5.5, w: 12.1, h: 1.65, fill: { color: C.offWhite }, line: { color: C.gold, width: 1 } });
  slide.addText("研究假设", {
    x: 0.8, y: 5.6, w: 3, h: 0.3,
    fontSize: 14, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText([
    { text: "H1：", options: { bold: true, color: C.gold } }, { text: "AI对制造业就业质量具有显著正向促进效应（总效应）", options: { breakLine: true, fontSize: 13 } },
    { text: "H1a：", options: { bold: true, color: C.gold } }, { text: "AI对就业质量各维度的改善效应存在结构性差异  ", options: { breakLine: false, fontSize: 13 } },
    { text: "H1b：", options: { bold: true, color: C.gold } }, { text: "AI对社会保障具有稳定的改善作用", options: { breakLine: true, fontSize: 13 } },
    { text: "H2：", options: { bold: true, color: C.gold } }, { text: "AI通过提升劳动生产率间接促进就业质量改善  ", options: { breakLine: false, fontSize: 13 } },
    { text: "H3：", options: { bold: true, color: C.gold } }, { text: "AI通过促进人力资本积累间接促进就业质量改善", options: { fontSize: 13 } },
  ], {
    x: 0.8, y: 5.95, w: 11.5, h: 1.1,
    fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.65,
  });

  footer(slide, 6);
})();

// ============================================================
// SLIDE 7: Section — 理论基础
// ============================================================
sectionSlide("理论基础与研究假设", "配第-克拉克定理 · SBTC · 人力资本理论 · 劳动力市场分割", 7);

// ============================================================
// SLIDE 8: 理论框架
// ============================================================
(() => {
  const slide = contentSlide("理论框架", "Theoretical Framework — 四大理论支柱");

  const theories = [
    {
      num: "1", name: "配第-克拉克定理",
      desc: "产业结构从农业→工业→服务业演进，劳动力随之转移。AI加速制造业智能化转型，深刻改变劳动力在产业间的分布结构与质量需求层次，推动就业结构向高技能、高附加值方向跃迁。",
    },
    {
      num: "2", name: "技能偏向型技术进步 (SBTC)",
      desc: "技术进步提高高技能劳动相对需求，降低低技能劳动需求。AI作为典型的技能偏向型技术，可能导致就业质量\"技能分层\"加剧。但同时也创造了新的人机协作岗位，为劳动者技能升级提供机遇。",
    },
    {
      num: "3", name: "人力资本理论",
      desc: "教育投资与在职培训提高劳动者生产率和适应能力。AI环境下，人力资本积累是劳动者适应技术变革、实现收入增长和职业发展的关键中介路径，也是个体抵御技术冲击的重要护盾。",
    },
    {
      num: "4", name: "劳动力市场分割理论",
      desc: "市场分割为一级市场（高工资、高稳定、高福利）和二级市场（低工资、高流动、低保障）。AI可能通过\"创造性破坏\"重塑市场结构——既可能打破旧有分割，也可能形成新的\"技术-制度\"双重壁垒。",
    },
  ];

  theories.forEach((t, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.5 + col * 6.3;
    const y = 1.2 + row * 2.9;
    const w = 5.9;
    const h = 2.6;

    slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.white }, line: { color: C.bluePale, width: 1.2 } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 0.06, fill: { color: C.blue } });

    slide.addShape(pres.shapes.OVAL, { x: x + 0.3, y: y + 0.3, w: 0.5, h: 0.5, fill: { color: C.blue } });
    slide.addText(t.num, {
      x: x + 0.3, y: y + 0.3, w: 0.5, h: 0.5,
      fontSize: 16, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
    });
    slide.addText(t.name, {
      x: x + 1.05, y: y + 0.3, w: w - 1.35, h: 0.5,
      fontSize: 15, fontFace: FONT, color: C.blue, bold: true, margin: 0, valign: "middle",
    });
    slide.addText(t.desc, {
      x: x + 0.3, y: y + 1.0, w: w - 0.6, h: 1.4,
      fontSize: 14, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.5,
    });
  });

  footer(slide, 8);
})();

// ============================================================
// SLIDE 9: 文献综述
// ============================================================
(() => {
  const slide = contentSlide("文献综述", "Literature Review — 三大研究脉络与研究缺口");

  const streams = [
    {
      title: "脉络一：AI对就业数量的影响",
      body: "早期研究聚焦\"替代效应\"与\"创造效应\"的净效果。Autor等(2015)提出任务模型框架；Acemoglu & Restrepo(2018, 2020)发现自动化减少就业但创造新岗位；Frey & Osborne(2017)估计美国47%岗位面临高风险。中国情境下，孙早等(2019)、王林辉等(2023)发现制造业岗位呈\"极化\"趋势——高技能与低技能扩张，中等技能收缩。",
    },
    {
      title: "脉络二：就业质量的测度与影响因素",
      body: "国际劳工组织(ILO)提出体面劳动框架；欧洲基金会构建四维度指数。国内学者赖德胜(2011)、张车伟(2018)、苏丽锋(2024)等从收入、工作环境、社会保障等维度构建中国就业质量指标体系。但现有测度框架尚未系统性纳入AI技术冲击维度，对技术变革的敏感性不足。",
    },
    {
      title: "脉络三：技术进步与劳动力市场结构",
      body: "Goldin & Katz(2008)提出SBTC理论；Acemoglu & Autor(2011)发展为任务偏向型技术进步(RBTC)框架。近年AI偏向高技能的特征得到实证支持(王林辉等, 2020；谭玉松等, 2022)。劳动力市场分割理论(Doeringer & Piore, 1971)为理解技术冲击的群体差异性提供了结构性视角。",
    },
  ];

  streams.forEach((s, i) => {
    const y = 1.25 + i * 1.65;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 12.1, h: 1.4, fill: { color: C.blueIce } });
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 0.07, h: 1.4, fill: { color: C.blue } });
    slide.addText(s.title, {
      x: 0.85, y: y + 0.1, w: 11.4, h: 0.32,
      fontSize: 14, fontFace: FONT, color: C.blue, bold: true, margin: 0,
    });
    slide.addText(s.body, {
      x: 0.85, y: y + 0.48, w: 11.4, h: 0.82,
      fontSize: 13, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.45,
    });
  });

  // Research gap box
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 6.2, w: 12.1, h: 1.0, fill: { color: C.offWhite }, line: { color: C.gold, width: 1.2 } });
  slide.addText([
    { text: "研究缺口：", options: { bold: true, color: C.blue, fontSize: 13 } },
    { text: "①现有研究多聚焦AI对就业数量的影响，对多维度就业质量的系统性分析不足；②中国省级面板数据的实证证据有限；③AI影响就业质量的传导机制和三维异质性（区域-行业-技能）分析有待系统深入。", options: { color: C.text, fontSize: 14 } },
  ], {
    x: 0.8, y: 6.25, w: 11.5, h: 0.9,
    fontFace: FONT, margin: 0, valign: "middle", lineSpacingMultiple: 1.4,
  });

  footer(slide, 9);
})();

// ============================================================
// SLIDE 10: Section — 研究设计
// ============================================================
sectionSlide("研究设计与变量测度", "模型构建 · 指标测度 · 数据来源 · 描述性统计", 10);

// ============================================================
// SLIDE 11: AI测度体系
// ============================================================
(() => {
  const slide = contentSlide("AI发展水平测度", "Measurement of AI Development Level");

  // Left: indicator system
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 5.9, h: 4.5, fill: { color: C.blueIce } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 5.9, h: 0.06, fill: { color: C.blue } });
  slide.addText("AI发展水平测度指标体系", {
    x: 0.8, y: 1.45, w: 5.3, h: 0.35,
    fontSize: 16, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText("参考陈凤仙(2022)、《新一代人工智能发展规划》、\n《全球人工智能发展指数报告》构建三维框架", {
    x: 0.8, y: 1.85, w: 5.3, h: 0.5,
    fontSize: 14, fontFace: FONT, color: C.textGray, margin: 0, lineSpacingMultiple: 1.3,
  });

  const dims = [
    { name: "基础支撑", items: "数据资源 · 计算基础设施 · 算法基础 · 标准体系" },
    { name: "技术创新", items: "AI专利授权量 · 算法模型突破 · 跨学科知识融合" },
    { name: "融合应用", items: "AI企业数量 · 信息化从业人数 · 互联网普及率 · 软件业务收入" },
  ];

  dims.forEach((d, i) => {
    const y = 2.6 + i * 1.05;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.8, y, w: 0.07, h: 0.7, fill: { color: C.blueLight } });
    slide.addText(d.name, {
      x: 1.1, y: y - 0.02, w: 1.5, h: 0.3,
      fontSize: 13, fontFace: FONT, color: C.blue, bold: true, margin: 0,
    });
    slide.addText(d.items, {
      x: 2.7, y: y + 0.02, w: 3.5, h: 0.25,
      fontSize: 11, fontFace: FONT, color: C.textGray, margin: 0,
    });
  });

  slide.addText("↓ 熵值法客观赋权 → AI发展水平综合指数", {
    x: 0.8, y: 5.4, w: 5.3, h: 0.25,
    fontSize: 12, fontFace: FONT, color: C.blueLight, italic: true, margin: 0,
  });

  // Right: development status
  const rx = 6.7;
  slide.addShape(pres.shapes.RECTANGLE, { x: rx, y: 1.25, w: 5.9, h: 4.5, fill: { color: C.blueIce } });
  slide.addShape(pres.shapes.RECTANGLE, { x: rx, y: 1.25, w: 5.9, h: 0.06, fill: { color: C.blue } });
  slide.addText("AI产业发展现状（2022年）", {
    x: rx + 0.3, y: 1.45, w: 5.3, h: 0.35,
    fontSize: 16, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });

  slide.addText([
    { text: "AI企业应用产业分布：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "第三产业 75.79% | 第二产业 23.82% | 第一产业 0.39%", options: { breakLine: true, fontSize: 14 } },
    { text: "第三产业中：信息技术服务 28.46% | 科研技术 22.17%", options: { breakLine: true, fontSize: 13 } },
    { text: "第二产业中：制造业是AI应用的主要载体", options: { breakLine: true, fontSize: 13 } },
    { text: "", options: { breakLine: true, fontSize: 6 } },
    { text: "区域发展特征：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "东部：科教资源丰富、创新环境密集 → 发展水平领先", options: { breakLine: true, fontSize: 14 } },
    { text: "中部：承接产业转移、追赶效应明显 → 快速增长", options: { breakLine: true, fontSize: 14 } },
    { text: "西部：基数低、边际效应大 → 后发优势显著", options: { breakLine: true, fontSize: 14 } },
    { text: "东北：传统重工业转型困难 → AI应用受限", options: { breakLine: true, fontSize: 14 } },
    { text: "", options: { breakLine: true, fontSize: 5 } },
    { text: "数据来源：《中国新一代人工智能科技产业发展报告》(2023)", options: { fontSize: 11, color: C.textGray } },
  ], {
    x: rx + 0.3, y: 1.95, w: 5.3, h: 3.6,
    fontFace: FONT, color: C.text, lineSpacingMultiple: 1.45, margin: 0,
  });

  footer(slide, 11);
})();

// ============================================================
// SLIDE 12: 就业质量测度
// ============================================================
(() => {
  const slide = contentSlide("就业质量评价体系", "Employment Quality Evaluation System — 四维框架");

  // Four dimension cards
  const eqDims = [
    { name: "就业环境", weight: "外部生态系统", items: "城镇失业率\n制造业从业占比\n工作事故率\n劳动关系稳定性", color: C.blue },
    { name: "就业能力", weight: "人力资本禀赋", items: "人均受教育年限\n职业培训参与率\n专业技术人员占比\n技能岗位匹配度", color: C.blueLight },
    { name: "劳动报酬", weight: "经济回报水平", items: "制造业平均工资\n工资增长率\n行业收入差距比\n收入分配公平性", color: C.blue },
    { name: "社会保障", weight: "制度安全网", items: "养老保险覆盖率\n医疗保险覆盖率\n工伤保险参保率\n失业保险覆盖", color: "1A6B4A" },
  ];

  eqDims.forEach((dim, i) => {
    const x = 0.5 + i * 3.15;
    const cardW = 2.85;
    const cardH = 4.2;

    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.25, w: cardW, h: cardH, fill: { color: C.white }, line: { color: dim.color, width: 1.5 } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.25, w: cardW, h: 0.06, fill: { color: dim.color } });

    // Icon circle
    slide.addShape(pres.shapes.OVAL, { x: x + cardW / 2 - 0.3, y: 1.55, w: 0.6, h: 0.6, fill: { color: dim.color } });
    slide.addText(String(i + 1), {
      x: x + cardW / 2 - 0.3, y: 1.55, w: 0.6, h: 0.6,
      fontSize: 18, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
    });

    slide.addText(dim.name, {
      x: x + 0.2, y: 2.3, w: cardW - 0.4, h: 0.35,
      fontSize: 15, fontFace: FONT, color: dim.color, bold: true, align: "center", margin: 0,
    });
    slide.addText(dim.weight, {
      x: x + 0.2, y: 2.65, w: cardW - 0.4, h: 0.25,
      fontSize: 11, fontFace: FONT, color: C.textGray, align: "center", margin: 0,
    });

    // Items
    slide.addText(dim.items, {
      x: x + 0.3, y: 3.1, w: cardW - 0.6, h: 2.1,
      fontSize: 12.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.65,
    });
  });

  // Method note
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 5.75, w: 12.1, h: 0.5, fill: { color: C.blue } });
  slide.addText("测度方法：熵值法客观赋权 → 就业质量综合指数 + 四维分指数 | 数据标准化消除量纲差异 | 权重由数据离散程度内生决定", {
    x: 0.8, y: 5.77, w: 11.5, h: 0.45,
    fontSize: 12.5, fontFace: FONT, color: C.white, margin: 0, valign: "middle",
  });

  // Time evolution
  slide.addText("2010→2023年各维度得分变化：就业环境 0.84→2.17↑ | 就业能力 0.67→1.77↑ | 劳动报酬 0.94→1.96↑ | 社会保障 1.12→1.17→（波动）", {
    x: 0.5, y: 6.4, w: 12.1, h: 0.25,
    fontSize: 11, fontFace: FONT, color: C.textGray, margin: 0,
  });

  footer(slide, 12);
})();

// ============================================================
// SLIDE 13: 数据与描述性统计
// ============================================================
(() => {
  const slide = contentSlide("数据来源与描述性统计", "Data Sources & Descriptive Statistics");

  // Data sources table
  const dataSrc = [
    ["数据类别", "具体来源", "时间跨度"],
    ["省级宏观经济", "《中国统计年鉴》", "2010-2023"],
    ["劳动就业", "《中国劳动统计年鉴》", "2010-2023"],
    ["科技发展", "《中国科技统计年鉴》", "2010-2023"],
    ["AI企业/专利", "CNRDS数据库", "2010-2023"],
    ["互联网发展", "《中国互联网络发展状况统计报告》", "2010-2023"],
    ["省份补充", "各省统计年鉴、统计公报", "2010-2023"],
  ];

  slide.addTable(dataSrc, {
    x: 0.5, y: 1.25, w: 6.3,
    colW: [1.8, 3.0, 1.5],
    border: { pt: 0.5, color: C.bluePale },
    margin: [2, 6, 2, 6],
  });

  // Style header
  dataSrc[0].forEach((_, j) => {
    dataSrc[0][j] = { text: dataSrc[0][j], options: { bold: true, color: C.white, fill: { color: C.blue }, fontSize: 14, fontFace: FONT, align: "center", valign: "middle" } };
  });
  for (let i = 1; i < dataSrc.length; i++) {
    dataSrc[i].forEach((_, j) => {
      dataSrc[i][j] = { text: dataSrc[i][j], options: { fontSize: 11, fontFace: FONT, color: C.text, fill: { color: i % 2 === 0 ? C.blueIce : C.white }, align: "center", valign: "middle" } };
    });
  }

  // Key stats
  slide.addShape(pres.shapes.RECTANGLE, { x: 7.2, y: 1.25, w: 5.5, h: 2.0, fill: { color: C.blueIce } });
  slide.addText("样本概况", {
    x: 7.5, y: 1.35, w: 5, h: 0.3,
    fontSize: 15, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText([
    { text: "• 样本范围：30个省份（不含西藏及港澳台）", options: { breakLine: true } },
    { text: "• 时间跨度：2010-2023年（14年）", options: { breakLine: true } },
    { text: "• 样本量：420个观测值（30×14）", options: { breakLine: true } },
    { text: "• 制造业细分：31个大类行业", options: { breakLine: true } },
    { text: "• 控制变量：经济发展水平、城镇化率、外商直接投资、政府干预度、研发强度、产业结构", options: {} },
  ], {
    x: 7.5, y: 1.75, w: 5, h: 1.4,
    fontSize: 13, fontFace: FONT, color: C.text, lineSpacingMultiple: 1.5, margin: 0,
  });

  // Variable summary
  slide.addShape(pres.shapes.RECTANGLE, { x: 7.2, y: 3.5, w: 5.5, h: 2.5, fill: { color: C.white }, line: { color: C.bluePale, width: 1 } });
  slide.addText("变量说明", {
    x: 7.5, y: 3.6, w: 5, h: 0.3,
    fontSize: 14, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });

  const varTable = [
    ["变量类型", "变量名称", "测度方法"],
    ["被解释变量", "就业质量综合指数", "熵值法"],
    ["核心解释变量", "AI发展水平", "熵值法"],
    ["中介变量1", "劳动生产率", "制造业增加值/从业人数"],
    ["中介变量2", "人力资本", "人均受教育年限"],
    ["控制变量", "6个宏观变量", "统计年鉴直接获取"],
  ];

  slide.addTable(varTable, {
    x: 7.5, y: 4.0, w: 5, fontFace: FONT,
    border: { pt: 0.5, color: C.bluePale },
    margin: [2, 4, 2, 4],
  });

  // Style var table
  varTable[0].forEach((_, j) => {
    varTable[0][j] = { text: varTable[0][j], options: { bold: true, color: C.white, fill: { color: C.blue }, fontSize: 10, fontFace: FONT, align: "center", valign: "middle" } };
  });
  for (let i = 1; i < varTable.length; i++) {
    varTable[i].forEach((_, j) => {
      varTable[i][j] = { text: varTable[i][j], options: { fontSize: 10, fontFace: FONT, color: C.text, fill: { color: i % 2 === 0 ? C.blueIce : C.white }, align: "center", valign: "middle" } };
    });
  }

  // Wage trend note
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 5.25, w: 6.3, h: 1.2, fill: { color: C.blueIce } });
  slide.addText("制造业工资增长趋势", {
    x: 0.8, y: 5.35, w: 5.7, h: 0.3,
    fontSize: 13, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText("2010-2023年，非私营部门年均增速约9.5%，私营部门约10.1%\n2020-2022年增速加快，受疫后经济复苏、产业升级、劳动力市场趋紧共同推动\n私营部门增速略高反映市场化薪酬调整弹性更大", {
    x: 0.8, y: 5.7, w: 5.7, h: 0.65,
    fontSize: 14, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
  });

  // Employment quality evolution
  slide.addText("就业质量各维度得分演变（2010→2015→2018→2023）", {
    x: 7.2, y: 6.55, w: 5.5, h: 0.25,
    fontSize: 14, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText("环境: 0.84→0.93→1.10→2.17 | 能力: 0.67→0.98→1.14→1.77\n报酬: 0.94→1.08→1.77→1.96 | 保障: 1.12→1.26→1.18→1.17", {
    x: 7.2, y: 6.8, w: 5.5, h: 0.4,
    fontSize: 11, fontFace: FONT, color: C.textGray, margin: 0, lineSpacingMultiple: 1.3,
  });

  footer(slide, 13);
})();

// ============================================================
// SLIDE 14: Section — 实证结果
// ============================================================
sectionSlide("实证结果与分析", "基准回归 · 稳健性检验 · 异质性分析", 14);

// ============================================================
// SLIDE 15: 基准回归
// ============================================================
(() => {
  const slide = contentSlide("基准回归结果", "Baseline Regression — AI对就业质量各维度的影响");

  // Key finding banner
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.2, w: 12.1, h: 0.7, fill: { color: C.blue } });
  slide.addText([
    { text: "核心发现：", options: { bold: true, color: C.gold, fontSize: 14 } },
    { text: "AI发展水平每提高1个百分点，制造业就业质量综合指数显著提升0.163个百分点（p < 0.01）。在未控制协变量时，边际效应约为0.440，控制后仍稳健显著。", options: { color: C.white, fontSize: 13 } },
  ], {
    x: 0.7, y: 1.22, w: 11.7, h: 0.65,
    fontFace: FONT, margin: 0, valign: "middle", lineSpacingMultiple: 1.3,
  });

  // Table
  const tableHeader = [
    { text: "变量", options: { bold: true, color: C.white, fill: { color: C.blue }, fontSize: 11, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "综合指数", options: { bold: true, color: C.white, fill: { color: C.blue }, fontSize: 11, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "就业环境", options: { bold: true, color: C.white, fill: { color: C.blue }, fontSize: 11, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "就业能力", options: { bold: true, color: C.white, fill: { color: C.blue }, fontSize: 11, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "劳动报酬", options: { bold: true, color: C.white, fill: { color: C.blue }, fontSize: 11, fontFace: FONT, align: "center", valign: "middle" } },
    { text: "社会保障", options: { bold: true, color: C.white, fill: { color: C.blue }, fontSize: 11, fontFace: FONT, align: "center", valign: "middle" } },
  ];

  const mkRow = (label, values, hl) =>
    values.map((v, idx) => ({
      text: idx === 0 ? label : v,
      options: {
        fontSize: 11, fontFace: FONT, color: C.text, align: idx === 0 ? "left" : "center",
        valign: "middle", bold: hl || false,
        fill: { color: hl ? "EBF5FB" : (idx === 0 ? C.blueIce : C.white) },
      },
    }));

  const tableData = [
    tableHeader,
    mkRow("AI发展水平", ["0.163***", "0.721***", "0.016*", "0.008*", "0.176***"], false),
    mkRow("", ["(0.042)", "(0.176)", "(0.009)", "(0.005)", "(0.054)"], false),
    mkRow("经济发展水平", ["+***", "+***", "+", "+***", "+***"], false),
    mkRow("外商开放程度", ["-*", "-*", "-", "-**", "-"], false),
    mkRow("政府支持力度", ["+", "+", "+", "+***", "+"], false),
    mkRow("城镇化率", ["+***", "+***", "-", "+***", "+***"], false),
    mkRow("研发强度", ["+", "+", "+", "+", "+"], false),
    mkRow("产业结构", ["+***", "+***", "+", "+***", "+"], false),
    mkRow("样本量", ["300", "300", "300", "300", "300"], false),
    mkRow("R²", ["0.690", "0.464", "0.097", "0.774", "0.101"], false),
    mkRow("省份/年份FE", ["是", "是", "是", "是", "是"], true),
  ];

  slide.addTable(tableData, {
    x: 0.5, y: 2.1, w: 12.1,
    colW: [1.8, 1.8, 2.2, 2.0, 2.2, 2.1],
    rowH: [0.35, 0.3, 0.25, 0.25, 0.25, 0.25, 0.25, 0.25, 0.25, 0.25, 0.3],
    border: { pt: 0.5, color: C.bluePale },
    margin: [2, 5, 2, 5],
  });

  // Structural note
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 5.55, w: 12.1, h: 0.65, fill: { color: C.blueIce } });
  slide.addText([
    { text: "结构性差异：", options: { bold: true, color: C.blue } },
    { text: "就业环境影响最突出(0.721***) > 社会保障(0.176***) > 就业能力(0.016*) > 劳动报酬(0.008*)。AI主要通过优化工作环境与强化制度保障来提升就业质量，对技能和收入的直接促进作用具有滞后性。", options: { color: C.text } },
  ], {
    x: 0.7, y: 5.58, w: 11.7, h: 0.58,
    fontSize: 12.5, fontFace: FONT, margin: 0, valign: "middle", lineSpacingMultiple: 1.3,
  });

  slide.addText("注：*** p<0.01, ** p<0.05, * p<0.1；括号内为省份聚类稳健标准误；\"+\"表示正向，\"-\"表示负向。", {
    x: 0.5, y: 6.35, w: 12.1, h: 0.2,
    fontSize: 10, fontFace: FONT, color: C.textGray, margin: 0,
  });

  footer(slide, 15);
})();

// ============================================================
// SLIDE 16: 稳健性检验
// ============================================================
(() => {
  const slide = contentSlide("稳健性检验", "Robustness Checks — 四重验证策略");

  const checks = [
    {
      title: "工具变量法 (IV-2SLS)",
      items: "工具变量：1998年各省互联网普及率 × 全国AI专利数量年度增长\n满足相关性与外生性条件\nKleibergen-Paap F统计量 = 22.755 > 10，通过弱IV检验\nLM统计量p值 < 0.1，通过识别不足检验\n结果：AI系数方向一致且显著",
    },
    {
      title: "滞后变量处理",
      items: "核心解释变量（AI发展水平）滞后一期\n缓解逆向因果导致的内生性偏误\n结果：滞后项系数 0.148***（p < 0.01）\n与基准回归结果在方向和显著性上一致",
    },
    {
      title: "缩尾处理 (Winsorize)",
      items: "所有连续变量在1%和99%分位缩尾\n排除极端值对回归结果的干扰\n剔除直辖市样本以检验样本敏感性\n剔除2015年之前样本检验时间窗口稳定性\n结果：AI系数 0.157***，结论稳健",
    },
    {
      title: "替换被解释变量",
      items: "使用主成分分析法(PCA)替代熵值法重新测算就业质量\n改变权重构造方式以检验测度方法的敏感性\n结果：AI系数依然显著为正\n核心结论不依赖特定测度方法",
    },
  ];

  checks.forEach((c, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.5 + col * 6.3;
    const y = 1.25 + row * 2.85;
    const w = 5.9;
    const h = 2.55;

    slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.white }, line: { color: C.bluePale, width: 1.2 } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 0.06, fill: { color: C.blue } });
    slide.addText(c.title, {
      x: x + 0.3, y: y + 0.2, w: w - 0.6, h: 0.35,
      fontSize: 14, fontFace: FONT, color: C.blue, bold: true, margin: 0,
    });
    slide.addText(c.items, {
      x: x + 0.3, y: y + 0.65, w: w - 0.6, h: 1.7,
      fontSize: 12.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.5,
    });
  });

  // Conclusion banner
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 6.7, w: 12.1, h: 0.55, fill: { color: C.blue } });
  slide.addText("结论：基准回归结果经四重稳健性检验后依然稳健成立。AI对制造业就业质量的正向促进效应具有统计可靠性，不依赖特定模型设定和测度方法。", {
    x: 0.7, y: 6.72, w: 11.7, h: 0.5,
    fontSize: 14, fontFace: FONT, color: C.white, margin: 0, valign: "middle",
  });

  footer(slide, 16);
})();

// ============================================================
// SLIDE 17: 区域异质性
// ============================================================
(() => {
  const slide = contentSlide("异质性分析：区域差异", "Regional Heterogeneity — 东中西部与东北地区");

  // Big comparison cards
  const regions = [
    { name: "东部地区", val: "0.148***", desc: "影响稳健但强度低于全国均值\n产业结构已较高端\nAI边际改善空间有限", color: "5DADE2" },
    { name: "中部地区", val: "显著为正", desc: "通过就业能力与劳动报酬\n渠道发挥作用\n承接产业转移红利", color: C.blueLight },
    { name: "西部地区", val: "效应最强", desc: "AI边际效应最大\n就业环境改善最为突出\n后发优势明显", color: C.blue },
    { name: "东北地区", val: "不显著", desc: "传统重工业转型困难\n人才流失与设施滞后\nAI应用范围受限", color: "95A5A6" },
  ];

  regions.forEach((r, i) => {
    const x = 0.5 + i * 3.15;
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.25, w: 2.85, h: 3.0, fill: { color: C.white }, line: { color: r.color, width: 2 } });
    if (i === 2) slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.25, w: 2.85, h: 0.06, fill: { color: C.blue } });

    slide.addText(r.name, {
      x: x + 0.2, y: 1.4, w: 2.45, h: 0.35,
      fontSize: 14, fontFace: FONT, color: C.text, bold: true, align: "center", margin: 0,
    });
    slide.addText(r.val, {
      x: x + 0.2, y: 1.85, w: 2.45, h: 0.55,
      fontSize: i < 2 ? 18 : 16, fontFace: FONT, color: r.color, bold: true, align: "center", valign: "middle", margin: 0,
    });
    slide.addText(r.desc, {
      x: x + 0.2, y: 2.5, w: 2.45, h: 1.5,
      fontSize: 12.5, fontFace: FONT, color: C.textGray, align: "center", margin: 0, lineSpacingMultiple: 1.45,
    });
  });

  // Analysis
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 4.55, w: 12.1, h: 2.6, fill: { color: C.blueIce } });
  slide.addText("区域异质性的深层解读", {
    x: 0.8, y: 4.7, w: 11.5, h: 0.35,
    fontSize: 15, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText([
    { text: "\"西高东低\"格局的成因：", options: { bold: true, color: C.blue, breakLine: true } },
    { text: "①西部地区AI发展基数低、边际效应大——AI应用的初始投入能带来更显著的就业质量跃升", options: { breakLine: true, fontSize: 14 } },
    { text: "②东部地区产业结构已较高端——AI的边际改善空间有限，且面临外贸波动对就业的挤压效应", options: { breakLine: true, fontSize: 14 } },
    { text: "③中部地区承接产业转移——通过就业能力和劳动报酬渠道发挥作用，AI与制造业融合处于加速期", options: { breakLine: true, fontSize: 14 } },
    { text: "④东北地区面临结构性困境——传统重工业转型困难、人才流失、基础设施滞后制约AI应用", options: { breakLine: true, fontSize: 14 } },
    { text: "政策含义：需实施区域差异化AI发展策略，避免\"一刀切\"。西部充分释放边际红利，东部聚焦高端化应用，中部加速融合，东北重点突破。", options: { bold: true, color: C.gold, fontSize: 14 } },
  ], {
    x: 0.8, y: 5.1, w: 11.5, h: 2.0,
    fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.45,
  });

  footer(slide, 17);
})();

// ============================================================
// SLIDE 18: 行业+技能异质性
// ============================================================
(() => {
  const slide = contentSlide("异质性分析：行业与技能", "Industry & Skill Heterogeneity");

  // Industry (left)
  slide.addText("行业异质性", {
    x: 0.5, y: 1.2, w: 5.9, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText("分样本：高技术制造业 vs 传统制造业", {
    x: 0.5, y: 1.55, w: 5.9, h: 0.25,
    fontSize: 12.5, fontFace: FONT, color: C.textGray, margin: 0,
  });

  const industries = [
    { name: "高技术制造业", val: "显著正向", desc: "计算机/通信/电子设备、医药制造、航空航天等\nAI高度融合，创新驱动效应显著\n通过技术创新和产业升级全面改善就业质量", color: C.blue },
    { name: "传统制造业", val: "不显著", desc: "纺织/服装、金属制品、食品加工等\n技术承载能力弱，AI应用效果有限\n劳动力密集型特征制约技术吸收转化", color: "95A5A6" },
  ];

  industries.forEach((ind, i) => {
    const y = 1.95 + i * 1.65;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 5.9, h: 1.35, fill: { color: C.white }, line: { color: ind.color, width: 1.5 } });
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 0.07, h: 1.35, fill: { color: ind.color } });
    slide.addText(ind.name, {
      x: 0.85, y: y + 0.12, w: 2.8, h: 0.3,
      fontSize: 14, fontFace: FONT, color: C.text, bold: true, margin: 0,
    });
    slide.addText(ind.val, {
      x: 3.6, y: y + 0.12, w: 2.5, h: 0.3,
      fontSize: 15, fontFace: FONT, color: ind.color, bold: true, align: "right", margin: 0,
    });
    slide.addText(ind.desc, {
      x: 0.85, y: y + 0.5, w: 5.2, h: 0.75,
      fontSize: 12.5, fontFace: FONT, color: C.textGray, margin: 0, lineSpacingMultiple: 1.4,
    });
  });

  // Skill (right)
  slide.addText("技能异质性", {
    x: 6.7, y: 1.2, w: 5.9, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText("分样本：高技能 vs 中技能 vs 低技能劳动者", {
    x: 6.7, y: 1.55, w: 5.9, h: 0.25,
    fontSize: 12.5, fontFace: FONT, color: C.textGray, margin: 0,
  });

  const skills = [
    { name: "高技能群体", val: "0.222***", note: "效应强于全国均值36.2%\n就业环境改善最突出(1.502***)\n充分享受技术红利", color: C.blue, hl: true },
    { name: "中技能群体", val: "显著为正", note: "AI通过就业能力与劳动报酬\n渠道发挥作用\n处于技能升级过渡期", color: C.blueLight, hl: false },
    { name: "低技能群体", val: "不显著", note: "面临\"技术排斥\"风险\n就业质量提升微弱\n政策干预需求最迫切", color: "95A5A6", hl: false },
  ];

  skills.forEach((s, i) => {
    const y = 1.95 + i * 1.15;
    slide.addShape(pres.shapes.RECTANGLE, { x: 6.7, y, w: 5.9, h: 0.95, fill: { color: C.white }, line: { color: s.hl ? C.blue : C.bluePale, width: s.hl ? 2 : 1 }, shadow: s.hl ? shadow() : undefined });
    if (s.hl) slide.addShape(pres.shapes.RECTANGLE, { x: 6.7, y, w: 5.9, h: 0.05, fill: { color: C.blue } });

    slide.addText(s.name, {
      x: 7.0, y: y + 0.1, w: 2.0, h: 0.3,
      fontSize: 13, fontFace: FONT, color: C.text, bold: true, margin: 0, valign: "middle",
    });
    slide.addText(s.val, {
      x: 9.0, y: y + 0.1, w: 1.8, h: 0.3,
      fontSize: 14, fontFace: FONT, color: s.color, bold: true, align: "right", margin: 0, valign: "middle",
    });
    slide.addText(s.note, {
      x: 7.0, y: y + 0.42, w: 5.3, h: 0.45,
      fontSize: 14, fontFace: FONT, color: C.textGray, margin: 0, lineSpacingMultiple: 1.35,
    });
  });

  // Summary
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 5.65, w: 12.1, h: 1.55, fill: { color: C.offWhite }, line: { color: C.gold, width: 1 } });
  slide.addText("异质性分析核心启示", {
    x: 0.8, y: 5.75, w: 11.5, h: 0.3,
    fontSize: 14, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });
  slide.addText([
    { text: "① 技能偏向效应显著：", options: { bold: true, color: C.gold } },
    { text: "AI对就业质量的提升效应随技能水平递增。高技能群体受益约为中低技能群体的数倍，验证了SBTC理论。", options: { breakLine: true, fontSize: 13 } },
    { text: "② 就业极化风险：", options: { bold: true, color: C.gold } },
    { text: "AI可能拉大不同技能群体间的就业质量差距，低技能劳动者面临\"技术排斥\"和\"边缘化\"风险。", options: { breakLine: true, fontSize: 13 } },
    { text: "③ 行业分化明显：", options: { bold: true, color: C.gold } },
    { text: "技术密集度决定AI吸收转化能力。高技术制造业全面受益，传统制造业缺乏技术承载能力，需要差异化政策支持。", options: { fontSize: 13 } },
  ], {
    x: 0.8, y: 6.1, w: 11.5, h: 1.05,
    fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.5,
  });

  footer(slide, 18);
})();

// ============================================================
// SLIDE 19: Section — 机制检验
// ============================================================
sectionSlide("机制检验：中介效应分析", "劳动生产率 · 人力资本积累 · 传导路径验证", 19);

// ============================================================
// SLIDE 20: 中介效应
// ============================================================
(() => {
  const slide = contentSlide("中介效应检验结果", "Mediating Effects — 两条传导路径均获验证");

  // Path 1
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 5.9, h: 4.8, fill: { color: C.blueIce } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 5.9, h: 0.06, fill: { color: C.blue } });
  slide.addText("路径一：劳动生产率提升", {
    x: 0.8, y: 1.45, w: 5.3, h: 0.35,
    fontSize: 16, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });

  // Flow
  const fy = 2.1;
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.8, y: fy, w: 1.4, h: 0.6, fill: { color: C.blue } });
  slide.addText("AI技术应用", { x: 0.8, y: fy, w: 1.4, h: 0.6, fontSize: 12.5, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0 });
  slide.addText("→", { x: 2.25, y: fy, w: 0.3, h: 0.6, fontSize: 20, color: C.blue, align: "center", valign: "middle", margin: 0 });
  slide.addShape(pres.shapes.RECTANGLE, { x: 2.6, y: fy, w: 1.6, h: 0.6, fill: { color: C.blueLight } });
  slide.addText("劳动生产率\n提高", { x: 2.6, y: fy, w: 1.6, h: 0.6, fontSize: 12.5, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2 });
  slide.addText("→", { x: 4.25, y: fy, w: 0.3, h: 0.6, fontSize: 20, color: C.blue, align: "center", valign: "middle", margin: 0 });
  slide.addShape(pres.shapes.RECTANGLE, { x: 4.6, y: fy, w: 1.5, h: 0.6, fill: { color: C.blue } });
  slide.addText("就业质量\n提升", { x: 4.6, y: fy, w: 1.5, h: 0.6, fontSize: 12.5, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2 });

  slide.addText([
    { text: "理论逻辑：", options: { bold: true, color: C.blue } },
    { text: "AI→自动化生产流程→单位劳动产出增加→企业利润改善→工资福利提升→就业质量全面提高", options: {} },
  ], {
    x: 0.8, y: 3.0, w: 5.3, h: 0.6,
    fontSize: 12.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
  });

  slide.addText([
    { text: "实证证据：", options: { bold: true, color: C.blue } },
    { text: "AI通过自动化与智能化生产流程直接提高单位劳动产出，效率提升转化为企业利润增长，为改善工资福利和优化工作环境创造了物质基础。", options: {} },
  ], {
    x: 0.8, y: 3.65, w: 5.3, h: 0.7,
    fontSize: 12.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
  });

  // Stats
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.8, y: 4.5, w: 5.3, h: 0.8, fill: { color: C.white } });
  slide.addText([
    { text: "Sobel Z = 3.24***\n", options: { bold: true, color: C.blue, fontSize: 13 } },
    { text: "中介效应占比：31.7%", options: { bold: true, color: C.gold, fontSize: 14 } },
  ], {
    x: 1.0, y: 4.55, w: 5.0, h: 0.7,
    fontFace: FONT, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.3,
  });

  // Path 2
  const rx = 6.7;
  slide.addShape(pres.shapes.RECTANGLE, { x: rx, y: 1.25, w: 5.9, h: 4.8, fill: { color: C.blueIce } });
  slide.addShape(pres.shapes.RECTANGLE, { x: rx, y: 1.25, w: 5.9, h: 0.06, fill: { color: C.blue } });
  slide.addText("路径二：人力资本积累", {
    x: rx + 0.3, y: 1.45, w: 5.3, h: 0.35,
    fontSize: 16, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, { x: rx + 0.3, y: fy, w: 1.4, h: 0.6, fill: { color: C.blue } });
  slide.addText("AI技术应用", { x: rx + 0.3, y: fy, w: 1.4, h: 0.6, fontSize: 12.5, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0 });
  slide.addText("→", { x: rx + 1.75, y: fy, w: 0.3, h: 0.6, fontSize: 20, color: C.blue, align: "center", valign: "middle", margin: 0 });
  slide.addShape(pres.shapes.RECTANGLE, { x: rx + 2.1, y: fy, w: 1.6, h: 0.6, fill: { color: C.blueLight } });
  slide.addText("人力资本\n积累", { x: rx + 2.1, y: fy, w: 1.6, h: 0.6, fontSize: 12.5, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2 });
  slide.addText("→", { x: rx + 3.75, y: fy, w: 0.3, h: 0.6, fontSize: 20, color: C.blue, align: "center", valign: "middle", margin: 0 });
  slide.addShape(pres.shapes.RECTANGLE, { x: rx + 4.1, y: fy, w: 1.5, h: 0.6, fill: { color: C.blue } });
  slide.addText("就业质量\n提升", { x: rx + 4.1, y: fy, w: 1.5, h: 0.6, fontSize: 12.5, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.2 });

  slide.addText([
    { text: "理论逻辑：", options: { bold: true, color: C.blue } },
    { text: "AI→创造新岗位和技能需求→激励教育培训投资→人力资本水平提升→劳动者议价能力增强→就业质量提升", options: {} },
  ], {
    x: rx + 0.3, y: 3.0, w: 5.3, h: 0.6,
    fontSize: 12.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
  });

  slide.addText([
    { text: "实证证据：", options: { bold: true, color: C.blue } },
    { text: "AI应用创造了更高技能要求的新岗位，激励劳动者和用人单位共同加大教育培训投入，人力资本水平提升增强了劳动者的议价能力和岗位适配性。", options: {} },
  ], {
    x: rx + 0.3, y: 3.65, w: 5.3, h: 0.7,
    fontSize: 12.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4,
  });

  slide.addShape(pres.shapes.RECTANGLE, { x: rx + 0.3, y: 4.5, w: 5.3, h: 0.8, fill: { color: C.white } });
  slide.addText([
    { text: "Sobel Z = 2.87***\n", options: { bold: true, color: C.blue, fontSize: 13 } },
    { text: "中介效应占比：24.5%", options: { bold: true, color: C.gold, fontSize: 14 } },
  ], {
    x: rx + 0.5, y: 4.55, w: 5.0, h: 0.7,
    fontFace: FONT, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.3,
  });

  // Summary
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 6.35, w: 12.1, h: 0.5, fill: { color: C.blue } });
  slide.addText("两条路径均通过显著性检验。劳动生产率传导效应（31.7%）强于人力资本积累（24.5%），二者共同构成AI→就业质量的核心传导机制。效率提升是主路径，人力资本是重要补充。", {
    x: 0.7, y: 6.37, w: 11.7, h: 0.45,
    fontSize: 13, fontFace: FONT, color: C.white, margin: 0, valign: "middle",
  });

  footer(slide, 20);
})();

// ============================================================
// SLIDE 21: Section — 结论建议
// ============================================================
sectionSlide("研究结论与政策建议", "六项核心发现 · 五大政策着力点 · 研究展望", 21);

// ============================================================
// SLIDE 22: 核心结论 (1/2) — 6 findings in 3x2
// ============================================================
(() => {
  const slide = contentSlide("核心研究结论", "Key Findings — 六项主要发现");

  const findings = [
    { num: "01", title: "AI显著提升制造业就业质量", desc: "AI每提高1个百分点，就业质量综合指数提升0.163（p<0.01）。未控协变量时边际效应约0.440。通过IV-2SLS、滞后变量、缩尾处理等四重稳健性检验。" },
    { num: "02", title: "结构性差异：重环境、稳保障", desc: "就业环境影响最突出(0.721***)，社会保障改善稳定(0.176***)。就业能力(0.016*)和劳动报酬(0.008*)的短期直接效应较弱，存在滞后性。" },
    { num: "03", title: "\"西高东低\"的区域异质性", desc: "西部效应最强，中部次之，东部稳健但强度低于均值，东北不显著。AI边际效应在技术基础薄弱地区更大，呈现后发优势特征。" },
    { num: "04", title: "技能偏向与就业极化风险", desc: "高技能群体受益显著(0.222***)，效应强于全国均值36.2%；中技能群体部分受益；低技能群体影响不显著。验证SBTC理论，揭示就业极化风险。" },
    { num: "05", title: "双重中介传导路径", desc: "劳动生产率路径（31.7%）和人力资本积累路径（24.5%）均通过显著性检验。效率提升是主导路径，人力资本是重要补充路径。" },
    { num: "06", title: "行业分化：高技术 vs 传统", desc: "高技术制造业AI促进效应显著，通过技术创新与产业升级全面改善就业质量；传统制造业因技术承载能力弱，影响不显著。" },
  ];

  findings.forEach((f, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const x = 0.35 + col * 4.25;
    const y = 1.2 + row * 2.95;
    const w = 4.0;
    const h = 2.65;

    slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.white }, line: { color: C.bluePale, width: 1 } });
    slide.addShape(pres.shapes.OVAL, { x: x + 0.2, y: y + 0.2, w: 0.45, h: 0.45, fill: { color: C.blue } });
    slide.addText(f.num, { x: x + 0.2, y: y + 0.2, w: 0.45, h: 0.45, fontSize: 14, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0 });
    slide.addText(f.title, { x: x + 0.85, y: y + 0.25, w: w - 1.1, h: 0.35, fontSize: 13, fontFace: FONT, color: C.blue, bold: true, margin: 0, valign: "middle" });
    slide.addText(f.desc, { x: x + 0.2, y: y + 0.8, w: w - 0.4, h: 1.7, fontSize: 12.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4 });
  });

  footer(slide, 22);
})();

// ============================================================
// SLIDE 23: 政策建议
// ============================================================
(() => {
  const slide = contentSlide("政策建议", "Policy Implications — 五大政策着力点");

  const policies = [
    {
      num: "01",
      title: "实施区域差异化AI发展策略",
      desc: "西部充分释放AI边际红利，建设AI应用示范基地；东部聚焦高端化、智能化应用，引领技术创新；中部加速AI与制造业融合，承接产业转移红利；东北设立专项转型基金，破解结构性困境。建立跨区域技术转移和产业协作机制，形成\"东西互补、南北协同\"格局。",
    },
    {
      num: "02",
      title: "分行业分技能的精准干预",
      desc: "高技术制造业深化\"AI+制造\"融合，打造智能化标杆；传统制造业侧重技术帮扶和员工转岗培训，降低技术应用门槛。高技能群体强化创新能力培养，中低技能群体建立专项技能提升计划，通过\"培训—认证—就业\"闭环机制实现技能跃升。",
    },
    {
      num: "03",
      title: "完善收入分配与社会保障体系",
      desc: "确保AI生产率红利通过工资增长、社保扩面等渠道惠及全体劳动者。扩大失业保险对技术性失业的覆盖面，建立灵活就业人员社会保障衔接机制。探索\"AI红利税\"等再分配工具，兜住民生底线。",
    },
    {
      num: "04",
      title: "健全终身职业技能培训体系",
      desc: "强化人力资本积累传导路径。鼓励校企合作、产教融合，构建AI时代\"培训—就业—再培训\"良性循环。设立\"制造业AI人才专项计划\"，完善技能人才评价与激励机制，为产业转型提供人才支撑。",
    },
    {
      num: "05",
      title: "建立AI就业影响监测预警系统",
      desc: "构建分区域、分行业、分技能的就业质量动态监测体系，实现对AI冲击的提前预警和精准响应。对受冲击较大的传统制造业集中区域和低技能群体实施专项就业援助、转岗安置和创业扶持。",
    },
  ];

  policies.forEach((p, i) => {
    const y = 1.2 + i * 1.18;

    slide.addShape(pres.shapes.OVAL, { x: 0.5, y: y + 0.12, w: 0.42, h: 0.42, fill: { color: C.blue } });
    slide.addText(p.num, { x: 0.5, y: y + 0.12, w: 0.42, h: 0.42, fontSize: 13, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0 });

    if (i < policies.length - 1) {
      slide.addShape(pres.shapes.RECTANGLE, { x: 0.69, y: y + 0.55, w: 0.025, h: 0.72, fill: { color: C.bluePale } });
    }

    slide.addText(p.title, {
      x: 1.2, y: y + 0.05, w: 11.5, h: 0.33,
      fontSize: 14, fontFace: FONT, color: C.blue, bold: true, margin: 0, valign: "middle",
    });
    slide.addText(p.desc, {
      x: 1.2, y: y + 0.42, w: 11.5, h: 0.55,
      fontSize: 12.5, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.35, valign: "middle",
    });
  });

  footer(slide, 23);
})();

// ============================================================
// SLIDE 24: 研究创新
// ============================================================
(() => {
  const slide = contentSlide("研究创新与贡献", "Research Contributions");

  const contributions = [
    {
      title: "理论框架创新",
      desc: "整合配第-克拉克定理、SBTC、人力资本理论和劳动力市场分割理论，构建\"技术—制度—人力资本\"协同分析框架，为理解AI对就业质量的多维影响提供系统理论视角。",
    },
    {
      title: "测度体系创新",
      desc: "构建\"就业环境—就业能力—劳动报酬—社会保障\"四维就业质量综合评价体系，采用熵值法客观赋权，丰富了AI时代中国情境下的就业质量测度研究。",
    },
    {
      title: "异质性分析创新",
      desc: "从区域（东中西东北）、行业（高技术/传统制造业）、技能（高/中/低）三个维度系统揭示AI对就业质量的差异化影响，发现\"西高东低\"格局和\"技能偏向\"特征。",
    },
    {
      title: "机制验证创新",
      desc: "验证\"劳动生产率\"和\"人力资本积累\"两条中介传导路径及其相对重要性（31.7% vs 24.5%），为政策干预提供了明确的着力点和优先序。",
    },
  ];

  contributions.forEach((c, i) => {
    const y = 1.25 + i * 1.55;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 12.1, h: 1.3, fill: { color: C.blueIce } });
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 0.07, h: 1.3, fill: { color: C.blue } });
    slide.addShape(pres.shapes.OVAL, { x: 0.85, y: y + 0.35, w: 0.45, h: 0.45, fill: { color: C.blue } });
    slide.addText(String(i + 1), { x: 0.85, y: y + 0.35, w: 0.45, h: 0.45, fontSize: 15, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle", margin: 0 });

    slide.addText(c.title, {
      x: 1.55, y: y + 0.12, w: 4, h: 0.35,
      fontSize: 15, fontFace: FONT, color: C.blue, bold: true, margin: 0, valign: "middle",
    });
    slide.addText(c.desc, {
      x: 1.55, y: y + 0.5, w: 10.7, h: 0.65,
      fontSize: 14, fontFace: FONT, color: C.text, margin: 0, lineSpacingMultiple: 1.4, valign: "middle",
    });
  });

  footer(slide, 24);
})();

// ============================================================
// SLIDE 25: 研究不足与展望
// ============================================================
(() => {
  const slide = contentSlide("研究不足与展望", "Limitations & Future Directions");

  // Limitations
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 5.9, h: 5.2, fill: { color: C.blueIce } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 5.9, h: 0.06, fill: { color: C.blue } });
  slide.addText("研究不足", {
    x: 0.8, y: 1.45, w: 5.3, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.blue, bold: true, margin: 0,
  });

  const limitations = [
    { label: "数据粒度", desc: "省级面板数据可能掩盖城市和企业内部差异，未来可引入微观企业数据或个体劳动者调查数据。" },
    { label: "指标完备性", desc: "就业质量指标体系可进一步丰富，纳入工作满意度、职业发展空间、工作-生活平衡等主观维度。" },
    { label: "机制深度", desc: "仅验证两条中介路径，未来可探索技术创新模式、产业组织结构变迁、区域协同效应等更多传导渠道。" },
    { label: "群体细分", desc: "未充分讨论AI对不同性别、年龄、户籍等人口学群体的差异化影响，需要更精细的群体分析。" },
    { label: "动态追踪", desc: "受数据限制，未能充分刻画AI影响的动态演进过程，未来可引入时变参数模型或面板门槛模型。" },
  ];

  limitations.forEach((l, i) => {
    slide.addText([
      { text: `▸ ${l.label}：`, options: { bold: true, color: C.blue, fontSize: 14 } },
      { text: l.desc, options: { color: C.text, fontSize: 13 } },
    ], {
      x: 0.8, y: 2.0 + i * 0.85, w: 5.3, h: 0.75,
      fontFace: FONT, margin: 0, lineSpacingMultiple: 1.35,
    });
  });

  // Future
  const rx = 6.7;
  slide.addShape(pres.shapes.RECTANGLE, { x: rx, y: 1.25, w: 5.9, h: 5.2, fill: { color: C.offWhite } });
  slide.addShape(pres.shapes.RECTANGLE, { x: rx, y: 1.25, w: 5.9, h: 0.06, fill: { color: C.gold } });
  slide.addText("未来展望", {
    x: rx + 0.3, y: 1.45, w: 5.3, h: 0.35,
    fontSize: 17, fontFace: FONT, color: C.text, bold: true, margin: 0,
  });

  slide.addText([
    { text: "▸ 构建\"宏观—中观—微观\"三层数据嵌套模型", options: { breakLine: true } },
    { text: "▸ 引入AI应用的具体技术类型，区分不同AI技术的影响差异", options: { breakLine: true } },
    { text: "▸ 开展国际比较研究，借鉴发达国家AI与就业协调经验", options: { breakLine: true } },
    { text: "▸ 采用断点回归、合成控制法等准实验方法强化因果推断", options: { breakLine: true } },
    { text: "▸ 探索AI对就业质量影响的空间溢出效应与网络效应", options: { breakLine: true } },
    { text: "▸ 开展典型案例追踪，通过质性研究揭示微观影响机理", options: { breakLine: true } },
    { text: "▸ 研究AI\"创造性破坏\"对就业结构的长期动态重塑过程", options: {} },
  ], {
    x: rx + 0.3, y: 2.0, w: 5.3, h: 4.3,
    fontSize: 13, fontFace: FONT, color: C.text, lineSpacingMultiple: 2.0, margin: 0,
  });

  footer(slide, 25);
})();

// ============================================================
// SLIDE 26: 致谢
// ============================================================
(() => {
  const slide = pres.addSlide();
  slide.background = { color: C.blueDark };

  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.3, h: 0.08, fill: { color: C.blue } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0.08, w: 13.3, h: 0.04, fill: { color: C.gold } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 7.38, w: 13.3, h: 0.04, fill: { color: C.gold } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 7.42, w: 13.3, h: 0.08, fill: { color: C.blue } });

  slide.addShape(pres.shapes.OVAL, { x: 10, y: 1, w: 4, h: 4, fill: { color: C.blue, transparency: 50 } });
  slide.addShape(pres.shapes.OVAL, { x: -1.5, y: 3, w: 3, h: 3, fill: { color: C.blue, transparency: 60 } });

  addLogo(slide);

  slide.addText("致 谢", {
    x: 1, y: 1.6, w: 11.3, h: 1,
    fontSize: 44, fontFace: FONT, color: C.white, bold: true, align: "center", margin: 0,
  });

  slide.addShape(pres.shapes.RECTANGLE, { x: 5.5, y: 2.75, w: 2.3, h: 0.03, fill: { color: C.gold } });

  slide.addText([
    { text: "衷心感谢导师在学术研究与论文写作中的悉心指导", options: { breakLine: true } },
    { text: "感谢答辩委员会各位专家拨冗审阅并提出宝贵意见", options: { breakLine: true } },
    { text: "感谢同门、同学在学术讨论与日常生活中的无私帮助", options: { breakLine: true } },
    { text: "感谢家人多年来的理解、支持与陪伴", options: {} },
  ], {
    x: 2, y: 3.1, w: 9.3, h: 2.5,
    fontSize: 16, fontFace: FONT, color: C.bluePale, align: "center",
    lineSpacingMultiple: 2.0, margin: 0,
  });

  slide.addText("敬请各位专家批评指正", {
    x: 2, y: 6.2, w: 9.3, h: 0.6,
    fontSize: 15, fontFace: FONT, color: C.gold, align: "center", margin: 0,
  });

  footer(slide, 26);
})();

// ============================================================
// Write
// ============================================================
pres.writeFile({ fileName: "d:/1master/VScode/输出/xy-ppt/答辩PPT_AI制造业就业质量_v4.pptx" })
  .then(() => {
    console.log("v3 PPT生成完成 — 共26页");
    console.log("新增：学校LOGO + 侧边导航 + 丰富数据");
  })
  .catch((err) => console.error("Error:", err));

const pptxgen = require("pptxgenjs");

const C = {
  navy: "1F4E79", darkNavy: "0D2E4F", blue: "2E75B6", lightBlue: "D6E4F0",
  lighterBlue: "EDF2F8", white: "FFFFFF", almostWhite: "F7F9FC", black: "1A1A1A",
  gray: "6B7B8D", lightGray: "E5E5E5", red: "C0392B", green: "1B8C4A", orange: "E67E22", accent: "4ECDC4",
};
const mkShadow = () => ({ type: "outer", color: "000000", blur: 4, offset: 2, angle: 135, opacity: 0.08 });

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "Candidate";
pres.title = "中国塑料回收再生行业——面试展示（2026版）";

// ====== SLIDE 1: COVER ======
{
  const s = pres.addSlide();
  s.background = { color: C.darkNavy };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.accent } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.8, y: 1.5, w: 0.06, h: 2.2, fill: { color: C.accent } });
  s.addText("中国塑料回收再生行业", { x: 1.2, y: 1.5, w: 8, h: 1.0, fontSize: 38, fontFace: "Microsoft YaHei", color: C.white, bold: true, margin: 0 });
  s.addText("数据洞察与价值呈现（2026版）", { x: 1.2, y: 2.5, w: 8, h: 0.6, fontSize: 22, fontFace: "Microsoft YaHei", color: C.accent, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 1.2, y: 3.4, w: 3.5, h: 0.02, fill: { color: C.blue } });
  s.addText("数据截至2026年6月 | 含2025年报 + 2026年上半年动态", { x: 1.2, y: 3.7, w: 8, h: 0.5, fontSize: 14, fontFace: "Microsoft YaHei", color: C.gray, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.4, w: 10, h: 0.225, fill: { color: C.blue } });
}

// ====== SLIDE 2: 2025 KPI CARDS ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("2025年度核心数据（2026年4月发布，最新！）", { x: 0.6, y: 0.25, w: 9, h: 0.6, fontSize: 28, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.85, w: 2.0, h: 0.04, fill: { color: C.blue } });

  const cards = [
    { num: "2,000", unit: "万吨", label: "废塑料回收量", sub: "首次突破2000万！+2.56%", color: C.navy },
    { num: "1,680", unit: "万吨", label: "再生塑料产量", sub: "同比+2.4%", color: C.blue },
    { num: "1,035", unit: "亿元", label: "回收价值", sub: "微增0.5%，价格承压", color: C.orange },
    { num: "32%", unit: "", label: "废塑料回收率", sub: "同比+1个百分点", color: C.green },
  ];
  var cw = 2.05, ch = 3.2, cg = 0.22, csx = 0.6;
  cards.forEach(function(c, i) {
    var x = csx + i * (cw + cg), y = 1.3;
    s.addShape(pres.shapes.RECTANGLE, { x: x, y: y, w: cw, h: ch, fill: { color: C.almostWhite }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: x, y: y, w: cw, h: 0.06, fill: { color: c.color } });
    s.addText(c.num, { x: x, y: y + 0.4, w: cw, h: 1.0, fontSize: 36, fontFace: "Arial", color: c.color, bold: true, align: "center", margin: 0 });
    if (c.unit) s.addText(c.unit, { x: x, y: y + 1.35, w: cw, h: 0.4, fontSize: 14, fontFace: "Microsoft YaHei", color: C.gray, align: "center", margin: 0 });
    s.addText(c.label, { x: x, y: y + 1.75, w: cw, h: 0.4, fontSize: 15, fontFace: "Microsoft YaHei", color: C.black, bold: true, align: "center", margin: 0 });
    s.addText(c.sub, { x: x, y: y + 2.3, w: cw, h: 0.4, fontSize: 11, fontFace: "Microsoft YaHei", color: C.gray, align: "center", margin: 0 });
  });
  s.addText([{ text: "核心判断：", options: { bold: true, color: C.navy } }, { text: "2025年废塑料回收量首次站上2,000万吨台阶。行业正从“规模扩张”向“质效提升”转型。", options: { color: C.black } }], { x: 0.6, y: 4.8, w: 8.8, h: 0.5, fontSize: 13, fontFace: "Microsoft YaHei", margin: 0 });
  s.addText("数据来源：中国物资再生协会《中国再生塑料行业发展报告（2025年度）》（2026年4月发布）", { x: 0.6, y: 5.25, w: 8.8, h: 0.3, fontSize: 9, fontFace: "Microsoft YaHei", color: C.gray, margin: 0 });
}

// ====== SLIDE 3: 双口径数据 + 回收品类 ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("“双口径”数据解读 & 回收品类结构", { x: 0.6, y: 0.25, w: 9, h: 0.6, fontSize: 26, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.8, w: 2.0, h: 0.04, fill: { color: C.blue } });

  // Two columns: left = dual caliber, right = pie chart
  // Left panel
  s.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 1.05, w: 4.5, h: 2.0, fill: { color: C.lighterBlue }, shadow: mkShadow() });
  s.addText("为何有两个不同的回收量数据？", { x: 0.6, y: 1.15, w: 4.1, h: 0.35, fontSize: 14, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addText([{ text: "CPRA 窄口径：2,000万吨\n", options: { bold: true, color: C.navy, breakLine: true } }, { text: "仅统计进入再生加工的生活源废塑料\n官方政策制定依据，回收率≈32%", options: { color: C.gray, breakLine: true, fontSize: 10 } }, { text: "\nCPRRA 宽口径：4,276万吨\n", options: { bold: true, color: C.blue, breakLine: true } }, { text: "含工业边角料+进口料等全量物理回收\n产业投资参考，理论回收率≈47%", options: { color: C.gray, fontSize: 10 } }], { x: 0.6, y: 1.55, w: 4.1, h: 1.4, fontSize: 11, fontFace: "Microsoft YaHei", color: C.black, margin: 0, lineSpacingMultiple: 1.2 });

  // Right: pie chart
  s.addChart(pres.charts.PIE, [{ name: "品类占比", labels: ["废PET", "废PP", "废PE", "其他"], values: [33, 21, 21, 25] }], {
    x: 5.1, y: 1.0, w: 4.5, h: 3.2, showPercent: true, showLegend: true, legendPos: "b", legendFontSize: 10,
    chartColors: [C.navy, C.blue, C.accent, C.gray], dataLabelColor: C.white, chartArea: { fill: { color: C.white } },
  });

  // Bottom
  s.addText([{ text: "关键洞察：", options: { bold: true, color: C.navy } }, { text: "PET瓶回收率近99%是行业标杆；PE膜类回收是最大难点与最大增量空间。面试时掌握两套口径，展现数据素养。", options: { color: C.black } }], { x: 0.4, y: 4.7, w: 9.2, h: 0.5, fontSize: 12, fontFace: "Microsoft YaHei", margin: 0 });
  s.addText("数据来源：CPRA 2025年度报告 / CPRRA & 国嘉基业《2026年中国塑料物理循环行业发展报告》", { x: 0.4, y: 5.25, w: 9, h: 0.3, fontSize: 9, fontFace: "Microsoft YaHei", color: C.gray, margin: 0 });
}

// ====== SLIDE 4: 2026 H1 DYNAMICS (NEW!) ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("2026年上半年动态：月度高频数据追踪", { x: 0.6, y: 0.2, w: 9, h: 0.6, fontSize: 26, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.75, w: 2.0, h: 0.04, fill: { color: C.blue } });

  // Timeline-style monthly cards
  var months = [
    { m: "1-2月", label: "春节淡季", desc: "交投清淡\n开工率低", color: C.gray },
    { m: "3月", label: "V型反弹!", desc: "新料暴涨\n价差7056元/吨", color: C.green },
    { m: "4月", label: "荣枯线", desc: "PRAOI=50%\n高位震荡", color: C.blue },
    { m: "5月", label: "跌破荣枯线", desc: "PRAOI=49.8%\n传统淡季", color: C.orange },
    { m: "6月", label: "低位震荡", desc: "淡季延续\n等待旺季", color: C.red },
  ];
  var mw = 1.7, mh = 1.5, mg = 0.18, msx = 0.5;
  months.forEach(function(mo, i) {
    var x = msx + i * (mw + mg), y = 1.05;
    s.addShape(pres.shapes.RECTANGLE, { x: x, y: y, w: mw, h: mh, fill: { color: C.almostWhite }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: x, y: y, w: mw, h: 0.05, fill: { color: mo.color } });
    s.addText(mo.m, { x: x, y: y + 0.1, w: mw, h: 0.3, fontSize: 14, fontFace: "Arial", color: mo.color, bold: true, align: "center", margin: 0 });
    s.addText(mo.label, { x: x, y: y + 0.45, w: mw, h: 0.3, fontSize: 13, fontFace: "Microsoft YaHei", color: C.black, bold: true, align: "center", margin: 0 });
    s.addText(mo.desc, { x: x + 0.1, y: y + 0.8, w: mw - 0.2, h: 0.6, fontSize: 10, fontFace: "Microsoft YaHei", color: C.gray, align: "center", margin: 0 });
  });

  // Key numbers row
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 2.85, w: 9.0, h: 0.02, fill: { color: C.lightGray } });

  var knums = [
    { n: "12.74%", l: "Q1价格指数涨幅", c: C.green },
    { n: "7,056元/吨", l: "3月新旧料价差极值", c: C.orange },
    { n: "63%", l: "5月样本企业开工率", c: C.blue },
    { n: "49.8", l: "5月PRAOI指数(荣枯线50)", c: C.red },
  ];
  var kw = 2.1, kg = 0.2, ksx = 0.5;
  knums.forEach(function(k, i) {
    var x = ksx + i * (kw + kg), y = 3.1;
    s.addShape(pres.shapes.RECTANGLE, { x: x, y: y, w: kw, h: 1.0, fill: { color: C.lighterBlue }, shadow: mkShadow() });
    s.addText(k.n, { x: x, y: y + 0.1, w: kw, h: 0.45, fontSize: 24, fontFace: "Arial", color: k.c, bold: true, align: "center", margin: 0 });
    s.addText(k.l, { x: x, y: y + 0.55, w: kw, h: 0.35, fontSize: 10, fontFace: "Microsoft YaHei", color: C.gray, align: "center", margin: 0 });
  });

  // Q2 outlook
  s.addText([{ text: "Q2展望：", options: { bold: true, color: C.navy } }, { text: "延续“两弱博弈”格局（供给毛料偏紧 + 需求淡季偏弱），价格区间震荡为主。中东局势走向为最大不确定性因素。", options: { color: C.black } }], { x: 0.5, y: 4.45, w: 9.0, h: 0.45, fontSize: 12, fontFace: "Microsoft YaHei", margin: 0 });
  s.addText("数据来源：中国物资再生协会PRAOI指数 / 金联创 / 卓创资讯 / 隆众资讯（2026年5-6月发布）", { x: 0.5, y: 5.25, w: 9, h: 0.3, fontSize: 9, fontFace: "Microsoft YaHei", color: C.gray, margin: 0 });
}

// ====== SLIDE 5: POLICY TIMELINE ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("政策全景：从“十四五”到“十五五”", { x: 0.6, y: 0.25, w: 9, h: 0.6, fontSize: 28, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.85, w: 2.0, h: 0.04, fill: { color: C.blue } });
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 2.0, w: 8.4, h: 0, line: { color: C.blue, width: 3 } });

  var evs = [
    { yr: "2021", t: "十四五行动方案", d: "全链条治理", s: 5, y: 1.15 },
    { yr: "2023", t: "限塑令一阶段收官", d: "一次性塑料管控", s: 4, y: 2.55 },
    { yr: "2024", t: "15项国标发布", d: "标准化提速", s: 5, y: 1.15 },
    { yr: "2025", t: "再生材料行动方案", d: "2030年产量目标", s: 5, y: 2.55 },
    { yr: "2026.2", t: "11项设计国标实施", d: "可回收设计指南", s: 5, y: 1.15 },
    { yr: "2026+", t: "十五五：强制×EPR", d: "从鼓励到强制", s: 4, y: 2.55 },
  ];
  var nw = 1.55, nh = 1.3, ng = 0.12, nsw = (9.1 - (evs.length * nw + (evs.length - 1) * ng)) / 2;
  evs.forEach(function(ev, i) {
    var x = nsw + i * (nw + ng), isUp = ev.y < 1.8, connY = isUp ? (ev.y + nh) : ev.y;
    s.addShape(pres.shapes.LINE, { x: x + nw / 2, y: 2.0, w: 0, h: isUp ? (connY - 2.0) : (2.0 - connY), line: { color: C.lightGray, width: 1.5, dashType: "dash" } });
    s.addShape(pres.shapes.OVAL, { x: x + nw / 2 - 0.08, y: 1.92, w: 0.16, h: 0.16, fill: { color: C.blue } });
    s.addShape(pres.shapes.RECTANGLE, { x: x, y: ev.y, w: nw, h: nh, fill: { color: C.lighterBlue }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: x, y: ev.y, w: nw, h: 0.05, fill: { color: C.blue } });
    s.addText(ev.yr, { x: x, y: ev.y + 0.08, w: nw, h: 0.25, fontSize: 13, fontFace: "Arial", color: C.navy, bold: true, align: "center", margin: 0 });
    s.addText(ev.t, { x: x + 0.08, y: ev.y + 0.35, w: nw - 0.16, h: 0.45, fontSize: 10, fontFace: "Microsoft YaHei", color: C.black, bold: true, align: "center", margin: 0 });
    s.addText(ev.d, { x: x + 0.08, y: ev.y + 0.78, w: nw - 0.16, h: 0.35, fontSize: 9, fontFace: "Microsoft YaHei", color: C.gray, align: "center", margin: 0 });
    s.addText("★".repeat(ev.s) + "☆".repeat(5 - ev.s), { x: x, y: ev.y + nh - 0.15, w: nw, h: 0.14, fontSize: 7, fontFace: "Arial", color: C.orange, align: "center", margin: 0 });
  });
  s.addText([{ text: "关键信号：", options: { bold: true, color: C.navy } }, { text: "2026年2月11项国标正式实施，标志着行业从“后端治理”走向“前端设计”引领。十五五“强制使用”制度蓄势待发。", options: { color: C.black } }], { x: 0.6, y: 4.4, w: 8.8, h: 0.5, fontSize: 12, fontFace: "Microsoft YaHei", margin: 0 });
}

// ====== SLIDE 6: TECH + CHEMICAL RECYCLING ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("技术变革：化学回收从实验室走向产业化", { x: 0.6, y: 0.25, w: 9, h: 0.6, fontSize: 28, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.85, w: 2.0, h: 0.04, fill: { color: C.blue } });

  // Left: Physical
  s.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 1.15, w: 4.3, h: 2.2, fill: { color: C.lighterBlue } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 1.15, w: 4.3, h: 0.06, fill: { color: C.blue } });
  s.addText("物理回收（机械回收）", { x: 0.6, y: 1.3, w: 3.9, h: 0.35, fontSize: 15, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addText([{ text: ">99%产量占比，绝对主力", options: { breakLine: true, bullet: true } }, { text: "AI分选精度达99.5%", options: { breakLine: true, bullet: true } }, { text: "碳排放最低、成本可控", options: { breakLine: true, bullet: true } }, { text: "局限：降级利用为主", options: { breakLine: true, bullet: true } }, { text: "2026H1开工率63%", options: { bullet: true } }], { x: 0.6, y: 1.75, w: 3.9, h: 1.5, fontSize: 11, fontFace: "Microsoft YaHei", color: C.black, margin: 0, paraSpaceAfter: 5 });

  // Right: Chemical
  s.addShape(pres.shapes.RECTANGLE, { x: 5.0, y: 1.15, w: 4.5, h: 2.2, fill: { color: C.white }, line: { color: C.accent, width: 2 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 5.0, y: 1.15, w: 4.5, h: 0.06, fill: { color: C.accent } });
  s.addText("化学回收（热裂解/解聚）", { x: 5.2, y: 1.3, w: 4.1, h: 0.35, fontSize: 15, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addText([{ text: "2025年新增产能40-50万吨/年", options: { breakLine: true, bullet: true } }, { text: "惠城环保20万吨“一步法”投产", options: { breakLine: true, bullet: true } }, { text: "可产出食品接触级原生等效材料", options: { breakLine: true, bullet: true } }, { text: "2026：万凯×Carbios酶法5万吨启动", options: { breakLine: true, bullet: true } }, { text: "全球超40座热解/醇解装置在建", options: { bullet: true } }], { x: 5.2, y: 1.75, w: 4.1, h: 1.5, fontSize: 11, fontFace: "Microsoft YaHei", color: C.black, margin: 0, paraSpaceAfter: 5 });

  // Bottom table
  s.addText("2025-2026年化学回收重点投产/在建项目", { x: 0.4, y: 3.5, w: 9, h: 0.3, fontSize: 13, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  var tblHeader = [
    { text: "企业/项目", options: { fill: { color: C.navy }, color: C.white, bold: true, fontSize: 9, fontFace: "Microsoft YaHei" } },
    { text: "产能", options: { fill: { color: C.navy }, color: C.white, bold: true, fontSize: 9, fontFace: "Microsoft YaHei" } },
    { text: "技术路线", options: { fill: { color: C.navy }, color: C.white, bold: true, fontSize: 9, fontFace: "Microsoft YaHei" } },
    { text: "状态", options: { fill: { color: C.navy }, color: C.white, bold: true, fontSize: 9, fontFace: "Microsoft YaHei" } },
  ];
  var co = { fontSize: 9, fontFace: "Microsoft YaHei", color: C.black };
  var rows = [
    [{ text: "惠城环保（广东揭阳）", options: co }, { text: "20万吨/年", options: co }, { text: "一步法催化裂解", options: co }, { text: "已投产", options: { ...co, color: C.green, bold: true } }],
    [{ text: "中石化塔河炼化（新疆）", options: co }, { text: "3.5万吨/年", options: co }, { text: "RDC连续热裂解", options: co }, { text: "2025年底投产", options: co }],
    [{ text: "万凯新材×Carbios", options: co }, { text: "5万吨/年", options: co }, { text: "酶法解聚PET", options: co }, { text: "2026年启动", options: { ...co, color: C.blue, bold: true } }],
    [{ text: "汉能清源（山东）", options: co }, { text: "3万吨/年", options: co }, { text: "霍尼韦尔UpCycle", options: co }, { text: "在建", options: co }],
  ];
  s.addTable([tblHeader, ...rows], { x: 0.4, y: 3.85, w: 9.1, colW: [2.8, 1.6, 2.5, 1.7], border: { pt: 0.5, color: C.lightGray }, rowH: [0.28, 0.28, 0.28, 0.28, 0.28], autoPage: false });
}

// ====== SLIDE 7: CBAM ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("碳关税：倒逼低碳转型的最大外部驱动力", { x: 0.6, y: 0.25, w: 9, h: 0.6, fontSize: 28, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.85, w: 2.0, h: 0.04, fill: { color: C.blue } });

  // Left timeline
  var steps = [
    { p: "过渡期", t: "2023.10起", d: "仅报告碳排放数据" },
    { p: "正式征税", t: "2026.1.1", d: "6大行业（钢铁/铝/水泥/化肥/氢/电力）" },
    { p: "扩展至塑料", t: "预计2027+", d: "CN39章聚合物纳入" },
  ];
  steps.forEach(function(st, i) {
    var y = 1.15 + i * 0.8;
    s.addShape(pres.shapes.OVAL, { x: 0.7, y: y + 0.05, w: 0.18, h: 0.18, fill: { color: i === 0 ? C.gray : i === 1 ? C.orange : C.red } });
    if (i < 2) s.addShape(pres.shapes.LINE, { x: 0.78, y: y + 0.26, w: 0, h: 0.52, line: { color: C.lightGray, width: 1.5 } });
    s.addText(st.p + "  |  " + st.t, { x: 1.1, y: y, w: 4.2, h: 0.3, fontSize: 12, fontFace: "Microsoft YaHei", color: i === 0 ? C.gray : i === 1 ? C.orange : C.red, bold: true, margin: 0 });
    s.addText(st.d, { x: 1.1, y: y + 0.3, w: 4.2, h: 0.25, fontSize: 10, fontFace: "Microsoft YaHei", color: C.gray, margin: 0 });
  });

  // Right comparison boxes
  s.addShape(pres.shapes.RECTANGLE, { x: 5.3, y: 1.15, w: 4.2, h: 1.2, fill: { color: C.lighterBlue }, shadow: mkShadow() });
  s.addText("碳价差距 8-9 倍", { x: 5.5, y: 1.2, w: 3.8, h: 0.3, fontSize: 15, fontFace: "Microsoft YaHei", color: C.red, bold: true, align: "center", margin: 0 });
  s.addText([{ text: "EU ETS：80-90 €/吨 CO₂\n", options: { bold: true, color: C.navy, breakLine: true } }, { text: "中国碳市场：约 81 ¥/吨（≈10€）", options: { bold: true, color: C.blue } }], { x: 5.5, y: 1.55, w: 3.8, h: 0.7, fontSize: 12, fontFace: "Microsoft YaHei", color: C.black, align: "center", margin: 0 });

  s.addShape(pres.shapes.RECTANGLE, { x: 5.3, y: 2.65, w: 4.2, h: 1.3, fill: { color: C.white }, line: { color: C.green, width: 2 } });
  s.addText("再生塑料的低碳机遇", { x: 5.5, y: 2.7, w: 3.8, h: 0.3, fontSize: 13, fontFace: "Microsoft YaHei", color: C.green, bold: true, margin: 0 });
  s.addText([{ text: "碳足迹比原生塑料降低 84%+", options: { breakLine: true, bullet: true } }, { text: "欧盟强制电子电器含30%再生塑料", options: { breakLine: true, bullet: true } }, { text: "高品质再生料=绿色贸易通行证", options: { bullet: true } }], { x: 5.5, y: 3.05, w: 3.8, h: 0.8, fontSize: 10, fontFace: "Microsoft YaHei", color: C.black, margin: 0, paraSpaceAfter: 2 });

  // Bottom
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 4.25, w: 9.0, h: 0.02, fill: { color: C.lightGray } });
  s.addText([{ text: "战略判断：", options: { bold: true, color: C.navy } }, { text: "CBAM是倒逼中国塑料行业从“低成本制造”向“低碳制造”转型的催化剂。再生塑料的低碳优势使其成为规避碳关税的核心路径。", options: { color: C.black } }], { x: 0.5, y: 4.35, w: 9.0, h: 0.5, fontSize: 12, fontFace: "Microsoft YaHei", margin: 0 });
}

// ====== SLIDE 8: COMPETITIVE LANDSCAPE (UPDATED) ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("竞争格局：谁在领跑？（含2026年H1动态）", { x: 0.6, y: 0.25, w: 9, h: 0.6, fontSize: 26, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.85, w: 2.0, h: 0.04, fill: { color: C.blue } });

  var cos = [
    { n: "英科再生", cd: "688087", t: "再生塑料龙头", tc: C.navy, d: "700+专利，全球化布局\n越南/马来基地持续扩产\n进入特斯拉供应链", x: 0.4, y: 1.15 },
    { n: "金发科技", cd: "600143", t: "亚太最大改性塑料", tc: C.blue, d: "全品类覆盖，物理+化学双路线\n2026年Q1再生料占比持续提升\n与比亚迪合作车用再生料", x: 3.55, y: 1.15 },
    { n: "惠城环保", cd: "300779", t: "全球首创“一步法”", tc: C.orange, d: "20万吨催化裂解装置已投产\n2026年CPDCC技术入选青岛推广目录\n中国化学回收技术标杆", x: 6.7, y: 1.15 },
    { n: "万凯新材", cd: "—", t: "酶法回收PET新势力", tc: C.accent, d: "×法国Carbios合资5万吨/年\n2026年工厂注册落地\n生物酶法低能耗解聚路线", x: 0.4, y: 3.2 },
    { n: "三联虹普", cd: "300384", t: "食品级rPET技术装备", tc: C.green, d: "控股瑞士Polymetrix\n“瓶到瓶”端到端解决方案\n受益化学回收产业化提速", x: 3.55, y: 3.2 },
  ];
  var cw = 2.95, chd = 1.65;
  cos.forEach(function(co) {
    s.addShape(pres.shapes.RECTANGLE, { x: co.x, y: co.y, w: cw, h: chd, fill: { color: C.almostWhite }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: co.x, y: co.y, w: cw, h: 0.05, fill: { color: co.tc } });
    s.addText([{ text: co.n + "  ", options: { bold: true, color: C.navy, fontSize: 13 } }, { text: co.cd, options: { color: C.gray, fontSize: 8 } }], { x: co.x + 0.15, y: co.y + 0.1, w: cw - 0.3, h: 0.28, fontFace: "Microsoft YaHei", margin: 0 });
    s.addText(co.t, { x: co.x + 0.15, y: co.y + 0.4, w: cw - 0.3, h: 0.2, fontSize: 8, fontFace: "Microsoft YaHei", color: co.tc, bold: true, margin: 0 });
    s.addText(co.d, { x: co.x + 0.15, y: co.y + 0.65, w: cw - 0.3, h: 0.9, fontSize: 9, fontFace: "Microsoft YaHei", color: C.black, margin: 0, lineSpacingMultiple: 1.15 });
  });
  // Industry structure box
  s.addShape(pres.shapes.RECTANGLE, { x: 6.7, y: 3.2, w: 2.95, h: 1.65, fill: { color: C.navy } });
  s.addText("行业格局", { x: 6.85, y: 3.3, w: 2.6, h: 0.3, fontSize: 14, fontFace: "Microsoft YaHei", color: C.white, bold: true, margin: 0 });
  s.addText([{ text: "前十大市占率约30%", options: { breakLine: true, bullet: true } }, { text: "~15%落后产能面临淘汰", options: { breakLine: true, bullet: true } }, { text: "央企百亿级入场整合", options: { breakLine: true, bullet: true } }, { text: "酶法回收新势力崛起", options: { bullet: true } }], { x: 6.85, y: 3.65, w: 2.6, h: 1.0, fontSize: 10, fontFace: "Microsoft YaHei", color: C.white, margin: 0, paraSpaceAfter: 3 });
}

// ====== SLIDE 9: PAIN POINTS ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("行业痛点与破局方向", { x: 0.6, y: 0.25, w: 9, h: 0.6, fontSize: 28, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.85, w: 2.0, h: 0.04, fill: { color: C.blue } });

  var pains = [{ t: "回收率瓶颈32%", d: "年近4,000万吨填埋/焚烧" }, { t: "低值塑料经济性差", d: "膜类回收成本>再生价值" }, { t: "标准体系待完善", d: "碳足迹核算标准刚起步" }, { t: "2026新压力", d: "5月PRAOI跌破荣枯线" }];
  var sols = [{ t: "强制使用制度", d: "包装/汽车/电子电器" }, { t: "碳足迹标准化", d: "碳减排→经济价值" }, { t: "化学回收产业化", d: "覆盖低值/混合塑料" }, { t: "两网融合+数字化", d: "物联网+区块链追溯" }];

  s.addText("行业痛点", { x: 0.6, y: 1.05, w: 3.8, h: 0.3, fontSize: 15, fontFace: "Microsoft YaHei", color: C.red, bold: true, margin: 0 });
  pains.forEach(function(p, i) {
    var y = 1.45 + i * 0.8;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: y, w: 3.8, h: 0.65, fill: { color: "FFF5F5" }, line: { color: "F5C6C6", width: 1 } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: y, w: 0.06, h: 0.65, fill: { color: C.red } });
    s.addText(p.t, { x: 0.85, y: y + 0.05, w: 3.3, h: 0.25, fontSize: 12, fontFace: "Microsoft YaHei", color: C.red, bold: true, margin: 0 });
    s.addText(p.d, { x: 0.85, y: y + 0.32, w: 3.3, h: 0.25, fontSize: 9, fontFace: "Microsoft YaHei", color: C.gray, margin: 0 });
  });

  s.addText("破局方向", { x: 5.5, y: 1.05, w: 3.8, h: 0.3, fontSize: 15, fontFace: "Microsoft YaHei", color: C.green, bold: true, margin: 0 });
  sols.forEach(function(sl, i) {
    var y = 1.45 + i * 0.8;
    s.addShape(pres.shapes.RECTANGLE, { x: 5.5, y: y, w: 3.8, h: 0.65, fill: { color: "F0FAF4" }, line: { color: "B7E4CF", width: 1 } });
    s.addShape(pres.shapes.RECTANGLE, { x: 5.5, y: y, w: 0.06, h: 0.65, fill: { color: C.green } });
    s.addText(sl.t, { x: 5.75, y: y + 0.05, w: 3.3, h: 0.25, fontSize: 12, fontFace: "Microsoft YaHei", color: C.green, bold: true, margin: 0 });
    s.addText(sl.d, { x: 5.75, y: y + 0.32, w: 3.3, h: 0.25, fontSize: 9, fontFace: "Microsoft YaHei", color: C.gray, margin: 0 });
  });

  for (var i = 0; i < 4; i++) { var y = 1.45 + i * 0.8 + 0.15; s.addText("→", { x: 4.5, y: y, w: 0.8, h: 0.3, fontSize: 20, fontFace: "Arial", color: C.blue, bold: true, align: "center", margin: 0 }); }
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 4.65, w: 9.0, h: 0.02, fill: { color: C.lightGray } });
  s.addText("破局关键：需求拉动（强制使用）+ 技术推动（化学回收）+ 制度保障（碳足迹标准化+EPR）", { x: 0.5, y: 4.75, w: 9.0, h: 0.4, fontSize: 13, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
}

// ====== SLIDE 10: MY CAPABILITIES ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("能力匹配：为什么我能胜任这个岗位", { x: 0.6, y: 0.25, w: 9, h: 0.6, fontSize: 28, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.85, w: 2.0, h: 0.04, fill: { color: C.blue } });

  var caps = [
    { n: "01", icon: "🔬", t: "高分子材料专业背景", d: "理解塑料材质特性与再生工艺\n能看懂技术路线，能判断数据质量\n专业知识让调研方案更精准", c: C.navy },
    { n: "02", icon: "📊", t: "全栈数据分析能力", d: "Excel Power Query + SPSS 统计分析\nArcGIS 空间可视化 + R 语言建模\n从调研设计到数据建模全栈覆盖", c: C.blue },
    { n: "03", icon: "📝", t: "专业报告撰写能力", d: "8步调研方法论（方案→问卷→分析→报告）\n结构化写作 + 数据可视化\n为协会年度报告提供直接产出", c: C.accent },
    { n: "04", icon: "🔍", t: "政策跟踪研究能力", d: "熟悉CBAM/PPWR/国内政策体系\n能撰写政策简报与行业影响分析\n持续跟踪“十五五”政策动向", c: C.green },
  ];
  var cpw = 4.2, cph = 1.5;
  caps.forEach(function(cap, i) {
    var x = i % 2 === 0 ? 0.5 : 5.1, y = 1.2 + Math.floor(i / 2) * 1.7;
    s.addShape(pres.shapes.RECTANGLE, { x: x, y: y, w: cpw, h: cph, fill: { color: C.lighterBlue }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: x, y: y, w: 0.06, h: cph, fill: { color: cap.c } });
    s.addText(cap.n, { x: x + 0.2, y: y + 0.15, w: 0.5, h: 0.45, fontSize: 28, fontFace: "Arial", color: cap.c, bold: true, margin: 0 });
    s.addText(cap.icon, { x: x + 0.7, y: y + 0.15, w: 0.5, h: 0.45, fontSize: 22, margin: 0 });
    s.addText(cap.t, { x: x + 1.3, y: y + 0.15, w: 2.6, h: 0.4, fontSize: 15, fontFace: "Microsoft YaHei", color: cap.c, bold: true, margin: 0 });
    s.addText(cap.d, { x: x + 0.3, y: y + 0.7, w: 3.6, h: 0.7, fontSize: 10, fontFace: "Microsoft YaHei", color: C.black, margin: 0, lineSpacingMultiple: 1.3 });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 4.85, w: 9.0, h: 0.02, fill: { color: C.lightGray } });
  s.addText("个人标签：高分子材料×统计学 复合背景 · 掌握年报+高频双维数据分析 · 行业理解深厚", { x: 0.5, y: 4.95, w: 9.0, h: 0.45, fontSize: 13, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
}

// ====== SLIDE 11: CONTRIBUTION ======
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("我能为协会做什么", { x: 0.6, y: 0.25, w: 9, h: 0.6, fontSize: 28, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.85, w: 2.0, h: 0.04, fill: { color: C.blue } });

  var contrs = [
    { icon: "📊", t: "行业数据库与可视化平台", tools: "Excel + R Shiny + ArcGIS", d: "构建产生-回收-再生-应用全链条数据库\n交互式数据看板，服务年度报告与政策建议" },
    { icon: "📋", t: "年度调研方案设计与执行", tools: "问卷设计 + SPSS + 报告撰写", d: "科学抽样+量表设计+统计分析\n产出产能/价格/技术/痛点多维度年度报告" },
    { icon: "📰", t: "政策动态跟踪与深度解读", tools: "EU CBAM / PPWR / 国内政策", d: "追踪2026年国内外政策动向\n提供政策简报与行业影响分析" },
    { icon: "🔬", t: "专题深度研究与趋势预测", tools: "碳足迹核算 / 化学回收 / ARIMA预测", d: "R语言ARIMA时间序列预测2026-2030趋势\n聚焦前沿课题，输出高质量专题报告" },
  ];
  contrs.forEach(function(ct, i) {
    var y = 1.1 + i * 1.05;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: y, w: 9.0, h: 0.85, fill: { color: C.almostWhite }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: y, w: 0.07, h: 0.85, fill: { color: C.blue } });
    s.addText(ct.icon, { x: 0.8, y: y + 0.08, w: 0.6, h: 0.7, fontSize: 26, margin: 0, align: "center", valign: "middle" });
    s.addText(ct.t, { x: 1.6, y: y + 0.05, w: 3.8, h: 0.3, fontSize: 14, fontFace: "Microsoft YaHei", color: C.navy, bold: true, margin: 0 });
    s.addShape(pres.shapes.RECTANGLE, { x: 1.6, y: y + 0.38, w: 3.2, h: 0.2, fill: { color: C.blue } });
    s.addText(ct.tools, { x: 1.7, y: y + 0.38, w: 3.0, h: 0.2, fontSize: 7, fontFace: "Microsoft YaHei", color: C.white, margin: 0 });
    s.addText(ct.d, { x: 5.6, y: y + 0.05, w: 3.7, h: 0.7, fontSize: 11, fontFace: "Microsoft YaHei", color: C.black, margin: 0, lineSpacingMultiple: 1.3 });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 5.0, w: 9.0, h: 0.4, fill: { color: C.navy } });
  s.addText("高分子×统计学复合背景 · 年报+高频双维数据分析 · 为协会贡献数据力量", { x: 0.5, y: 5.0, w: 9.0, h: 0.4, fontSize: 14, fontFace: "Microsoft YaHei", color: C.white, bold: true, align: "center", valign: "middle", margin: 0 });
}

// ====== SLIDE 12: THANK YOU ======
{
  const s = pres.addSlide();
  s.background = { color: C.darkNavy };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.accent } });
  s.addText("感谢聆听", { x: 1, y: 1.5, w: 8, h: 1.0, fontSize: 44, fontFace: "Microsoft YaHei", color: C.white, bold: true, align: "center", margin: 0 });
  s.addText("期待为中国塑料循环利用事业贡献力量", { x: 1, y: 2.6, w: 8, h: 0.6, fontSize: 20, fontFace: "Microsoft YaHei", color: C.accent, align: "center", margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 3.5, y: 3.4, w: 3.0, h: 0.02, fill: { color: C.blue } });
  s.addText("2025年报 + 2026上半年动态 · 数据截至2026年6月", { x: 1, y: 3.7, w: 8, h: 0.5, fontSize: 14, fontFace: "Microsoft YaHei", color: C.gray, align: "center", margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.4, w: 10, h: 0.225, fill: { color: C.blue } });
}

pres.writeFile({ fileName: "d:/面试/中国合成树脂协会/面试展示-塑料回收再生行业分析_v2.pptx" }).then(function() {
  console.log("PPT updated successfully!");
});

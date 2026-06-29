const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat,
  TableOfContents, HeadingLevel, BorderStyle, WidthType, ShadingType,
  PageNumber, PageBreak
} = require("docx");

const BLUE_DARK = "1F4E79", BLUE_MID = "2E75B6", BLUE_LIGHT = "D6E4F0", GRAY_LIGHT = "F2F2F2";
const WHITE = "FFFFFF", BLACK = "000000", GRAY_TEXT = "666666", RED = "C0392B", GREEN = "1B8C4A";

const pageWidth = 11906, pageHeight = 16838;
const border = { style: BorderStyle.SINGLE, size: 1, color: "BBBBBB" };
const borders = { top: border, bottom: border, left: border, right: border };

function heading1(t) { return new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 360, after: 200 }, children: [new TextRun({ text: t, font: "SimHei", size: 32, bold: true, color: BLUE_DARK })] }); }
function heading2(t) { return new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 160 }, children: [new TextRun({ text: t, font: "SimHei", size: 28, bold: true, color: BLUE_MID })] }); }
function heading3(t) { return new Paragraph({ heading: HeadingLevel.HEADING_3, spacing: { before: 200, after: 120 }, children: [new TextRun({ text: t, font: "SimHei", size: 24, bold: true, color: BLUE_MID })] }); }
function body(t) { return new Paragraph({ spacing: { after: 120, line: 360 }, indent: { firstLine: 480 }, children: [new TextRun({ text: t, font: "SimSun", size: 24, color: BLACK })] }); }
function bodyBold(label, text) { return new Paragraph({ spacing: { after: 120, line: 360 }, indent: { firstLine: 480 }, children: [{ text: label, options: { bold: true, font: "SimSun", size: 24, color: BLUE_DARK } }, { text, options: { font: "SimSun", size: 24, color: BLACK } }] }); }
function bullet(t, lv) { return new Paragraph({ numbering: { reference: "bullets", level: lv || 0 }, spacing: { after: 80, line: 340 }, children: [new TextRun({ text: t, font: "SimSun", size: 24 })] }); }
function pageBreak() { return new Paragraph({ children: [new PageBreak()] }); }
function spacer(h) { return new Paragraph({ spacing: { after: h || 200 }, children: [] }); }

function headerCell(text, width) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA }, shading: { fill: BLUE_DARK, type: ShadingType.CLEAR }, verticalAlign: "center", margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ spacing: { after: 0, line: 300 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text, font: "SimSun", size: 20, bold: true, color: WHITE })] })] });
}
function dataCell(text, width, opts) {
  opts = opts || {};
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA }, shading: opts.gray ? { fill: GRAY_LIGHT, type: ShadingType.CLEAR } : undefined, verticalAlign: "center", margins: { top: 50, bottom: 50, left: 80, right: 80 }, children: [new Paragraph({ spacing: { after: 0, line: 300 }, alignment: opts.center ? AlignmentType.CENTER : AlignmentType.LEFT, children: [new TextRun({ text, font: "SimSun", size: 20, color: opts.color || BLACK, bold: !!opts.bold })] })] });
}
function makeTable(headers, rows, colWidths) {
  var total = colWidths.reduce(function(a, b) { return a + b; }, 0);
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: colWidths, rows: [new TableRow({ children: headers.map(function(h, i) { return headerCell(h, colWidths[i]); }) })].concat(rows.map(function(row, ri) { return new TableRow({ children: row.map(function(cell, ci) { return dataCell(cell, colWidths[ci], { gray: ri % 2 === 1, center: ci > 0 }); }) }); })) });
}

// Shared header/footer helpers to avoid deep nesting
var pgConf = { page: { size: { width: pageWidth, height: pageHeight }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } };
function mkHeader() { return new Header({ children: [new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: BLUE_MID, space: 4 } }, children: [new TextRun({ text: "中国塑料回收再生行业深度研究报告（2026版）", font: "SimSun", size: 18, color: GRAY_TEXT })] })] }); }
function mkFooter() { return new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, border: { top: { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC", space: 4 } }, children: [new TextRun({ text: "第 ", font: "SimSun", size: 18, color: GRAY_TEXT }), new TextRun({ children: [PageNumber.CURRENT], font: "SimSun", size: 18, color: GRAY_TEXT }), new TextRun({ text: " 页", font: "SimSun", size: 18, color: GRAY_TEXT })] })] }); }
function mkSection(children) { return { properties: pgConf, headers: { default: mkHeader() }, footers: { default: mkFooter() }, children: children }; }

var doc = new Document({
  styles: { default: { document: { run: { font: "SimSun", size: 24 } } }, paragraphStyles: [
    { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 32, bold: true, font: "SimHei", color: BLUE_DARK }, paragraph: { spacing: { before: 360, after: 200 }, outlineLevel: 0 } },
    { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 28, bold: true, font: "SimHei", color: BLUE_MID }, paragraph: { spacing: { before: 240, after: 160 }, outlineLevel: 1 } },
    { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 24, bold: true, font: "SimHei", color: BLUE_MID }, paragraph: { spacing: { before: 200, after: 120 }, outlineLevel: 2 } },
  ]},
  numbering: { config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }, { level: 1, format: LevelFormat.BULLET, text: "◦", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }] },
  ]},
  sections: [
    // ====== COVER ======
    { properties: { page: { size: { width: pageWidth, height: pageHeight }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } }, children: [
      spacer(2400),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 }, children: [new TextRun({ text: "中国塑料回收再生行业", font: "SimHei", size: 52, bold: true, color: BLUE_DARK })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [new TextRun({ text: "深度研究报告", font: "SimHei", size: 52, bold: true, color: BLUE_DARK })] }),
      spacer(200),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 100 }, border: { top: { style: BorderStyle.SINGLE, size: 6, color: BLUE_MID, space: 8 } }, children: [new TextRun({ text: "（2026版 —— 数据截至2026年6月）", font: "SimHei", size: 28, color: BLUE_MID })] }),
      spacer(100),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "——基于多维数据的行业全景分析", font: "SimSun", size: 28, color: GRAY_TEXT })] }),
      spacer(1600),
      new Paragraph({ alignment: AlignmentType.CENTER, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: BLUE_MID, space: 1 } }, spacing: { after: 300 }, children: [] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 }, children: [new TextRun({ text: "2026年6月", font: "SimSun", size: 26, color: GRAY_TEXT })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 }, children: [new TextRun({ text: "应聘岗位：行业数据分析与政策研究", font: "SimSun", size: 24, color: GRAY_TEXT })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 }, children: [new TextRun({ text: "数据截至：2026年6月 | 含2025年报 + 2026年上半年动态", font: "SimSun", size: 20, color: GRAY_TEXT })] }),
    ]},
    // ====== TOC ======
    mkSection([
      heading1("目  录"), spacer(200),
      new TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-3" }),
    ]),
    // ====== CHAPTER 1: 2025年度核心数据 ======
    mkSection([
      heading1("第一章  行业规模与核心数据（2025年度）"),
      spacer(100),
      heading2("1.1 中国废塑料产生与回收现状"),
      body("根据中国物资再生协会再生塑料分会（CPRA）于2026年4月发布的《中国再生塑料行业发展报告（2025年度）》，2025年中国废塑料回收量首次突破2,000万吨大关，行业延续稳步增长态势。以下为2023-2025三年核心数据对比："),
      spacer(60),
      makeTable(["指标", "2023年", "2024年", "2025年（最新）", "同比变化（2025 vs 2024）"], [
        ["废塑料产生量", "约6,000万吨", "约6,200万吨", "约6,300万吨", "+1.6%"],
        ["废塑料回收量", "1,900万吨", "1,950万吨", "2,000万吨", "+2.56%"],
        ["废塑料回收率", "约31%", "约31%", "约32%", "+1个百分点"],
        ["再生塑料产量", "1,600万吨", "1,640万吨", "1,680万吨", "+2.4%"],
        ["回收价值", "约1,050亿元", "约1,030亿元", "约1,035亿元", "+0.5%"],
      ], [1900, 1800, 1800, 2000, 1800]),
      spacer(100),
      bodyBold("★ 核心发现：", "2025年废塑料回收量首次站上2,000万吨台阶（同比+2.56%），再生塑料产量增至1,680万吨（同比+2.4%）。但回收价值仅微增至1,035亿元，再生料价格持续承压，行业仍处于<<量增价稳>>的结构调整期。PET瓶包、包装膜、家电及汽车拆解塑料为核心回收品类，占比超60%。"),
      spacer(100),
      heading2("1.2 <<双口径>>数据解读"),
      body("值得注意的是，行业存在两套统计口径，数据差异较大："),
      spacer(40),
      makeTable(["统计口径", "发布机构", "2025年回收量", "回收率", "说明"], [
        ["官方口径（窄口径）", "中国物资再生协会（CPRA）", "2,000万吨", "约32%", "仅统计进入再生加工环节的废塑料"],
        ["物理循环口径（宽口径）", "CPRRA / 国嘉基业", "4,276万吨", "约47%", "含工业边角料、进口料等全部物理回收"],
      ], [1800, 2000, 1600, 1200, 2400]),
      spacer(80),
      body("两套数据各有适用场景：CPRA窄口径数据适合衡量<<生活源废塑料>>回收水平，是官方政策制定的依据；CPRRA宽口径数据适合衡量行业<<全量物理循环>>能力，是产业投资参考。本报告以CPRA官方数据为主要依据，同时标注CPRRA宽口径数据供参考。"),
      spacer(80),
      heading2("1.3 2026年展望"),
      body("综合2026年上半年行业运行数据（详见第二章），预判2026年全年度："),
      bullet("废塑料回收量预计2,050-2,100万吨（增速2.5%-5%），连续突破2,000万吨"),
      bullet("化学回收新增产能继续释放，规模化混合废塑料催化裂解项目进入运营验证期"),
      bullet("欧盟强制再生料添加比例政策全面落地，出口导向型企业对高品质再生料需求激增"),
      bullet("行业从<<规模扩张>>向<<质效提升>>转型，食品接触级/汽车级再生料渗透率预计突破15%"),
      pageBreak(),
      // ====== CHAPTER 2: 2026年上半年动态（新增） ======
      heading1("第二章  2026年上半年行业动态（最新高频数据）"),
      spacer(100),
      heading2("2.1 行业运行综合指数（PRAOI）"),
      body("中国物资再生协会再生塑料分会发布的PRAOI指数（50为荣枯线）显示，2026年上半年行业呈<<先扬后抑>>走势："),
      spacer(60),
      makeTable(["月份", "PRAOI指数", "市场特征", "核心驱动"], [
        ["2026年1-2月", "低于50（春节淡季）", "交投清淡，再生厂家放假早、开工晚", "春节贯穿全月，终端需求疲软"],
        ["2026年3月", "显著回升（>50）", "V型反弹！中东局势推动新料暴涨", "新旧料价差突破7,056元/吨（创2020年来新高）"],
        ["2026年4月", "50%（荣枯线）", "高位震荡，旺季支撑尚在", "刚需支撑，但上涨空间受限"],
        ["2026年5月", "49.8%（跌破荣枯线）", "行业趋冷，进入传统淡季", "消费品零售总额同比-0.6%，家电-15.6%，汽车-16.1%"],
        ["2026年6月", "预计低位震荡", "淡季延续，需求偏弱", "新料价格回落+终端订单减少"],
      ], [1500, 1600, 2400, 3500]),
      spacer(100),
      heading2("2.2 Q1季度价格走势：V型反转"),
      body("2026年一季度再生塑料市场走出<<从冷清到火热>>的V型反转行情。截至2026年3月31日，金联创再生塑料价格指数收于5,992点，较1月初走高12.74%。以下为主要品种上半年价格走势："),
      spacer(60),
      makeTable(["品种", "上半年趋势", "5月均价/指数", "环比变化", "关键驱动"], [
        ["再生PP", "偏强上行（唯一上涨品种）", "6,125元/吨", "+3.1%", "毛料货紧+新料高位支撑"],
        ["再生PE", "偏弱下行", "指数793点", "-1.3%", "需求转弱，高压/EVA跌幅明显"],
        ["再生PET", "窄幅偏弱", "华东蓝白片4,600-4,900元/吨", "-2.6%", "终端织造不佳，但毛瓶回收不及预期形成支撑"],
        ["再生ABS", "涨后回落", "河北米黄颗粒7,300-7,500元/吨", "-5.2%", "3月新料带动大涨→5月需求转淡回落"],
        ["再生EPS", "跌势明显（跌幅最大）", "—", "-6.71%", "建筑/包装淡季拖累"],
      ], [1400, 1800, 2200, 1400, 2200]),
      spacer(80),
      heading2("2.3 开工率与产能动态"),
      body("2026年上半年行业开工率呈V型走势：1月逐步走低→2月春节触及年内冰点→3月节后快速回升至高位→5月样本企业开工率63%（同比+3个百分点，环比-2个百分点）。毛料持续偏紧、价格高企仍是制约中小厂家开工恢复的主要因素。"),
      spacer(80),
      heading2("2.4 2026年上半年行业重大事件"),
      bullet("2月1日：11项《塑料可回收再生设计指南》国家标准正式实施"),
      bullet("4月：第二批915亿<<两新>>设备更新资金下达，支持回收循环利用等16领域"),
      bullet("4月14日：《中国再生资源回收行业发展报告（2026）》发布，2025年11个主要品种回收总量4.17亿吨（同比+4.1%）"),
      bullet("5月：富海集团PET瓶回收清洗线投产（15吨/小时）；威立雅获西班牙900万欧元塑料回收项目资助"),
      bullet("6月：惠城环保CPDCC技术入选青岛重点推广目录；万凯新材×Carbios合资公司注册落地，5万吨/年酶解PET工厂启动"),
      pageBreak(),
      // ====== CHAPTER 3: 政策 ======
      heading1("第三章  政策环境分析"),
      spacer(100),
      heading2("3.1 全周期政策矩阵（2021-2026）"),
      makeTable(["时间", "政策文件/事件", "核心内容", "行业影响"], [
        ["2021年", "《<<十四五>>塑料污染治理行动方案》", "明确2025年资源化利用率目标", "★★★★★"],
        ["2022年", "《废塑料污染控制技术规范》（修订版）", "取消化学再生技术限制", "★★★★"],
        ["2023年", "新版<<限塑令>>第一阶段收官", "禁止/限制一次性塑料制品", "★★★★"],
        ["2024年", "15项再生塑料国家标准发布", "行业标准化全面提速", "★★★★★"],
        ["2025年", "《再生材料应用推广行动方案》", "2030年再生塑料产量>1,950万吨目标", "★★★★★"],
        ["2026年2月", "11项可回收再生设计国标正式实施", "设计端引导可回收性提升", "★★★★★"],
        ["2026年4月", "第二批915亿设备更新资金下达", "支持回收循环利用等16领域", "★★★★"],
      ], [1400, 2800, 2600, 1400]),
      spacer(80),
      heading2("3.2 <<十五五>>前瞻：三大政策转向"),
      bodyBold("方向一：从<<鼓励>>到<<强制>>。", "CPRRA持续推动<<按比例使用再生塑料>>制度，欧盟已率先在电子电器领域强制要求30%再生塑料含量，中国跟进是大势所趋。"),
      bodyBold("方向二：生产者责任延伸（EPR）深化。", "将塑料包装纳入EPR范围，要求品牌企业承担废弃塑料回收处理费用，从根本上改变回收行业的被动局面。"),
      bodyBold("方向三：碳排放双控驱动。", "<<十五五>>期间碳排放双控体系全面落地，再生塑料碳足迹比原生料低84%以上，碳减排价值将加速转化为经济价值。"),
      pageBreak(),
      // ====== CHAPTER 4: 技术 ======
      heading1("第四章  技术与竞争格局"),
      spacer(100),
      heading2("4.1 技术双轨：物理回收 + 化学回收"),
      makeTable(["维度", "物理回收", "化学回收"], [
        ["当前占比", ">99%（产量计）", "<1%（快速爆发中）"],
        ["适用塑料", "单一材质、洁净废料", "混合/污染废塑料、膜类"],
        ["碳排放", "最低", "中等（持续优化）"],
        ["产品质量", "降级利用为主", "原生级等效（食品接触级）"],
        ["2025年进展", "AI分选精度99.5%", "40-50万吨/年新增产能投产"],
        ["2026年H1动态", "开工率63%，毛料偏紧", "惠城环保CPDCC入选推广目录；万凯×Carbios酶法5万吨工厂启动"],
      ], [2000, 3500, 3500]),
      spacer(100),
      heading2("4.2 主要上市公司2026年H1动态"),
      makeTable(["公司", "代码", "核心优势", "2026年上半年动态"], [
        ["英科再生", "688087", "700+专利，全球化布局", "越南/马来基地持续扩产"],
        ["金发科技", "600143", "亚太最大改性塑料企业", "Q1营收披露，再生料占比持续提升"],
        ["三联虹普", "300384", "食品级rPET<<瓶到瓶>>技术", "受益化学回收产业化提速"],
        ["惠城环保", "300779", "全球首创<<一步法>>催化裂解", "CPDCC技术入选青岛重点推广目录"],
        ["万凯新材", "—", "酶法回收PET", "×Carbios合资5万吨/年工厂落地"],
      ], [1400, 900, 2400, 3500]),
      pageBreak(),
      // ====== CHAPTER 5: CBAM ======
      heading1("第五章  国际市场与碳关税影响"),
      spacer(100),
      heading2("5.1 CBAM时间线与影响"),
      makeTable(["阶段", "时间", "内容", "对中国塑料企业影响"], [
        ["过渡期", "2023.10起", "仅报告碳排放数据", "数据准备期"],
        ["正式征税", "2026.1.1", "覆盖钢铁/铝/水泥/化肥/氢/电力", "碳成本开始显现"],
        ["扩展至塑料", "预计2027+", "CN39章聚合物纳入", "塑料出口直面碳关税"],
      ], [1500, 1600, 3000, 2400]),
      spacer(80),
      body("当前EU ETS碳价约80-90欧元/吨CO₂，中国碳市场约81元人民币/吨（约10欧元），差距约8-9倍。碳关税导致中国产品在欧盟市场涨价5%-20%。再生塑料碳足迹比原生塑料降低84%以上，是规避碳关税的核心路径。"),
      spacer(80),
      heading2("5.2 2025年进出口"),
      bullet("再生塑料颗粒出口约350万吨（同比+20%），主要出口东南亚和欧洲"),
      bullet("欧盟强制再生料添加比例政策全面落地，倒逼中国出口企业提高再生料含量"),
      bullet("<<禁止洋垃圾入境>>政策延续，仅允许高品质再生原料进口"),
      pageBreak(),
      // ====== CHAPTER 6: 痛点与破局 ======
      heading1("第六章  行业痛点与破局方向"),
      spacer(100),
      heading2("6.1 四大痛点"),
      bullet("回收率瓶颈：全国回收率仅约32%，仍有近4,000万吨废塑料被填埋/焚烧"),
      bullet("低值塑料经济性差：膜类、混合塑料回收成本高于再生价值，缺乏EPR制度支撑"),
      bullet("标准体系待完善：碳足迹核算标准、可回收再生设计标准刚刚起步"),
      bullet("2026年H1新增压力：5月PRAOI指数跌破荣枯线，消费走弱拖累再生料需求"),
      spacer(80),
      heading2("6.2 四大破局"),
      bullet("强制使用制度：推动包装/汽车/电子电器领域按比例使用再生塑料"),
      bullet("碳足迹标准化：建立全国统一碳足迹核算标准，碳减排→经济价值"),
      bullet("化学回收产业化：覆盖低值/混合/污染废塑料，与物理回收互补"),
      bullet("两网融合+数字化：垃圾分类+再生回收<<两网融合>>，物联网+区块链实现全流程追溯"),
      pageBreak(),
      // ====== CHAPTER 7: 能力展示 ======
      heading1("第七章  数据分析能力展示"),
      spacer(100),
      heading2("7.1 2015-2025年废塑料回收量趋势（含2026年H1预测）"),
      makeTable(["年份", "回收量（万吨）", "同比增速", "关键背景"], [
        ["2018", "1,830", "+8.1%", "禁止洋垃圾+环保风暴"],
        ["2019", "1,890", "+3.3%", "垃圾分类试点扩面"],
        ["2020", "1,600", "-15.3%", "疫情冲击触底"],
        ["2021", "1,900", "+18.8%", "疫情恢复+政策加码"],
        ["2022", "1,800", "-5.3%", "经济下行压力"],
        ["2023", "1,900", "+5.6%", "稳步回升"],
        ["2024", "1,950", "+2.6%", "化学回收元年"],
        ["2025（年报）", "2,000", "+2.56%", "首次突破2000万吨"],
        ["2026E（预判）", "2,050-2,100", "+2.5%~5%", "<<十五五>>开局之年"],
      ], [1400, 2200, 1600, 3200]),
      spacer(80),
      heading2("7.2 技术工具应用矩阵"),
      makeTable(["工具", "应用场景", "具体示例"], [
        ["Excel + Power Query", "多源数据整合与清洗", "构建月度PRAOI指数+价格监测仪表盘"],
        ["SPSS 统计分析", "影响因素回归分析", "GDP/塑料产量/政策强度 vs 回收量回归模型"],
        ["ArcGIS 空间分析", "全国回收站点分布", "基于路网可达性的服务盲区识别"],
        ["R语言 (ggplot2 + ARIMA)", "趋势预测与可视化", "2026-2030年废塑料回收量时间序列预测"],
      ], [1800, 2800, 3800]),
      pageBreak(),
      // ====== CHAPTER 8: 协会工作建议 ======
      heading1("第八章  协会工作理解与贡献方向"),
      spacer(100),
      heading2("8.1 对CPRRA的理解"),
      bullet("核心定位：中国塑料循环利用行业国家级行业组织，连接政府、企业和市场的桥梁"),
      bullet("会长杜欢政（同济大学教授），常务副会长王旺，公众号<<废塑料新观察>>为行业第一新媒体"),
      bullet("核心工作：标准制定、数据调研、政策倡导（推动<<按比例使用再生塑料>>制度）、行业交流（ChinaReplas大会）"),
      spacer(80),
      heading2("8.2 我能贡献的四个方向"),
      bullet("行业数据库与可视化平台：Excel + R Shiny + ArcGIS构建全链条数据库与交互式看板"),
      bullet("年度调研方案设计与执行：问卷设计 + SPSS分析 + 年度报告撰写"),
      bullet("国内外政策动态跟踪解读：CBAM/PPWR/国内政策持续跟踪与政策简报"),
      bullet("专题深度研究：碳足迹核算方法、化学回收经济性分析、低值塑料回收模式比较"),
      pageBreak(),
      // ====== 数据来源 ======
      heading1("数据来源说明"),
      spacer(60),
      bullet("中国物资再生协会再生塑料分会《中国再生塑料行业发展报告（2025年度）》（2026年4月发布）—— 最权威官方数据"),
      bullet("中国合成树脂协会塑料循环利用分会（CPRRA）/ ChinaReplas / <<废塑料新观察>>行业平台"),
      bullet("金联创 / 卓创资讯 / 隆众资讯 —— 2026年月度/季度市场运行数据"),
      bullet("生态环境部、国家发改委、工信部政策文件与答复函"),
      bullet("上市公司Q1季报与公告（英科再生688087、金发科技600143、惠城环保300779等）"),
      bullet("GEP Research / 6Wresearch / 前瞻产业研究院等行业研究机构"),
      spacer(200),
      // ====== 附录 ======
      heading1("附录：面试速记卡"),
      spacer(60),
      makeTable(["数据指标", "最新数字", "速记口诀"], [
        ["2025年废塑料回收量", "2,000万吨", "<<两千万吨，新里程碑>>"],
        ["2025年回收率", "约32%", "<<三成回收，四成待掘>>"],
        ["2025年回收价值", "1,035亿元", "<<千亿产值，万亿空间>>"],
        ["2025年再生塑料产量", "1,680万吨", "<<一六八，稳中有升>>"],
        ["2026年5月PRAOI", "49.8%（跌破荣枯线）", "<<淡季承压，静待旺季>>"],
        ["2026年Q1价格指数涨幅", "12.74%", "<<V型反转，先抑后扬>>"],
        ["新旧料价差（3月极值）", "7,056元/吨", "<<价差越大，替代越强>>"],
        ["化学回收新增产能", "40-50万吨/年（2025年投产）", "<<化学回收，爆发元年>>"],
        ["CPRRA会长", "杜欢政（同济大学教授）", "<<杜教授，循环道>>"],
        ["CPRRA常务副会长", "王旺", "<<废塑料新观察掌门人>>"],
      ], [2400, 2800, 2600]),
      spacer(100),
      bodyBold("★ 面试策略提示", "报告引用了2025年度年报和2026年上半年月度高频数据，展示了对行业数据发布周期的精准把握，体现专业度。"),
    ]),
  ],
});

var outPath = "d:/面试/中国合成树脂协会/中国塑料回收再生行业研究报告.docx";
Packer.toBuffer(doc).then(function(buffer) {
  fs.writeFileSync(outPath, buffer);
  console.log("Word report updated successfully: " + outPath);
  console.log("File size: " + (buffer.length / 1024).toFixed(1) + " KB");
});

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os

# ========== COLOR SCHEME ==========
BLUE = RGBColor(0x1F, 0x4E, 0x79)
BLUE2 = RGBColor(0x2E, 0x75, 0xB6)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
GRAY = RGBColor(0x66, 0x66, 0x66)
LIGHT = RGBColor(0xD6, 0xE4, 0xF0)
GRAY_BG = RGBColor(0xF2, 0xF2, 0xF2)

doc = Document()

# ========== STYLES ==========
style = doc.styles['Normal']
style.font.name = '宋体'
style.font.size = Pt(12)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

for lvl, (size, color) in enumerate([(Pt(18), BLUE), (Pt(14), BLUE2), (Pt(13), BLUE2)]):
    sname = f'Heading {lvl+1}'
    s = doc.styles[sname]
    s.font.name = '黑体'
    s.font.size = size
    s.font.bold = True
    s.font.color.rgb = color
    s.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

# ========== HELPERS ==========
def h1(text):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(10)
    return p

def h2(text):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(8)
    return p

def h3(text):
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(6)
    return p

def body(text):
    p = doc.add_paragraph(text)
    p.paragraph_format.first_line_indent = Pt(24)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.5
    for run in p.runs:
        run.font.name = '宋体'
        run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    return p

def body_bold(label, text):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(24)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.5
    r1 = p.add_run(label)
    r1.bold = True
    r1.font.color.rgb = BLUE
    r1.font.name = '宋体'
    r1.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    r2 = p.add_run(text)
    r2.font.name = '宋体'
    r2.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    return p

def bullet(text):
    p = doc.add_paragraph(text, style='List Bullet')
    p.paragraph_format.space_after = Pt(4)
    for run in p.runs:
        run.font.name = '宋体'
        run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    return p

def page_break():
    doc.add_page_break()

def spacer(pt=12):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(pt)

def shade_cell(cell, color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_borders(cell, color="BBBBBB"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="4" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="4" w:color="{color}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)

def make_table(headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header row
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.color.rgb = WHITE
        r.font.size = Pt(10)
        r.font.name = '宋体'
        r.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        shade_cell(cell, "1F4E79")
        set_cell_borders(cell)

    # Data rows
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = table.rows[ri + 1].cells[ci]
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci > 0 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(val)
            r.font.size = Pt(10)
            r.font.name = '宋体'
            r.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            if ri % 2 == 1:
                shade_cell(cell, "F2F2F2")
            set_cell_borders(cell)

    if col_widths:
        for row in table.rows:
            for i, w in enumerate(col_widths):
                row.cells[i].width = Cm(w)

    doc.add_paragraph()  # spacing after table
    return table

# =============================================
# COVER PAGE
# =============================================
for _ in range(8):
    doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('中国塑料回收再生行业')
r.font.size = Pt(28)
r.bold = True
r.font.color.rgb = BLUE
r.font.name = '黑体'
r.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('深度研究报告')
r.font.size = Pt(28)
r.bold = True
r.font.color.rgb = BLUE
r.font.name = '黑体'
r.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

spacer(16)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('(2026版 —— 数据截至2026年6月)')
r.font.size = Pt(16)
r.font.color.rgb = BLUE2
r.font.name = '黑体'
r.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('——基于多维数据的行业全景分析')
r.font.size = Pt(14)
r.font.color.rgb = GRAY

spacer(60)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('━' * 30)
r.font.color.rgb = BLUE2
r.font.size = Pt(8)

spacer(20)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('2026年6月 · 应聘岗位：行业数据分析与政策研究')
r.font.size = Pt(12)
r.font.color.rgb = GRAY

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('数据截至：2026年6月 | 含2025年报 + 2026年上半年动态')
r.font.size = Pt(10)
r.font.color.rgb = GRAY

page_break()

# =============================================
# CHAPTER 1
# =============================================
h1('第一章  行业规模与核心数据 (2025年度)')

h2('1.1 中国废塑料产生与回收现状')
body('根据中国物资再生协会再生塑料分会(CPRA)于2026年4月发布的《中国再生塑料行业发展报告(2025年度)》，2025年中国废塑料回收量首次突破2,000万吨大关，行业延续稳步增长态势。以下为2023-2025三年核心数据对比：')

make_table(
    ['指标', '2023年', '2024年', '2025年(最新)', '同比变化'],
    [
        ['废塑料产生量', '约6,000万吨', '约6,200万吨', '约6,300万吨', '+1.6%'],
        ['废塑料回收量', '1,900万吨', '1,950万吨', '2,000万吨', '+2.56%'],
        ['废塑料回收率', '约31%', '约31%', '约32%', '+1个百分点'],
        ['再生塑料产量', '1,600万吨', '1,640万吨', '1,680万吨', '+2.4%'],
        ['回收价值', '约1,050亿元', '约1,030亿元', '约1,035亿元', '+0.5%'],
    ],
    [2.8, 2.5, 2.5, 2.8, 2.5]
)

body_bold('★ 核心发现：', '2025年废塑料回收量首次站上2,000万吨台阶(同比+2.56%)，再生塑料产量增至1,680万吨(同比+2.4%)。但回收价值仅微增至1,035亿元，再生料价格持续承压，行业仍处于"量增价稳"的结构调整期。PET瓶包、包装膜、家电及汽车拆解塑料为核心回收品类，占比超60%。')

h2('1.2 "双口径"数据解读')
body('值得注意的是，行业存在两套统计口径，数据差异较大：')

make_table(
    ['口径', '发布机构', '2025年回收量', '回收率', '说明'],
    [
        ['官方口径(窄)', '中国物资再生协会(CPRA)', '2,000万吨', '约32%', '仅统计进入再生加工环节的生活源废塑料'],
        ['物理循环口径(宽)', 'CPRRA/国嘉基业', '4,276万吨', '约47%', '含工业边角料+进口料等全部物理回收'],
    ],
    [2.4, 3.0, 2.2, 1.8, 3.4]
)

body('两套数据各有适用场景：CPRA窄口径数据适合衡量"生活源废塑料"回收水平，是官方政策制定的依据；CPRRA宽口径数据适合衡量行业"全量物理循环"能力，是产业投资参考。本报告以CPRA官方数据为主要依据。')

h2('1.3 2026年展望')
bullet('废塑料回收量预计2,050-2,100万吨 (增速2.5%-5%)，连续突破2,000万吨')
bullet('化学回收新增产能继续释放，规模化混合废塑料催化裂解项目进入运营验证期')
bullet('欧盟强制再生料添加比例政策全面落地，出口导向型企业对高品质再生料需求激增')
bullet('行业从"规模扩张"向"质效提升"转型，食品接触级/汽车级再生料渗透率预计突破15%')

page_break()

# =============================================
# CHAPTER 2: 2026 H1
# =============================================
h1('第二章  2026年上半年行业动态 (最新高频数据)')

h2('2.1 行业运行综合指数 (PRAOI)')
body('中国物资再生协会再生塑料分会发布的PRAOI指数(50为荣枯线)显示，2026年上半年行业呈"先扬后抑"走势：')

make_table(
    ['月份', 'PRAOI指数', '市场特征', '核心驱动'],
    [
        ['2026年1-2月', '低于50(春节淡季)', '交投清淡，再生厂家放假早、开工晚', '春节贯穿全月，终端需求疲软'],
        ['2026年3月', '显著回升(>50)', 'V型反弹！中东局势推动新料暴涨', '新旧料价差突破7,056元/吨(创2020年来新高)'],
        ['2026年4月', '50%(荣枯线)', '高位震荡，旺季支撑尚在', '刚需支撑，但上涨空间受限'],
        ['2026年5月', '49.8%(跌破荣枯线)', '行业趋冷，进入传统淡季', '消费品零售总额同比-0.6%，家电-15.6%，汽车-16.1%'],
        ['2026年6月', '预计低位震荡', '淡季延续，需求偏弱', '新料价格回落+终端订单减少'],
    ],
    [2.0, 2.2, 3.2, 4.4]
)

h2('2.2 Q1季度价格走势：V型反转')
body('2026年一季度再生塑料市场走出"从冷清到火热"的V型反转行情。截至2026年3月31日，金联创再生塑料价格指数收于5,992点，较1月初走高12.74%。主要品种上半年价格走势如下：')

make_table(
    ['品种', '上半年趋势', '5月均价/指数', '环比变化', '关键驱动'],
    [
        ['再生PP', '偏强上行(唯一上涨品种)', '6,125元/吨', '+3.1%', '毛料货紧+新料高位支撑'],
        ['再生PE', '偏弱下行', '指数793点', '-1.3%', '需求转弱，高压/EVA跌幅明显'],
        ['再生PET', '窄幅偏弱', '华东蓝白片4,600-4,900元/吨', '-2.6%', '终端织造不佳，但毛瓶回收不及预期形成支撑'],
        ['再生ABS', '涨后回落', '河北米黄颗粒7,300-7,500元/吨', '-5.2%', '3月新料带动大涨→5月需求转淡回落'],
        ['再生EPS', '跌势明显(跌幅最大)', '—', '-6.71%', '建筑/包装淡季拖累'],
    ],
    [1.8, 2.6, 3.2, 1.8, 2.8]
)

h2('2.3 2026年上半年行业重大事件')
bullet('2月1日：11项《塑料可回收再生设计指南》国家标准正式实施')
bullet('4月：第二批915亿"两新"设备更新资金下达，支持回收循环利用等16领域')
bullet('4月14日：《中国再生资源回收行业发展报告(2026)》发布：2025年11个主要品种回收总量4.17亿吨(同比+4.1%)')
bullet('5月：富海集团PET瓶回收清洗线投产(15吨/小时)；威立雅获西班牙900万欧元塑料回收项目资助')
bullet('6月：惠城环保CPDCC技术入选青岛重点推广目录；万凯新材×Carbios合资公司注册落地，5万吨/年酶解PET工厂启动')

page_break()

# =============================================
# CHAPTER 3: POLICY
# =============================================
h1('第三章  政策环境分析')

h2('3.1 全周期政策矩阵 (2021-2026)')
make_table(
    ['时间', '政策文件/事件', '核心内容', '行业影响'],
    [
        ['2021年', '《十四五塑料污染治理行动方案》', '明确2025年资源化利用率目标', '★★★★★'],
        ['2022年', '《废塑料污染控制技术规范》(修订版)', '取消化学再生技术限制', '★★★★'],
        ['2024年', '15项再生塑料国家标准发布', '行业标准化全面提速', '★★★★★'],
        ['2025年', '《再生材料应用推广行动方案》', '2030年再生塑料产量>1,950万吨目标', '★★★★★'],
        ['2026.2', '11项可回收再生设计国标正式实施', '设计端引导可回收性提升', '★★★★★'],
        ['2026.4', '第二批915亿设备更新资金下达', '支持回收循环利用等16领域', '★★★★'],
        ['2027+', '十五五：从鼓励到强制', '按比例使用再生塑料+EPR制度', '★★★★★'],
    ],
    [1.6, 3.8, 3.2, 1.8]
)

h2('3.2 "十五五"前瞻：三大政策转向')
body_bold('方向一：从"鼓励"到"强制"。', 'CPRRA持续推动"按比例使用再生塑料"制度，欧盟已率先在电子电器领域强制要求30%再生塑料含量，中国跟进是大势所趋。')
body_bold('方向二：生产者责任延伸(EPR)深化。', '将塑料包装纳入EPR范围，要求品牌企业承担废弃塑料回收处理费用，从根本上改变回收行业的被动局面。')
body_bold('方向三：碳排放双控驱动。', '"十五五"期间碳排放双控体系全面落地，再生塑料碳足迹比原生料低84%以上，碳减排价值将加速转化为经济价值。')

page_break()

# =============================================
# CHAPTER 4: TECH
# =============================================
h1('第四章  技术与竞争格局')

h2('4.1 技术双轨：物理回收 + 化学回收')
make_table(
    ['维度', '物理回收(机械回收)', '化学回收(热裂解/解聚)'],
    [
        ['当前占比', '>99%(产量计)', '<1%(快速爆发中)'],
        ['适用塑料', '单一材质、洁净废料', '混合/污染废塑料、膜类'],
        ['碳排放', '最低', '中等(持续优化)'],
        ['产品质量', '降级利用为主', '原生级等效(食品接触级)'],
        ['2025年进展', 'AI分选精度达99.5%', '40-50万吨/年新增产能投产'],
        ['2026H1动态', '开工率63%，毛料偏紧', '惠城环保CPDCC入选青岛推广目录；万凯×Carbios酶法5万吨工厂启动'],
    ],
    [2.4, 4.2, 4.2]
)

h2('4.2 主要上市公司2026年H1动态')
make_table(
    ['公司', '代码', '核心优势', '2026年上半年动态'],
    [
        ['英科再生', '688087', '700+专�??, 全球化布局', '越南/马来基地持续扩产'],
        ['金发科技', '600143', '亚太最大改性塑料企业', 'Q1营收披露，再生料占比持续提升'],
        ['三联虹普', '300384', '食品级rPET"瓶到瓶"技术', '受益化学回收产业化提速'],
        ['惠城环保', '300779', '全球首创"一步法"催化裂解', 'CPDCC技术入选青岛重点推广目录'],
        ['万凯新材', '—', '酶法回收PET', '×法国Carbios合资5万吨/年工厂落地'],
    ],
    [1.8, 1.1, 3.4, 4.0]
)

page_break()

# =============================================
# CHAPTER 5: CBAM
# =============================================
h1('第五章  国际市场与碳关税影响')

h2('5.1 CBAM时间线与影响')
make_table(
    ['阶段', '时间', '内容', '对中国塑料企业影响'],
    [
        ['过渡期', '2023.10起', '仅报告碳排放数据', '数据准备期'],
        ['正式征税', '2026.1.1', '覆盖钢铁/铝/水泥/化肥/氢/电力', '碳成本开始显现'],
        ['扩展至塑料', '预计2027+', 'CN39章聚合物纳入', '塑料出口直面碳关税'],
    ],
    [2.0, 2.0, 3.6, 3.0]
)

body('当前EU ETS碳价约80-90欧元/吨CO2，中国碳市场约81元人民币/吨(约10欧元)，差距约8-9倍。碳关税导致中国产品在欧盟市场涨价5%-20%。再生塑料碳足迹比原生塑料降低84%以上，是规避碳关税的核心路径。')

page_break()

# =============================================
# CHAPTER 6: PAIN POINTS
# =============================================
h1('第六章  行业痛点与破局方向')

h2('6.1 四大痛点')
bullet('回收率瓶颈：全国回收率仅约32%，仍有近4,000万吨废塑料被填埋/焚烧')
bullet('低值塑料经济性差：膜类、混合塑料回收成本高于再生价值，缺乏EPR制度支撑')
bullet('标准体系待完善：碳足迹核算标准、可回收再生设计标准刚刚起步')
bullet('2026年H1新增压力：5月PRAOI指数跌破荣枯线，消费走弱拖累再生料需求')

h2('6.2 四大破局')
bullet('强制使用制度：推动包装/汽车/电子电器领域按比例使用再生塑料')
bullet('碳足迹标准化：建立全国统一碳足迹核算标准，碳减排转化为经济价值')
bullet('化学回收产业化：覆盖低值/混合/污染废塑料，与物理回收互补')
bullet('两网融合+数字化：垃圾分类+再生回收"两网融合"，物联网+区块链实现全流程追溯')

page_break()

# =============================================
# CHAPTER 7: SKILLS
# =============================================
h1('第七章  数据分析能力展示')

h2('7.1 2015-2025年废塑料回收量趋势')
make_table(
    ['年份', '回收量(万吨)', '同比增速', '关键背景'],
    [
        ['2018', '1,830', '+8.1%', '禁止洋垃圾+环保风暴'],
        ['2019', '1,890', '+3.3%', '垃圾分类试点扩面'],
        ['2020', '1,600', '-15.3%', '疫情冲击触底'],
        ['2021', '1,900', '+18.8%', '疫情恢复+政策加码'],
        ['2022', '1,800', '-5.3%', '经济下行压力'],
        ['2023', '1,900', '+5.6%', '稳步回升'],
        ['2024', '1,950', '+2.6%', '化学回收元年'],
        ['2025(年报)', '2,000', '+2.56%', '首次突破2000万吨'],
        ['2026E(预判)', '2,050-2,100', '+2.5%~5%', '十五五开局之年'],
    ],
    [2.0, 2.8, 2.0, 4.0]
)

h2('7.2 技术工具应用矩阵')
make_table(
    ['工具', '应用场景', '具体示例'],
    [
        ['Excel + Power Query', '多源数据整合与清洗', '构建月度PRAOI指数+价格监测仪表盘'],
        ['SPSS 统计分析', '影响因素回归分析', 'GDP/塑料产量/政策强度 vs 回收量回归模型'],
        ['ArcGIS 空间分析', '全国回收站点分布', '基于路网可达性的服务盲区识别'],
        ['R语言(ggplot2+ARIMA)', '趋势预测与可视化', '2026-2030年废塑料回收量时间序列预测'],
    ],
    [2.8, 3.6, 4.8]
)

page_break()

# =============================================
# CHAPTER 8: CONTRIBUTION
# =============================================
h1('第八章  协会工作理解与贡献方向')

h2('8.1 对CPRRA的理解')
bullet('核心定位：中国塑料循环利用行业国家级行业组织，连接政府、企业和市场的桥梁')
bullet('会长杜欢政(同济大学教授)，常务副会长王旺，公众号"废塑料新观察"为行业第一新媒体')
bullet('核心工作：标准制定、数据调研、政策倡导(推动"按比例使用再生塑料"制度)、行业交流(ChinaReplas大会)')

h2('8.2 我能贡献的四个方向')
bullet('行业数据库与可视化平台：Excel + R Shiny + ArcGIS构建全链条数据库与交互式看板')
bullet('年度调研方案设计与执行：问卷设计 + SPSS分析 + 年度报告撰写')
bullet('国内外政策动态跟踪解读：CBAM/PPWR/国内政策持续跟踪与政策简报')
bullet('专题深度研究：碳足迹核算方法、化学回收经济性分析、低值塑料回收模式比较')

page_break()

# =============================================
# DATA SOURCES
# =============================================
h1('数据来源说明')
bullet('中国物资再生协会再生塑料分会《中国再生塑料行业发展报告(2025年度)》(2026年4月发布)—— 最权威官方数据')
bullet('中国合成树脂协会塑料循环利用分会(CPRRA) / ChinaReplas / "废塑料新观察"行业平台')
bullet('金联创 / 卓创资讯 / 隆众资讯 —— 2026年月度/季度市场运行数据')
bullet('生态环境部、国家发改委、工信部政策文件与答复函')
bullet('上市公司Q1季报与公告 (英科再生688087、金发科技600143、惠城环保300779等)')
bullet('GEP Research / 6Wresearch / 前瞻产业研究院等行业研究机构')

spacer(40)

# =============================================
# APPENDIX
# =============================================
h1('附录：面试速记卡')

make_table(
    ['数据指标', '最新数字', '速记口诀'],
    [
        ['2025年废塑料回收量', '2,000万吨', '"两千万吨，新里程碑"'],
        ['2025年回收率', '约32%', '"三成回收，四成待掘"'],
        ['2026年5月PRAOI', '49.8%(跌破荣枯线)', '"淡季承压，静待旺季"'],
        ['2026年Q1价格指数涨幅', '12.74%', '"V型反转，先抑后扬"'],
        ['新旧料价差(3月极值)', '7,056元/吨', '"价差越大，替代越强"'],
        ['化学回收新增产能', '40-50万吨/年', '"化学回收，爆发元年"'],
        ['CPRRA会长', '杜欢政(同济大学教授)', '"杜教授，循环道"'],
        ['CPRRA常务副会长', '王旺', '"废塑料新观察掌门人"'],
    ],
    [3.2, 3.6, 3.4]
)

spacer(20)
body_bold('★ 面试策略提示：', '报告引用了2025年度年报+2026年上半年月度高频数据，展示了对行业数据发布周期的精准把握。面试时主动说明年度数据有7-8个月发布滞后期，高频月度数据可以补充趋势判断，体现专业度。')

# =============================================
# SAVE
# =============================================
out_path = 'd:/面试/中国合成树脂协会/中国塑料回收再生行业研究报告.docx'
doc.save(out_path)
print(f'✅ 报告生成成功: {out_path}')
print(f'📦 文件大小: {os.path.getsize(out_path)/1024:.1f} KB')

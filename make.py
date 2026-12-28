#!/usr/bin/env python3
# PPT深挖第十二轮：延续镂空底图+母版统一+第8页检查表
# 主题：临床研究/市场营销/教育培训/供应链/客户成功，各9页16:9
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK, XL_LEGEND_POSITION

OUT = os.path.dirname(os.path.abspath(__file__))
BLACK = RGBColor(0x14,0x14,0x14); GRAY = RGBColor(0x6B,0x6B,0x6B)
LGRAY = RGBColor(0xDD,0xDD,0xDD); WHITE = RGBColor(0xFF,0xFF,0xFF)
SLOT_BG = RGBColor(0xF1,0xF5,0xF9)
FONT = "Noto Sans CJK SC"
def C(h): return RGBColor.from_string(h)

def font(run, size, bold=False, color=BLACK):
    f = run.font; f.name = FONT; f.size = Pt(size); f.bold = bold; f.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea","a:cs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = rPr.makeelement(qn(tag), {}); rPr.append(e)
        e.set("typeface", FONT)

def tb(s,x,y,w,h,text,size=18,bold=False,color=BLACK,align=PP_ALIGN.LEFT,leading=1.25):
    box = s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
    tf = box.text_frame; tf.word_wrap = True
    for i,ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment = align; p.line_spacing = leading; p.space_after = Pt(2)
        r = p.add_run(); r.text = ln; font(r,size,bold,color)
    return box

def rect(s,x,y,w,h,fill):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = fill; sh.line.fill.background(); sh.shadow.inherit=False
    return sh

def notes(s,t): s.notes_slide.notes_text_frame.text = t

def apply_master(prs, deck):
    """母版统一：底栏/页脚/安全边距刻度写进幻灯片母版，全册自动继承，改一处全册生效。"""
    master = prs.slide_masters[0]
    master.background.fill.solid(); master.background.fill.fore_color.rgb = WHITE
    # python-pptx的MasterShapes无add_shape：先在临时页建形，再深拷贝元素进母版spTree
    import copy
    tmp = prs.slides.add_slide(prs.slide_layouts[6])
    rect(tmp, 0, 7.42, 13.333, 0.08, deck["accent"])          # 底栏色带
    tb(tmp, 0.7, 7.08, 9.8, 0.3, deck["footer"], 10.5, False, GRAY)  # 页脚
    rect(tmp, 0.7, 0.32, 0.55, 0.07, deck["accent"])           # 左安全边距刻度
    rect(tmp, 12.08, 0.32, 0.55, 0.07, LGRAY)                  # 右安全边距刻度
    spTree = master.shapes._spTree
    for shp in list(tmp.shapes):
        spTree.append(copy.deepcopy(shp._element))
    # 删除临时页
    sldId = prs.slides._sldIdLst[-1]
    prs.part.drop_rel(sldId.rId); del prs.slides._sldIdLst[-1]

def blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])

def header(s, deck, title, page):
    tb(s, 1.42, 0.22, 9, 0.35, deck["kicker"], 12, True, GRAY)
    tb(s, 0.7, 0.68, 11.95, 0.95, title, 31, True, BLACK, leading=1.1)
    tb(s, 11.9, 7.08, 0.75, 0.3, f"{page:02d} / 09", 10.5, False, GRAY, PP_ALIGN.RIGHT)

def slot(s, deck, x, y, w, h, label, hint):
    """镂空位：虚线框+浅底+居中说明，正式使用时右键替换为照片/图表，尺寸已按比例预留。"""
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = SLOT_BG
    sh.line.color.rgb = deck["accent"]; sh.line.width = Pt(2)
    sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH; sh.shadow.inherit = False
    # 对角细线提示镂空
    for (x1,y1,x2,y2) in [(x,y,x+w,y+h),(x+w,y,x,y+h)]:
        ln = s.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        ln.line.color.rgb = LGRAY; ln.line.width = Pt(0.75); ln.shadow.inherit = False
    tb(s, x+0.3, y+h/2-0.55, w-0.6, 0.55, label, 22, True, deck["accent"], PP_ALIGN.CENTER)
    tb(s, x+0.3, y+h/2+0.08, w-0.6, 0.6, hint, 13, False, GRAY, PP_ALIGN.CENTER, leading=1.3)
    return sh

def cover(prs, deck):
    s = blank(prs); a = deck["accent"]
    tb(s, 0.85, 0.95, 7.6, 0.4, deck["kicker"], 14, True, a)
    tb(s, 0.82, 1.5, 7.9, 2.2, deck["title"], 45, True, BLACK, leading=1.14)
    tb(s, 0.85, 4.05, 7.6, 0.6, deck["subtitle"], 19, False, GRAY)
    rect(s, 0.85, 5.45, 7.6, 0.016, LGRAY)
    tb(s, 0.85, 5.68, 7.6, 0.4, deck["meta"], 13, False, GRAY)
    # 封面镂空照片位（竖版 3:4 左右）
    slot(s, deck, 9.15, 0.85, 3.45, 5.55, "封面照片位", deck["cover_slot"])
    tb(s, 11.9, 7.08, 0.75, 0.3, "01 / 09", 10.5, False, GRAY, PP_ALIGN.RIGHT)
    notes(s, deck["cover_note"] + " 镂空底图：封面右侧为预留照片位，替换时保持裁切比例，勿拉伸。")

def conclusion(prs, deck, page=2):
    spec = deck["conclusion"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["items"]) == 3
    for i,(label,desc) in enumerate(spec["items"]):
        y = 2.2 + i*1.5
        tb(s, 0.7, y, 0.85, 0.6, f"0{i+1}", 26, True, deck["accent"])
        tb(s, 1.75, y-0.02, 6.6, 0.55, label, 24, True, BLACK)
        tb(s, 1.75, y+0.6, 6.6, 0.7, desc, 17, False, GRAY, leading=1.3)
        if i < 2: rect(s, 0.7, y+1.22, 7.65, 0.014, LGRAY)
    slot(s, deck, 8.85, 2.2, 3.78, 4.35, "证据照片位", spec["slot"])
    notes(s, spec["note"])

def story(prs, deck, page=3):
    spec = deck["story"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["beats"]) == 4
    rect(s, 0.95, 3.02, 11.45, 0.025, LGRAY)
    for i,(label,desc) in enumerate(spec["beats"]):
        x = 0.7 + i*3.05
        sh = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x+0.55), Inches(2.72), Inches(0.62), Inches(0.62))
        sh.fill.solid(); sh.fill.fore_color.rgb = deck["accent"]; sh.line.fill.background(); sh.shadow.inherit=False
        tb(s, x+0.55, 2.86, 0.62, 0.35, str(i+1), 18, True, WHITE, PP_ALIGN.CENTER)
        if i < 3: tb(s, x+2.35, 2.82, 0.6, 0.4, "›", 26, True, GRAY, PP_ALIGN.CENTER)
        tb(s, x, 3.65, 2.75, 0.55, label, 23, True, BLACK)
        tb(s, x, 4.28, 2.7, 1.3, desc, 17, False, GRAY, leading=1.3)
    tb(s, 0.7, 5.95, 11.93, 0.5, spec["line"], 19, True, deck["accent"])
    notes(s, spec["note"])

def chart_slot_page(prs, deck, page=4):
    """镂空图表位：左为预留框（可贴外部图表截图），右为原生可编辑小图作占位示例。"""
    spec = deck["chart"]; s = blank(prs); header(s, deck, spec["title"], page)
    slot(s, deck, 0.7, 2.05, 6.9, 4.35, "图表位（镂空）", spec["slot"])
    tb(s, 0.7, 6.52, 6.9, 0.3, spec["unit"], 11, False, GRAY)
    cd = CategoryChartData(); cd.categories = spec["cats"]
    for name, vals in spec["series"]: cd.add_series(name, vals)
    gf = s.shapes.add_chart(spec["type"], Inches(8.0), Inches(2.05), Inches(4.63), Inches(3.1), cd)
    ch = gf.chart; ch.has_title = False; ch.has_legend = len(spec["series"]) > 1
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(11); ch.legend.font.name = FONT
    va = ch.value_axis; va.minimum_scale = 0  # 纵轴从0起，防截断误导
    va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = LGRAY
    va.tick_labels.font.size = Pt(11); va.tick_labels.font.name = FONT
    va.major_tick_mark = XL_TICK_MARK.OUTSIDE
    ca = ch.category_axis; ca.tick_labels.font.size = Pt(12); ca.tick_labels.font.name = FONT
    shades = [deck["accent"], C("94A3B8"), C("CBD5E1")]
    for idx, ser in enumerate(ch.series):
        try:
            fill = ser.format.fill; fill.solid(); fill.fore_color.rgb = shades[idx % len(shades)]
        except Exception: pass
        try:
            ser.format.line.color.rgb = shades[idx % len(shades)]; ser.format.line.width = Pt(2.75)
        except Exception: pass
        ser.has_data_labels = True; dl = ser.data_labels; dl.show_value = True
        dl.position = XL_LABEL_POSITION.OUTSIDE_END; dl.font.size = Pt(11); dl.font.name = FONT; dl.number_format = '0'
    tb(s, 8.0, 5.35, 4.63, 0.35, "原生占位图 · 双击改数", 12, True, GRAY)
    tb(s, 8.0, 5.78, 4.63, 0.9, spec["read"], 18, True, BLACK, leading=1.25)
    notes(s, spec["note"] + " 镂空图表位：外部图表贴入左侧虚线框，右侧原生图保留可编辑口径。")

def photo_page(prs, deck, page=5):
    spec = deck["photo"]; s = blank(prs); header(s, deck, spec["title"], page)
    slot(s, deck, 0.7, 2.05, 7.6, 4.5, "照片位（镂空）", spec["slot"])
    tb(s, 0.7, 6.62, 7.6, 0.3, spec["caption"], 11, False, GRAY)
    for i, row in enumerate(spec["rows"]):
        y = 2.45 + i*1.55
        tb(s, 8.75, y, 0.75, 0.55, f"0{i+1}", 22, True, deck["accent"])
        tb(s, 9.6, y-0.02, 3.05, 1.15, row, 20, True, BLACK, leading=1.25)
        if i == 0: rect(s, 8.75, y+1.18, 3.88, 0.014, LGRAY)
    notes(s, spec["note"] + " 照片替换后检查：不拉伸、不遮脸、图注写明时间地点来源。")

def compare(prs, deck, page=6):
    spec = deck["compare"]; s = blank(prs); header(s, deck, spec["title"], page)
    rect(s, 0.7, 2.3, 5.75, 0.014, LGRAY); tb(s, 0.7, 2.48, 5.75, 0.35, "避开", 13, True, GRAY)
    tb(s, 0.7, 2.92, 5.65, 0.8, spec["left"], 23, True, GRAY, leading=1.2)
    rect(s, 6.88, 2.3, 5.75, 1.55, deck["accent"]); tb(s, 7.18, 2.48, 5.1, 0.35, "选它", 13, True, WHITE)
    tb(s, 7.18, 2.92, 5.15, 0.8, spec["right"], 23, True, WHITE, leading=1.2)
    for i, row in enumerate(spec["rows"]):
        y = 4.35 + i*1.18
        tb(s, 0.7, y, 0.85, 0.55, f"0{i+2}", 22, True, deck["accent"])
        tb(s, 1.75, y-0.02, 10.85, 0.8, row, 23, True, BLACK, leading=1.2)
        if i == 0: rect(s, 0.7, y+0.9, 11.93, 0.014, LGRAY)
    notes(s, spec["note"])

def next_page(prs, deck, page=7):
    rows, note = deck["next"]; s = blank(prs); header(s, deck, "落到人：下一步谁做、何时交", page)
    tb(s, 1.75, 1.95, 6.2, 0.35, "下一步", 12, True, GRAY)
    tb(s, 8.35, 1.95, 2.0, 0.35, "责任人", 12, True, GRAY)
    tb(s, 10.75, 1.95, 1.85, 0.35, "期限", 12, True, GRAY, PP_ALIGN.RIGHT)
    for i,(act,owner,when) in enumerate(rows):
        y = 2.5 + i*1.35
        tb(s, 0.7, y, 0.85, 0.55, f"0{i+1}", 24, True, deck["accent"])
        tb(s, 1.75, y-0.02, 6.3, 0.85, act, 23, True, BLACK, leading=1.2)
        tb(s, 8.35, y+0.02, 2.1, 0.6, owner, 20, True, deck["accent"])
        tb(s, 10.6, y+0.02, 2.03, 0.6, when, 20, False, GRAY, PP_ALIGN.RIGHT)
        if i < 2: rect(s, 0.7, y+1.02, 11.93, 0.014, LGRAY)
    notes(s, note)

CHECK = ["镂空位已替换真图","母版页脚页码齐全","标题全是结论句","每页正文≤3行","图表口径已标注","示例数据已换真"]
def checklist8(prs, deck, page=8):
    """第8页检查表：导出前逐项核对前8页（封面到本页），第9页只留行动。"""
    s = blank(prs); header(s, deck, "第8页检查表：前8页逐项打勾", page)
    tb(s, 9.7, 0.22, 2.2, 0.35, "导出前必查", 12, True, deck["accent"], PP_ALIGN.RIGHT)
    for i, item in enumerate(CHECK):
        col, row = i % 2, i // 2; x = 0.7 + col*6.15; y = 2.45 + row*1.42
        sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y+0.06), Inches(0.34), Inches(0.34))
        sh.fill.background(); sh.line.color.rgb = deck["accent"]; sh.line.width = Pt(2.25); sh.shadow.inherit=False
        tb(s, x+0.62, y-0.02, 5.2, 0.7, item, 23, True, BLACK)
        if row < 2 and col == 0: rect(s, 0.7, y+1.08, 11.93, 0.014, LGRAY)
    notes(s, "8页内检查：镂空照片/图表位已替换、母版统一（底栏/页脚/页码/边距）、结论句标题、每页≤3行、口径标注、示例换真；另查字体、PDF导出、文件名。")

def closing(prs, deck, page=9):
    spec = deck["closing"]; s = blank(prs); a = deck["accent"]
    rect(s, 0, 0, 0.28, 7.42, a)
    tb(s, 0.95, 1.15, 11.5, 0.4, deck["kicker"], 14, True, a)
    tb(s, 0.92, 1.85, 11.6, 1.9, spec["title"], 42, True, BLACK, leading=1.18)
    tb(s, 0.95, 4.15, 11.4, 0.6, spec["line"], 20, False, GRAY)
    rect(s, 0.95, 5.35, 11.4, 0.016, LGRAY)
    tb(s, 0.95, 5.6, 11.4, 0.45, spec["cta"], 16, True, a)
    tb(s, 11.9, 7.08, 0.75, 0.3, "09 / 09", 10.5, False, GRAY, PP_ALIGN.RIGHT)
    notes(s, spec["note"])

DECKS = [
 dict(file="01-临床研究.pptx", accent=C("0E7490"), kicker="临床研究 · 示例",
  footer="母版统一 · 临床研究：疗效与安全并报，镂空位换真图再导出",
  title="先报疗效\n再报安全", subtitle="设计、终点、结果、局限，一页讲清",
  meta="方案编号：＿＿＿　｜　阶段：＿＿＿　｜　数据为示例",
  cover_slot="替换为研究中心照\n竖版裁切 · 团队入镜",
  cover_note="证据：数据为示例结构，正式汇报换真实结果，标注注册号、样本量与统计方法；不构成诊疗建议。",
  conclusion=dict(title="一句话结论：主要终点达成，安全可控",
   items=[("主要终点","预设终点先报，不挑结果"),("安全性","不良事件分级交代"),("适用人群","结论在谁身上成立")],
   slot="替换为主要终点森林图\n或中心现场照",
   note="结论页：终点、安全、人群三件套；证据位放森林图，注册与伦理批件号放备注。"),
  story=dict(title="故事线：假设→入组→随访→分析",
   beats=[("研究假设","问题来自临床缺口"),("入组标准","纳排标准写死"),("随访管理","脱落率主动报"),("统计分析","预设方法不事后改")],
   line="一句话故事：临床研究拼的是方案执行力。",
   note="故事线四拍：假设、入组、随访、分析。每页对应一拍。"),
  chart=dict(title="看清疗效：试验组应答率更高", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["对照组","低剂量","高剂量"], series=[("应答率%（示例）",(28,41,52))],
   slot="贴入主要终点结果图\n标注置信区间",
   unit="镂空图表位 · 应答率 %（示例，p值见备注）",
   read="高剂量增益明显\n安全性同步看下页",
   note="证据（示例）：样本量、置信区间、p值、分析集定义放备注；示例数据不可引用。"),
  photo=dict(title="证据页：中心现场经得起稽查",
   slot="替换为中心访视照\n横版 · 记录入镜",
   caption="图注：中心 / 日期 / 环节（替换后补全）",
   rows=["现场照证明流程落地","原始记录与CRF对应","受试者隐私先脱敏"],
   note="证据（示例）：稽查轨迹与照片对应编号放备注；涉及受试者信息一律脱敏。"),
  compare=dict(title="砍掉挑结果汇报：换成预设叙事", left="只报阳性亚组，藏阴性终点", right="预设终点全报，亚组标探索",
   rows=["选择性报告毁可信度","预设分析才算证据"],
   note="证据（示例）：统计分析计划版本与锁定日期放备注。"),
  next=([("锁数据库：清理疑问项","数据管理","本月内"),("写CSR：局限先行","医学写作","两周内"),("报伦理：结果回告","主要研究者","结题前")],
   "证据：锁库清单与疑问项关闭率放备注；未锁库不下定论。"),
  closing=dict(title="疗效与安全已并报\n欢迎追问方法", line="局限主动交代，数据可溯源。",
   cta="下一步：锁库 → 写CSR → 结果回告",
   note="结尾：重申数据边界与注册信息，不构成诊疗建议。")),
 dict(file="02-市场营销.pptx", accent=C("DB2777"), kicker="市场营销 · 示例",
  footer="母版统一 · 市场营销：先讲用户再讲渠道，镂空位换真图再导出",
  title="先讲用户\n再讲渠道", subtitle="人群、卖点、转化、复盘，一页讲清",
  meta="产品：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot="替换为用户场景照\n竖版裁切 · 产品入镜",
  cover_note="证据：数据为示例结构，正式汇报换真实投放数据并注明归因口径。",
  conclusion=dict(title="一句话结论：转化跑通，成本可控",
   items=[("目标人群","谁在买先讲清"),("核心卖点","一句话打动人"),("转化成本","获客成本如实报")],
   slot="替换为投放素材截图\n或用户反馈墙",
   note="结论页：人群、卖点、成本三件套；证据位放素材与反馈，归因口径放备注。"),
  story=dict(title="故事线：洞察→定位→投放→复盘",
   beats=[("用户洞察","痛点来自访谈"),("定位卖点","差异点只留一个"),("渠道投放","预算按转化分配"),("数据复盘","砍掉无效渠道")],
   line="一句话故事：营销拼的不是声量，是转化。",
   note="故事线四拍：洞察、定位、投放、复盘。每页对应一拍。"),
  chart=dict(title="看清渠道：短视频转化最高", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["短视频","图文","搜索","线下"], series=[("转化率%（示例）",(6,4,5,3))],
   slot="贴入投放后台截图\n注明统计周期",
   unit="镂空图表位 · 转化率 %（示例，口径见备注）",
   read="短视频转化领先\n预算向它倾斜",
   note="证据（示例）：归因窗口、去重规则、样本量放备注；示例数据不可引用。"),
  photo=dict(title="证据页：用户现场比报表真实",
   slot="替换为用户使用照\n横版 · 场景入镜",
   caption="图注：人群 / 场景 / 日期（替换后补全）",
   rows=["现场照证明真需求","原话引用标注来源","肖像使用先授权"],
   note="证据（示例）：访谈记录与照片对应放备注；用户原话不改义。"),
  compare=dict(title="砍掉全渠道铺量：换成聚焦打法", left="每个渠道都投，预算摊薄", right="主渠道打透，再复制扩张",
   rows=["声量大不等于卖得动","转化验证后再放大"],
   note="证据（示例）：渠道预算分配表放备注；砍掉渠道须有数据依据。"),
  next=([("加预算：主渠道扩量","投放负责人","本周内"),("做素材：三版卖点测试","内容团队","两周内"),("建私域：复购触达","运营","本月内")],
   "证据：素材测试计划与停投标准放备注；未验证不扩量。"),
  closing=dict(title="转化已跑通\n下一步放大", line="成本红线写死，超线自动停投。",
   cta="下一步：扩量 → 素材测试 → 复购运营",
   note="结尾：预算、红线、复盘节奏当场确认。")),
 dict(file="03-教育培训.pptx", accent=C("15803D"), kicker="教育培训 · 示例",
  footer="母版统一 · 教育培训：先讲学会再讲课时，镂空位换真图再导出",
  title="先讲学会\n再讲课时", subtitle="目标、路径、测评、反馈，一页讲清",
  meta="课程：＿＿＿　｜　学员：＿＿＿　｜　数据为示例",
  cover_slot="替换为课堂现场照\n竖版裁切 · 学员入镜",
  cover_note="证据：数据为示例结构，正式汇报换真实测评结果并注明试卷难度与样本。",
  conclusion=dict(title="一句话结论：目标达成，短板定位",
   items=[("学习目标","结课能做什么"),("测评结果","前后测对比先报"),("待补短板","没学会的说清")],
   slot="替换为课堂作品墙\n或测评分布图",
   note="结论页：目标、测评、短板三件套；证据位放作品或分布图，试卷信息放备注。"),
  story=dict(title="故事线：诊断→教学→练习→测评",
   beats=[("学情诊断","起点先摸清"),("分层教学","难度按人调整"),("刻意练习","错题反复练"),("结课测评","用结果验收")],
   line="一句话故事：培训拼的不是讲完，是学会。",
   note="故事线四拍：诊断、教学、练习、测评。每页对应一拍。"),
  chart=dict(title="看清进步：后测均分明显提升", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["前测","中测","后测"], series=[("均分（示例）",(52,68,81))],
   slot="贴入成绩分布图\n标注样本量",
   unit="镂空图表位 · 均分（示例，试卷见备注）",
   read="后测提升近三成\n尾部学员需补练",
   note="证据（示例）：试卷难度、样本量、缺考处理放备注；示例数据不可引用。"),
  photo=dict(title="证据页：课堂作品证明真学会",
   slot="替换为学员作品照\n横版 · 过程入镜",
   caption="图注：学员 / 任务 / 日期（替换后补全）",
   rows=["作品证明能力落地","过程照对应教学环节","学员出镜先征得同意"],
   note="证据（示例）：作品评分标准与照片对应放备注。"),
  compare=dict(title="砍掉满堂灌：换成练测闭环", left="讲满课时，学会没人管", right="讲练测循环，错题当堂清",
   rows=["课时不等于效果","测评才对应交付"],
   note="证据（示例）：课时分配与测评节点放备注。"),
  next=([("补练营：尾部学员加练","班主任","结课后一周"),("改课件：错题点重讲","教研","下期开课前"),("访谈学员：收集反馈","运营","本月内")],
   "证据：补练名单与反馈记录放备注；未测评不承诺效果。"),
  closing=dict(title="学会已验证\n短板有补练", line="测评结果与补练安排，备注页全公开。",
   cta="下一步：补练 → 改课件 → 下期招生",
   note="结尾：效果边界与补练安排当场确认。")),
 dict(file="04-供应链.pptx", accent=C("B45309"), kicker="供应链 · 示例",
  footer="母版统一 · 供应链：先讲交付再讲库存，镂空位换真图再导出",
  title="先讲交付\n再讲库存", subtitle="需求、产能、库存、风险，一页讲清",
  meta="品类：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot="替换为仓库/产线照\n竖版裁切 · 货架入镜",
  cover_note="证据：数据为示例结构，正式汇报换真实运营数据并注明统计口径。",
  conclusion=dict(title="一句话结论：准时交付，库存健康",
   items=[("交付表现","准时率先报"),("库存水平","周转天数交代"),("主要风险","断供点提前暴露")],
   slot="替换为仓库全景照\n或交付看板截图",
   note="结论页：交付、库存、风险三件套；证据位放看板，口径放备注。"),
  story=dict(title="故事线：预测→采购→生产→配送",
   beats=[("需求预测","滚动预测周更新"),("采购备料","长周期件先锁"),("生产排程","瓶颈工序先排"),("仓配配送","时效分级承诺")],
   line="一句话故事：供应链拼的不是囤货，是节奏。",
   note="故事线四拍：预测、采购、生产、配送。每页对应一拍。"),
  chart=dict(title="看清周转：库存天数持续下降", type=XL_CHART_TYPE.LINE_MARKERS,
   cats=["1月","2月","3月","4月"], series=[("周转天数（示例）",(45,40,36,32))],
   slot="贴入ERP库存报表\n注明统计口径",
   unit="镂空图表位 · 周转天数（示例，口径见备注）",
   read="周转快了13天\n现金占用同步降",
   note="证据（示例）：库存口径、在途是否计入放备注；示例数据不可引用。"),
  photo=dict(title="证据页：仓内现场决定履约质量",
   slot="替换为分拣现场照\n横版 · 通道入镜",
   caption="图注：仓库 / 班次 / 日期（替换后补全）",
   rows=["现场照证明流程落地","库位标识与系统对应","安全规范同页交代"],
   note="证据（示例）：盘点记录与照片对应放备注；差异项单独说明。"),
  compare=dict(title="砍掉囤货保供：换成柔性补货", left="大批量囤货，现金被占死", right="小批量快补，预测滚动修",
   rows=["库存高不等于安全","柔性才对应波动"],
   note="证据（示例）：补货参数与安全库存算法放备注。"),
  next=([("锁长周期件：框架订单","采购","本周内"),("清滞销品：促销出清","运营","本月内"),("备双供应商：关键件","供应链负责人","季度内")],
   "证据：供应商清单与替代验证放备注；未验证不切换。"),
  closing=dict(title="交付稳、库存降\n风险有预案", line="断供预案与替代清单，备注页全公开。",
   cta="下一步：锁料 → 清滞销 → 双供应商",
   note="结尾：交付承诺与风险预案当场确认。")),
 dict(file="05-客户成功.pptx", accent=C("0369A1"), kicker="客户成功 · 示例",
  footer="母版统一 · 客户成功：先讲价值再讲续约，镂空位换真图再导出",
  title="先讲价值\n再讲续约", subtitle="上线、采用、成效、续约，一页讲清",
  meta="客户分层：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot="替换为客户现场照\n竖版裁切 · 团队入镜",
  cover_note="证据：数据为示例结构，正式汇报换真实客户数据并注明统计口径，客户信息先脱敏。",
  conclusion=dict(title="一句话结论：价值兑现，续约可期",
   items=[("价值兑现","客户省了什么先报"),("采用深度","活跃与功能使用"),("续约风险","流失信号提前报")],
   slot="替换为客户成功案例照\n或健康度看板",
   note="结论页：价值、采用、风险三件套；证据位放看板，客户口径放备注。"),
  story=dict(title="故事线：上线→采用→成效→续约",
   beats=[("快速上线","首价值两周内"),("推动采用","关键用户先激活"),("量化成效","用客户口径算账"),("续约扩张","价值复盘再谈价")],
   line="一句话故事：客户成功拼的不是关系，是价值。",
   note="故事线四拍：上线、采用、成效、续约。每页对应一拍。"),
  chart=dict(title="看清健康度：高风险客户在减少", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["健康","关注","高风险"], series=[("客户数（示例）",(64,24,12))],
   slot="贴入健康度看板截图\n注明评分规则",
   unit="镂空图表位 · 客户数（示例，规则见备注）",
   read="高风险只剩一成\n逐户有挽回计划",
   note="证据（示例）：健康度评分规则、统计范围放备注；示例数据不可引用。"),
  photo=dict(title="证据页：客户现场证明真在用",
   slot="替换为客户使用照\n横版 · 场景入镜",
   caption="图注：客户 / 场景 / 日期（脱敏后补全）",
   rows=["现场照证明真采用","客户原话标注来源","案例发布先获授权"],
   note="证据（示例）：访谈记录与照片对应放备注；未授权案例不对外。"),
  compare=dict(title="砍掉到期才谈续约：换成价值复盘", left="合同到期前才上门谈价", right="季度复盘价值，续约水到渠成",
   rows=["临期谈判最被动","价值证据对应价格"],
   note="证据（示例）：复盘模板与价值测算口径放备注。"),
  next=([("挽回高风险：逐户计划","客户成功经理","两周内"),("做价值复盘：头部客户","客户成功团队","本月内"),("推新功能：采用率目标","产品与CS","季度内")],
   "证据：高风险客户清单与计划放备注；未确认价值不承诺续约率。"),
  closing=dict(title="价值已兑现\n续约有依据", line="健康度与挽回计划，备注页全公开。",
   cta="下一步：挽回 → 复盘 → 扩张",
   note="结尾：续约目标与风险客户当场确认。")),
]

def build(deck):
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    apply_master(prs, deck)
    cover(prs, deck); conclusion(prs, deck); story(prs, deck); chart_slot_page(prs, deck)
    photo_page(prs, deck); compare(prs, deck); next_page(prs, deck); checklist8(prs, deck); closing(prs, deck)
    assert len(prs.slides._sldIdLst) == 9
    path = os.path.join(OUT, deck["file"]); prs.save(path); print("saved", path)

if __name__ == "__main__":
    for d in DECKS: build(d)

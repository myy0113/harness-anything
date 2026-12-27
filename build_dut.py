# -*- coding: utf-8 -*-
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

W, H = 13.333, 7.5
FONT = "Microsoft YaHei"
EN = "Arial"

BLUE  = RGBColor(0x29, 0x6F, 0xB7)
BLUE2 = RGBColor(0x48, 0x84, 0xC2)
BLUED = RGBColor(0x16, 0x3F, 0x66)
DEEP  = RGBColor(0x12, 0x31, 0x4F)
INK   = RGBColor(0x1B, 0x27, 0x33)
GRAY  = RGBColor(0x5B, 0x68, 0x75)
LGRAY = RGBColor(0x86, 0x94, 0xA2)
LINE  = RGBColor(0xD9, 0xE2, 0xEA)
TINT  = RGBColor(0xED, 0xF3, 0xF9)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

prs = Presentation()
prs.slide_width = Inches(W)
prs.slide_height = Inches(H)
BLANK = prs.slide_layouts[6]

ML, MR = 1.0, 12.33
CW = MR - ML


def slide():
    s = prs.slides.add_slide(BLANK)
    f = s.background.fill
    f.solid()
    f.fore_color.rgb = WHITE
    return s


def _ea(run, name=FONT):
    rPr = run._r.get_or_add_rPr()
    if rPr.find(qn("a:ea")) is not None:
        return
    ea = rPr.makeelement(qn("a:ea"), {"typeface": name})
    latin = rPr.find(qn("a:latin"))
    (latin.addnext(ea) if latin is not None else rPr.append(ea))


def style(run, size=10, bold=False, color=GRAY, name=FONT, spacing=None):
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.name = name
    f.color.rgb = color
    _ea(run, name)
    if spacing:
        run._r.get_or_add_rPr().set("spc", str(int(spacing * 100)))


def text(s, x, y, w, h, items, anchor=MSO_ANCHOR.TOP, wrap=True):
    box = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = it.get("align", PP_ALIGN.LEFT)
        p.line_spacing = it.get("line", 1.4)
        if it.get("space_before"):
            p.space_before = Pt(it["space_before"])
        if it.get("space_after") is not None:
            p.space_after = Pt(it["space_after"])
        if it.get("marker"):
            r0 = p.add_run()
            r0.text = it["marker"]
            style(r0, it.get("marker_size", 7), True, it.get("marker_color", BLUE), EN)
        r = p.add_run()
        r.text = it["text"]
        style(r, it.get("size", 10), it.get("bold", False), it.get("color", GRAY),
              EN if it.get("en") else FONT, it.get("spacing"))
    return box


def rect(s, x, y, w, h, fill=None, line=None, lw=0.75, alpha=None):
    sp = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    st = sp._element.find(qn("p:style"))
    if st is not None:
        sp._element.remove(st)
    sp.shadow.inherit = False
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
        if alpha is not None:
            clr = sp.fill._xPr.find(qn("a:solidFill"))[0]
            clr.append(clr.makeelement(qn("a:alpha"), {"val": str(int(alpha * 1000))}))
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(lw)
    sp.text_frame.word_wrap = True
    return sp


def chrome(s, page):
    rect(s, 0, 0, W, 0.11, fill=BLUE)
    text(s, ML, 0.40, 5.6, 0.24,
         [dict(text="大连理工大学　校团委科创部", size=8.5, color=LGRAY, spacing=1.4)])
    text(s, MR - 4.6, 0.40, 4.6, 0.24,
         [dict(text="2026—2027 学年（上）工作述职", size=8.5, color=LGRAY, align=PP_ALIGN.RIGHT)])
    rect(s, ML, 7.02, CW, 0.008, fill=LINE)
    text(s, ML, 7.14, 6.0, 0.22,
         [dict(text="特色竞赛策划中心　·　马跃懿", size=8, color=LGRAY)])
    text(s, MR - 1.6, 7.14, 1.6, 0.22,
         [dict(text="%02d / 06" % page, size=8, color=LGRAY, align=PP_ALIGN.RIGHT)])


def head(s, idx, title, kicker):
    rect(s, ML, 0.82, 0.075, 0.44, fill=BLUE)
    text(s, ML + 0.28, 0.74, 9.4, 0.5, [dict(text=title, size=24, bold=True, color=DEEP, line=1.15)])
    text(s, ML + 0.30, 1.22, 9.4, 0.24, [dict(text=kicker, size=8.2, color=LGRAY, spacing=1.5)])
    text(s, MR - 0.8, 0.80, 0.8, 0.4,
         [dict(text=idx, size=12, bold=True, color=RGBColor(0xC3, 0xD5, 0xE6), align=PP_ALIGN.RIGHT, en=True)])
    rect(s, ML, 1.52, CW, 0.008, fill=LINE)


# =============================== 封面 ===============================
s = slide()
rect(s, 8.55, 0, W - 8.55, H, fill=BLUE)
rect(s, 8.55, 0, 0.06, H, fill=BLUED)

text(s, 9.95, 1.05, 2.9, 0.24,
     [dict(text="DALIAN UNIVERSITY OF TECHNOLOGY", size=6.4, color=WHITE, spacing=1.8)])
text(s, 9.95, 1.28, 2.9, 0.24,
     [dict(text="EST. 1949", size=6.4, color=RGBColor(0xC4, 0xDA, 0xEE), spacing=1.8)])
rect(s, 9.95, 1.60, 0.55, 0.03, fill=WHITE, alpha=70)

text(s, 9.95, 5.90, 2.9, 0.24,
     [dict(text="校　训", size=7.2, color=RGBColor(0xC4, 0xDA, 0xEE), spacing=2.0)])
text(s, 9.95, 6.18, 3.0, 0.9,
     [dict(text="海纳百川　自强不息", size=13, color=WHITE, line=1.75),
      dict(text="厚德笃学　知行合一", size=13, color=WHITE, line=1.75)])

text(s, ML, 1.02, 7.0, 0.28,
     [dict(text="大连理工大学　校团委科创部", size=10.5, bold=True, color=BLUE, spacing=1.2)])
rect(s, ML, 1.44, 6.9, 0.008, fill=LINE)

text(s, ML, 2.42, 7.0, 0.34,
     [dict(text="2026—2027 学年（上）", size=14, bold=True, color=BLUE, spacing=1.2)])
text(s, ML, 2.86, 7.2, 1.1, [dict(text="工作述职汇报", size=48, bold=True, color=DEEP, line=1.1)])
text(s, ML, 4.26, 7.0, 0.4,
     [dict(text="“挑战杯”系列赛事赛务对接与材料审核", size=13, color=GRAY, line=1.4)])
text(s, ML, 4.78, 7.0, 0.3,
     [dict(text="揭榜挂帅　·　雄安　·　徐汇　三线并行　|　国赛现场服务", size=9.6, color=LGRAY, line=1.4)])

rect(s, ML, 6.12, 6.9, 0.008, fill=LINE)
text(s, ML, 6.32, 7.0, 0.8, [
    dict(text="述职人　马跃懿　　2024 级　　特色竞赛策划中心", size=10.5, bold=True, color=INK, line=1.5),
    dict(text="2026 年 12 月", size=9, color=LGRAY, line=1.5),
])

# ============================ 02 岗位与主线 ============================
s = slide()
chrome(s, 2)
head(s, "01", "岗位职责与工作主线", "POSITION　·　OVERVIEW")

text(s, ML, 1.74, CW - 0.1, 0.78, [
    dict(text="现于校团委科创部特色竞赛策划中心履职，负责“挑战杯”系列赛事的赛务对接与材料审核，已连续三个学期承担挑战杯专项赛工作。"
              "本学期同时统管揭榜挂帅、雄安、徐汇三线，并穿插国赛特等奖材料复核，按“迎新—打磨—现场”三段节奏推进。",
         size=10.6, color=GRAY, line=1.68),
])

rect(s, ML, 2.62, CW, 1.30, fill=TINT)
kpis = [("100", "人次", "百团大战赛事咨询接待"),
        ("50", "余支", "东北振兴专项赛资格审查"),
        ("120", "余支", "缺项队伍逐一提醒补正"),
        ("3", "个赛区", "首轮报送节点全部零逾期")]
for i, (num, unit, label) in enumerate(kpis):
    cx = ML + 0.40 + i * 2.86
    text(s, cx, 2.80, 1.6, 0.55, [dict(text=num, size=32, bold=True, color=BLUE, line=1.0, en=True)])
    text(s, cx + 0.10 + len(num) * 0.22, 3.04, 0.8, 0.24,
         [dict(text=unit, size=8.5, color=GRAY, line=1.0)])
    text(s, cx, 3.42, 2.35, 0.3, [dict(text=label, size=8.8, color=GRAY, line=1.3)])
    if i:
        rect(s, cx - 0.28, 2.84, 0.008, 0.86, fill=RGBColor(0xD3, 0xDF, 0xEA))

text(s, ML, 4.22, 3.0, 0.24, [dict(text="工 作 主 线", size=8.4, bold=True, color=BLUE, spacing=2.0)])
rect(s, ML + 1.08, 4.34, CW - 1.08, 0.008, fill=LINE)

tl = [("09", "迎新招新 · 材料前置", "百团大战展位值守与干事招新；东北振兴专项赛资格审查、揭榜挂帅材料归集，前端形式审查全部完成。"),
      ("10", "内部建设 · 主体赛打磨", "部门例会与两场业务培训统一执行标准；主体赛入围团队打磨会，形成“会议—清单—回收”闭环。"),
      ("11", "国赛现场 · 专项深跟", "第 15 届“挑战杯”国赛现场保障；专项赛团队中期反馈与项目打磨，特等奖申报材料终审复核。")]
for i, (m, t, d) in enumerate(tl):
    cx = ML + i * 3.82
    if i:
        rect(s, cx - 0.30, 4.62, 0.008, 1.95, fill=LINE)
    text(s, cx, 4.86, 1.2, 0.5, [dict(text=m, size=22, bold=True, color=RGBColor(0x9D, 0xBC, 0xD6), line=1.0, en=True)])
    text(s, cx + 0.50, 5.00, 1.2, 0.24, [dict(text="月", size=9, color=LGRAY, line=1.0)])
    text(s, cx, 5.34, 3.3, 0.3, [dict(text=t, size=12, bold=True, color=INK, line=1.2)])
    text(s, cx, 5.72, 3.28, 0.9, [dict(text=d, size=9.5, color=GRAY, line=1.7)])

# =============================== 03 九月 ===============================
s = slide()
chrome(s, 3)
head(s, "02", "九月　迎新招新与材料前置审查", "SEPTEMBER　·　RECRUITMENT & PRE-REVIEW")
text(s, ML, 1.72, CW, 0.3,
     [dict(text="以迎新招新开局，同步启动三项赛事材料归集，把住报送材料的第一道关口。", size=9.8, color=GRAY, line=1.3)])

cards = [
    ("01", "百团大战与干事招新", [
        "全程值守科创部展位，承担展位布置、赛事宣讲、新生咨询接待与意向信息登记，累计接待咨询 100 人次。",
        "协同完成两轮招新面试，负责候场引导、面试记录与综合表现初评。",
        "面向新生系统介绍挑战杯系列赛事，完成新一届干事筛选储备。",
    ], "咨询接待 100 人次　·　干事储备到位"),
    ("02", "东北振兴专项赛资格审查", [
        "依据准入规则，逐份核验 50 余支队伍的学籍信息、指导教师资质、作品附件及盖章材料。",
        "梳理形成存疑清单，逐一反馈各领队，跟踪补正到位。",
        "完成前端形式审查，把住报送材料第一道关口，为后续评审留出时间。",
    ], "50 余支队伍完成形式审查"),
    ("03", "专项赛材料跟进与收集", [
        "启动揭榜挂帅专项赛材料归集，下发报送通知、回收报名书与佐证附件、核对版本编号。",
        "建立分赛区台账，对 120 余支缺项队伍逐一提醒补正。",
        "保障三个赛区首轮报送节点零逾期，为赛事初评争取时间。",
    ], "120 余支缺项补正　·　零逾期"),
]
cw, gap, cy, ch = 3.63, 0.22, 2.10, 4.34
for i, (num, title, bullets, res) in enumerate(cards):
    x = ML + i * (cw + gap)
    rect(s, x, cy, cw, ch, fill=WHITE, line=LINE, lw=0.9)
    rect(s, x, cy, cw, 0.055, fill=BLUE)
    text(s, x + 0.30, cy + 0.30, 0.6, 0.22,
         [dict(text=num, size=8.5, bold=True, color=BLUE, line=1.0, spacing=1.4, en=True)])
    text(s, x + 0.30, cy + 0.56, cw - 0.60, 0.60,
         [dict(text=title, size=13, bold=True, color=DEEP, line=1.32)])
    text(s, x + 0.31, cy + 1.16, cw - 0.62, 2.65,
         [dict(text=b, marker="▪  ", marker_size=7, size=9.6, color=GRAY,
               line=1.66, space_after=11) for b in bullets])
    rect(s, x, cy + ch - 0.66, cw, 0.66, fill=TINT)
    text(s, x + 0.30, cy + ch - 0.48, 0.6, 0.2,
         [dict(text="结果", size=7.4, bold=True, color=BLUE, line=1.0, spacing=1.2)])
    text(s, x + 0.30, cy + ch - 0.28, cw - 0.55, 0.26,
         [dict(text=res, size=8.2, bold=True, color=BLUED, line=1.2)])

# =============================== 04 十月 ===============================
s = slide()
chrome(s, 4)
head(s, "03", "十月　内部建设与主体赛项目打磨", "OCTOBER　·　TEAM BUILDING & PROJECT POLISH")

text(s, ML, 1.78, 5.30, 0.32, [dict(text="部门例会与内部培训", size=13.5, bold=True, color=DEEP, line=1.2)])
text(s, ML, 2.20, 5.45, 1.6, [
    dict(text="出席本学期部门第一次全体例会，完整参与两场内部业务培训。", marker="· ", size=10, line=1.66, space_after=7),
    dict(text="系统复盘赛事评审口径、材料审核规范与对外对接流程。", marker="· ", size=10, line=1.66, space_after=7),
    dict(text="形成培训要点清单并同步至所辖赛区台账，新老干事执行标准统一。", marker="· ", size=10, line=1.66),
])
rect(s, ML, 3.94, 5.45, 0.008, fill=LINE)

text(s, ML, 4.12, 5.30, 0.32, [dict(text="挑战杯主体赛打磨会", size=13.5, bold=True, color=DEEP, line=1.2)])
text(s, ML, 4.54, 5.45, 1.6, [
    dict(text="参与主体赛入围团队集中打磨会，协助会场调度、专家意见记录与任务拆解。", marker="· ", size=10, line=1.66, space_after=7),
    dict(text="会后按分工督促队伍依反馈迭代申报书与支撑材料，逐队回收修订版。", marker="· ", size=10, line=1.66, space_after=7),
    dict(text="确保专家意见条条有回应、件件有着落。", marker="· ", size=10, line=1.66),
])

rect(s, ML, 6.06, 5.45, 0.008, fill=RGBColor(0xC9, 0xD8, 0xE6))
stats = [("2", "场", "内部业务培训"), ("1", "份", "培训要点清单"), ("3", "个", "赛区台账同步")]
for i, (n, u, l) in enumerate(stats):
    sx = ML + i * 1.86
    text(s, sx, 6.20, 0.5, 0.28, [dict(text=n, size=11, bold=True, color=BLUE, line=1.0, en=True)])
    text(s, sx + 0.20, 6.24, 0.4, 0.2, [dict(text=u, size=8, color=GRAY, line=1.0)])
    text(s, sx, 6.50, 1.80, 0.22, [dict(text=l, size=8.4, color=GRAY, line=1.0)])

PX, PW = 6.95, MR - 6.95
rect(s, PX, 1.80, PW, 4.92, fill=DEEP)
text(s, PX + 0.46, 2.12, 4.0, 0.24, [dict(text="闭 环 机 制", size=8, bold=True, color=BLUE2, spacing=2.0)])
text(s, PX + 0.46, 2.40, PW - 0.9, 0.4,
     [dict(text="会议 — 清单 — 回收", size=17, bold=True, color=WHITE, line=1.2)])

flow = [("01", "会议", "会场调度、专家意见记录、修改任务拆解"),
        ("02", "清单", "逐队下发反馈清单，明确责任人与时限"),
        ("03", "回收", "迭代申报书与支撑材料，逐版比对归档")]
for i, (n, t, d) in enumerate(flow):
    yy = 3.14 + i * 1.02
    text(s, PX + 0.46, yy, 0.5, 0.24, [dict(text=n, size=9, bold=True, color=BLUE2, line=1.0, en=True)])
    text(s, PX + 1.02, yy - 0.04, 0.9, 0.3, [dict(text=t, size=11, bold=True, color=WHITE, line=1.2)])
    text(s, PX + 1.94, yy - 0.02, PW - 2.4, 0.5, [dict(text=d, size=9, color=RGBColor(0xC8, 0xD8, 0xE6), line=1.5)])
rect(s, PX + 0.46, 5.98, PW - 0.92, 0.008, fill=RGBColor(0x3A, 0x5A, 0x7C))
text(s, PX + 0.46, 6.12, PW - 0.92, 0.34,
     [dict(text="专家意见条条有回应、件件有着落", size=9.6, bold=True, color=RGBColor(0xA9, 0xC4, 0xDC), line=1.3)])

# ============================== 05 十一月 ==============================
s = slide()
chrome(s, 5)
head(s, "04", "十一月　国赛现场服务与专项赛深度跟进", "NOVEMBER　·　NATIONAL FINALS & DEEP FOLLOW-UP")

LX, LW = ML, 5.95
rect(s, LX, 1.80, LW, 4.92, fill=TINT)
rect(s, LX, 1.80, 0.05, 4.92, fill=BLUE)
text(s, LX + 0.44, 2.00, 4.2, 0.24, [dict(text="第 15 届", size=8.6, bold=True, color=BLUE, spacing=1.6)])
text(s, LX + 0.44, 2.24, LW - 0.8, 0.34,
     [dict(text="“挑战杯”国赛现场赛事服务", size=15.5, bold=True, color=DEEP, line=1.2)])
text(s, LX + 0.44, 2.68, LW - 0.8, 0.26,
     [dict(text="中国大学生创业计划竞赛　|　部门志愿者", size=8.6, color=LGRAY, line=1.2)])
rect(s, LX + 0.44, 3.02, LW - 0.88, 0.008, fill=RGBColor(0xD3, 0xDF, 0xEA))

text(s, LX + 0.44, 3.16, LW - 0.88, 1.9, [
    dict(text="承担国赛现场保障，负责赛道引导与评委动线维护。", marker="· ", size=10, line=1.66, space_after=8),
    dict(text="参赛队伍候场调度、物料分发与现场秩序维护。", marker="· ", size=10, line=1.66, space_after=8),
    dict(text="现场突发情况协同处置，全程服从组委会统一调度。", marker="· ", size=10, line=1.66, space_after=8),
    dict(text="以校旗为标识完成本校与外校队伍的现场衔接。", marker="· ", size=10, line=1.66),
])

text(s, LX + 0.44, 4.84, 3.0, 0.22,
     [dict(text="现 场 五 项 动 作", size=7.6, bold=True, color=BLUE, spacing=1.4)])
for i, tg in enumerate(["赛道引导", "评委动线", "候场调度", "物料分发", "应急协同"]):
    tx = LX + 0.44 + i * 1.03
    rect(s, tx, 5.12, 0.97, 0.32, fill=WHITE, line=RGBColor(0xD3, 0xDF, 0xEA), lw=0.75)
    text(s, tx, 5.18, 0.97, 0.22,
         [dict(text=tg, size=8.4, color=BLUED, line=1.0, align=PP_ALIGN.CENTER)])

rect(s, LX + 0.44, 5.78, LW - 0.88, 0.008, fill=RGBColor(0xD3, 0xDF, 0xEA))
meta = [("岗位", "现场保障组"), ("时间", "赛事全程"), ("身份", "部门志愿者")]
for i, (k, v) in enumerate(meta):
    mx = LX + 0.44 + i * 1.78
    text(s, mx, 5.96, 0.4, 0.2, [dict(text=k, size=8, color=LGRAY, line=1.0)])
    text(s, mx + 0.42, 5.94, 1.3, 0.24, [dict(text=v, size=9, bold=True, color=BLUED, line=1.0)])

RX, RW = 7.30, MR - 7.30
text(s, RX, 1.80, RW, 0.32, [dict(text="专项赛团队跟进与项目打磨", size=13.5, bold=True, color=DEEP, line=1.2)])
text(s, RX, 2.20, RW, 1.5, [
    dict(text="持续对接揭榜挂帅入围团队，传达组委会中期反馈，组织线上打磨沟通。", marker="· ", size=10, line=1.62, space_after=6),
    dict(text="跟踪技术说明书、演示视频修订进度，逐版比对回收。", marker="· ", size=10, line=1.62, space_after=6),
    dict(text="揭榜挂帅 / 雄安 / 徐汇三线并行，按赛区节点同步台账。", marker="· ", size=10, line=1.62),
])
rect(s, RX, 3.72, RW, 2.60, fill=WHITE, line=RGBColor(0xC9, 0xD8, 0xE6), lw=1.0)
rect(s, RX, 3.72, 0.05, 2.60, fill=BLUE)
text(s, RX + 0.40, 3.72, RW - 0.78, 2.60, [
    dict(text="国 赛 特 等 奖 申 报 材 料 终 审 复 核", size=8.2, bold=True, color=BLUE, spacing=1.4, space_after=13),
    dict(text="配合部长团对申报书、佐证附件、附属视频逐项交叉校对，核查数据一致性、盖章位置与版本编号。",
         size=9.6, color=GRAY, line=1.66, space_after=13),
    dict(text="终版材料一次性通过审核", size=13, bold=True, color=BLUED, line=1.3),
], anchor=MSO_ANCHOR.MIDDLE)

# ============================== 06 体会 ==============================
s = slide()
chrome(s, 6)
head(s, "05", "履职体会 · 不足与下一步", "REFLECTION　·　GAPS & NEXT STEPS")

text(s, ML, 1.78, 5.4, 0.32, [dict(text="三个场景里的温度", size=13.5, bold=True, color=DEEP, line=1.2)])
scenes = [("9 月", "百团大战，问“专项赛怎么报、有没有实验室能挂靠”的新生明显多于去年。"),
          ("10 月", "打磨会，队伍追着专家改到闭场，回去还发来修订版。"),
          ("11 月", "国赛现场，外校路演时本校学生举着手机记要点——不再是“为交作业凑比赛”，而是真想把课题做出来。")]
for i, (m, t) in enumerate(scenes):
    yy = 2.20 + i * 1.12
    text(s, ML, yy, 0.8, 0.24, [dict(text=m, size=8.6, bold=True, color=BLUE, line=1.0)])
    text(s, ML, yy + 0.24, 5.35, 0.8, [dict(text=t, size=9.4, color=GRAY, line=1.6)])
    rect(s, ML, yy + 0.94, 5.35, 0.006, fill=RGBColor(0xEA, 0xEF, 0xF4))

text(s, ML, 5.72, 5.35, 1.0, [
    dict(text="两年下来，老搭档没散，新干事接得稳。", size=9.6, bold=True, color=DEEP, line=1.6, space_after=4),
    dict(text="第三个学期学到的不只是审表、催材料、对组委会，更是怎么把同学那股热乎劲稳稳接住。",
         size=9.4, color=GRAY, line=1.6),
])

RX, RW = 6.95, MR - 6.95
text(s, RX, 1.78, RW, 0.32, [dict(text="不足　→　下一步举措", size=13.5, bold=True, color=DEEP, line=1.2)])
text(s, RX, 2.24, 2.5, 0.22, [dict(text="现存不足", size=7.8, bold=True, color=LGRAY, spacing=1.4)])
text(s, RX + 2.85, 2.24, 2.5, 0.22, [dict(text="改进举措", size=7.8, bold=True, color=BLUE, spacing=1.4)])
rect(s, RX, 2.50, RW, 0.008, fill=RGBColor(0xC9, 0xD8, 0xE6))

rows = [("赛事政策掌握不够系统，遇口径调整多靠临时请教",
         "梳理常用政策口径，把高频问题固化成答复模板"),
        ("跨赛区并行推进时进度跟踪依赖工作群，缺少统一台账",
         "分赛区台账整合为一张总表，按周更新、按节点预警"),
        ("对参赛团队的了解多停留在材料层面，对项目本身关注不足",
         "审核之外多参与项目讨论，把“审材料”与“懂项目”接起来")]
yy = 2.62
for i, (a, b) in enumerate(rows):
    text(s, RX, yy, 2.62, 1.30, [dict(text=a, size=9.5, color=GRAY, line=1.6)], anchor=MSO_ANCHOR.MIDDLE)
    text(s, RX + 2.70, yy + 0.54, 0.3, 0.24, [dict(text="→", size=10, bold=True, color=BLUE, line=1.0)])
    text(s, RX + 3.02, yy, 2.40, 1.30, [dict(text=b, size=9.5, color=BLUED, line=1.6)], anchor=MSO_ANCHOR.MIDDLE)
    rect(s, RX, yy + 1.30, RW, 0.006, fill=RGBColor(0xEA, 0xEF, 0xF4))
    yy += 1.34

rect(s, RX, 6.62, RW, 0.008, fill=RGBColor(0xC9, 0xD8, 0xE6))
text(s, RX, 6.74, RW, 0.3,
     [dict(text="下学期目标：从“把材料审对”，走向“把项目看懂”。", size=9.4, bold=True, color=BLUED, line=1.3)])

text(s, ML, 6.74, 5.4, 0.3,
     [dict(text="汇报完毕，恳请老师与同事指正。", size=9.2, color=LGRAY, line=1.3)])

prs.save("/workspace/述职汇报-马跃懿-挑战杯工作汇报.pptx")
print("saved")

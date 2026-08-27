# -*- coding: utf-8 -*-
"""
国家电网风格 PPT 通用骨架模板生成器
- 16:9 宽屏
- 配色：国家电网绿（深绿主色 + 亮绿点缀 + 浅绿底纹）
- 输出：国家电网风格PPT模板.pptx
- 所有文字均为占位示例，可直接在 PowerPoint/WPS 中替换
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------- 配色（国家电网视觉识别） ----------
GREEN_DEEP   = RGBColor(0x00, 0x8C, 0x45)   # 国网绿（主色）
GREEN_BRIGHT = RGBColor(0x00, 0xA8, 0x62)   # 亮绿（点缀）
GREEN_LIGHT  = RGBColor(0xE8, 0xF4, 0xEE)   # 浅绿底纹
GREEN_PALE   = RGBColor(0xF3, 0xF9, 0xF6)   # 极浅绿
DARK         = RGBColor(0x22, 0x26, 0x24)   # 正文深灰
GRAY         = RGBColor(0x5A, 0x5F, 0x5C)   # 次要灰
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
LINE         = RGBColor(0xD4, 0xE4, 0xDC)   # 分隔线

FONT = "微软雅黑"

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
SW, SH = prs.slide_width, prs.slide_height


# ---------- 工具函数 ----------
def set_cjk(run, font=FONT):
    """同时设置拉丁与东亚字体，保证中文显示正确"""
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", font)


def slide():
    return prs.slides.add_slide(BLANK)


def rect(s, x, y, w, h, fill=None, line=None, line_w=None, shape=MSO_SHAPE.RECTANGLE):
    sp = s.shapes.add_shape(shape, x, y, w, h)
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = line_w or Pt(1)
    sp.shadow.inherit = False
    return sp


def text(s, x, y, w, h, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         wrap=True, space_after=4):
    """runs: list of dict(text,size,color,bold,italic) 或单段 list-of-list"""
    tb = s.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    # 支持多段落
    if runs and isinstance(runs[0], list):
        paras = runs
    else:
        paras = [runs]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        p.space_before = Pt(0)
        for r in para:
            run = p.add_run(); run.text = r["text"]
            run.font.size = Pt(r.get("size", 18))
            run.font.bold = r.get("bold", False)
            run.font.italic = r.get("italic", False)
            run.font.color.rgb = r.get("color", DARK)
            set_cjk(run)
    return tb


def brand_footer(s, page_no=None):
    """每页底部品牌字 + 页码"""
    rect(s, 0, SH - Inches(0.32), SW, Inches(0.32), fill=GREEN_DEEP)
    text(s, Inches(0.5), SH - Inches(0.32), Inches(6), Inches(0.32),
         [{"text": "国家电网公司  STATE GRID", "size": 10, "color": WHITE, "bold": True}],
         anchor=MSO_ANCHOR.MIDDLE)
    if page_no is not None:
        text(s, SW - Inches(1.4), SH - Inches(0.32), Inches(0.9), Inches(0.32),
             [{"text": f"{page_no:02d}", "size": 10, "color": WHITE, "bold": True}],
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


def logo_badge(s, x, y, scale=1.0):
    """绿色圆形 logo 占位 + 文字"""
    d = Inches(0.62 * scale)
    oval = s.shapes.add_shape(MSO_SHAPE.OVAL, x, y, d, d)
    oval.fill.solid(); oval.fill.fore_color.rgb = GREEN_DEEP
    oval.line.fill.background(); oval.shadow.inherit = False
    text(s, x, y + d*0.18, d, d*0.64,
         [{"text": "SG", "size": 15*scale, "color": WHITE, "bold": True}],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + d + Inches(0.12), y - Inches(0.02), Inches(2.6), Inches(0.66),
         [[{"text": "国家电网", "size": 14*scale, "color": GREEN_DEEP, "bold": True}],
          [{"text": "STATE GRID", "size": 8*scale, "color": GRAY, "bold": True}]],
         anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def content_header(s, tag, title):
    """内容页统一页眉：左侧绿色色块 + 章节标签 + 标题 + 下划线"""
    rect(s, 0, 0, Inches(0.22), SH, fill=GREEN_DEEP)
    text(s, Inches(0.55), Inches(0.42), Inches(6), Inches(0.3),
         [{"text": tag, "size": 12, "color": GREEN_BRIGHT, "bold": True}])
    text(s, Inches(0.55), Inches(0.72), Inches(11.5), Inches(0.7),
         [{"text": title, "size": 26, "color": DARK, "bold": True}])
    rect(s, Inches(0.55), Inches(1.5), Inches(1.5), Inches(0.06), fill=GREEN_DEEP)


# =========================================================
# 1. 封面
# =========================================================
s = slide()
rect(s, 0, 0, SW, SH, fill=WHITE)
# 左侧深绿竖条
rect(s, 0, 0, Inches(0.35), SH, fill=GREEN_DEEP)
# 右下角装饰大绿块（斜切感用矩形拼接）
rect(s, SW - Inches(3.2), SH - Inches(2.4), Inches(3.2), Inches(2.4), fill=GREEN_LIGHT)
rect(s, SW - Inches(3.2), SH - Inches(2.4), Inches(0.5), Inches(2.4), fill=GREEN_BRIGHT)
logo_badge(s, Inches(0.7), Inches(0.55), scale=1.15)
# 主标题
text(s, Inches(0.9), Inches(2.5), Inches(10.5), Inches(1.4),
     [[{"text": "PPT 标题（请替换为你的主标题）", "size": 40, "color": DARK, "bold": True}]],
     anchor=MSO_ANCHOR.MIDDLE)
# 副标题
text(s, Inches(0.92), Inches(3.95), Inches(10), Inches(0.6),
     [{"text": "副标题 / 汇报主题说明（占位）", "size": 20, "color": GRAY}])
# 分隔线
rect(s, Inches(0.92), Inches(4.75), Inches(4.2), Inches(0.04), fill=GREEN_DEEP)
# 底部信息
text(s, Inches(0.92), Inches(5.1), Inches(10), Inches(1.2),
     [[{"text": "汇报人：__________", "size": 14, "color": DARK}],
      [{"text": "汇报单位：__________", "size": 14, "color": DARK}],
      [{"text": "日    期：____年__月__日", "size": 14, "color": DARK}]],
     space_after=6)

# =========================================================
# 2. 目录 / CONTENTS
# =========================================================
s = slide()
rect(s, 0, 0, SW, SH, fill=WHITE)
rect(s, 0, 0, Inches(0.22), SH, fill=GREEN_DEEP)
text(s, Inches(0.7), Inches(0.6), Inches(6), Inches(0.4),
     [{"text": "目录", "size": 34, "color": DARK, "bold": True}])
text(s, Inches(0.72), Inches(1.12), Inches(6), Inches(0.35),
     [{"text": "CONTENTS", "size": 13, "color": GREEN_BRIGHT, "bold": True}])
rect(s, Inches(0.72), Inches(1.55), Inches(1.2), Inches(0.05), fill=GREEN_DEEP)

items = [
    ("01", "第一章标题（占位）", "本章内容简要说明，一句话交代要点。"),
    ("02", "第二章标题（占位）", "本章内容简要说明，一句话交代要点。"),
    ("03", "第三章标题（占位）", "本章内容简要说明，一句话交代要点。"),
]
y = Inches(2.1)
for num, t, d in items:
    rect(s, Inches(0.7), y, Inches(0.9), Inches(0.9), fill=GREEN_DEEP, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, Inches(0.7), y, Inches(0.9), Inches(0.9),
         [{"text": num, "size": 26, "color": WHITE, "bold": True}],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    text(s, Inches(1.85), y - Inches(0.02), Inches(9), Inches(0.5),
         [{"text": t, "size": 20, "color": DARK, "bold": True}],
         anchor=MSO_ANCHOR.MIDDLE)
    text(s, Inches(1.85), y + Inches(0.46), Inches(9), Inches(0.4),
         [{"text": d, "size": 12, "color": GRAY}])
    y += Inches(1.35)
brand_footer(s, 2)

# =========================================================
# 3. 章节过渡页
# =========================================================
def section_divider(num, title, desc):
    s = slide()
    rect(s, 0, 0, SW, SH, fill=GREEN_PALE)
    rect(s, 0, 0, SW, SH, fill=None)
    # 大号数字水印
    text(s, Inches(0.4), Inches(0.4), Inches(7), Inches(6),
         [{"text": num, "size": 300, "color": GREEN_LIGHT, "bold": True}],
         anchor=MSO_ANCHOR.MIDDLE)
    # 左侧深绿竖条
    rect(s, Inches(5.4), Inches(1.6), Inches(0.18), Inches(4.2), fill=GREEN_DEEP)
    text(s, Inches(5.8), Inches(2.2), Inches(7), Inches(0.5),
         [{"text": f"第{num}章", "size": 16, "color": GREEN_BRIGHT, "bold": True}])
    text(s, Inches(5.8), Inches(2.75), Inches(7), Inches(1.4),
         [{"text": title, "size": 36, "color": DARK, "bold": True}],
         anchor=MSO_ANCHOR.TOP)
    text(s, Inches(5.82), Inches(4.3), Inches(6.8), Inches(1.2),
         [{"text": desc, "size": 14, "color": GRAY}])
    logo_badge(s, Inches(5.8), Inches(6.0), scale=0.85)
    brand_footer(s, None)
    return s

section_divider("01", "章节标题（占位）",
                "用一两句话说明本章要解决的问题或达成的目标，帮助听众建立预期。")
section_divider("02", "章节标题（占位）",
                "用一两句话说明本章要解决的问题或达成的目标，帮助听众建立预期。")
section_divider("03", "章节标题（占位）",
                "用一两句话说明本章要解决的问题或达成的目标，帮助听众建立预期。")

# =========================================================
# 4. 内容页（标题 + 要点）
# =========================================================
def content_page(tag, title, bullets):
    s = slide()
    rect(s, 0, 0, SW, SH, fill=WHITE)
    content_header(s, tag, title)
    # 左侧色块装饰
    rect(s, Inches(0.55), Inches(1.8), Inches(0.12), Inches(4.6), fill=GREEN_LIGHT)
    y = Inches(2.0)
    for b in bullets:
        # 绿色圆点
        dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.85), y + Inches(0.05),
                                 Inches(0.12), Inches(0.12))
        dot.fill.solid(); dot.fill.fore_color.rgb = GREEN_DEEP
        dot.line.fill.background(); dot.shadow.inherit = False
        text(s, Inches(1.15), y - Inches(0.05), Inches(10.8), Inches(0.5),
             [{"text": b, "size": 16, "color": DARK}], anchor=MSO_ANCHOR.TOP)
        y += Inches(0.62)
    brand_footer(s, None)
    return s

content_page("第一章 · 背景与形势", "页标题（请替换）",
             ["要点一：在此填写核心观点或论据（占位）。",
              "要点二：在此填写核心观点或论据（占位）。",
              "要点三：在此填写核心观点或论据（占位）。",
              "要点四：在此填写核心观点或论据（占位）。",
              "要点五：在此填写核心观点或论据（占位）。",
              "要点六：在此填写核心观点或论据（占位）。"])

content_page("第二章 · 核心能力", "页标题（请替换）",
             ["要点一：在此填写核心观点或论据（占位）。",
              "要点二：在此填写核心观点或论据（占位）。",
              "要点三：在此填写核心观点或论据（占位）。",
              "要点四：在此填写核心观点或论据（占位）。",
              "要点五：在此填写核心观点或论据（占位）。"])

# =========================================================
# 5. 图表 / 数据页（左文右图）
# =========================================================
def chart_page(tag, title, notes, chart_label):
    s = slide()
    rect(s, 0, 0, SW, SH, fill=WHITE)
    content_header(s, tag, title)
    # 左侧说明
    text(s, Inches(0.55), Inches(1.8), Inches(5.0), Inches(4.5),
         [[{"text": "关键结论 / 解读", "size": 16, "color": GREEN_DEEP, "bold": True}],
          [{"text": notes, "size": 14, "color": DARK}]], space_after=8)
    # 右侧图表占位框（带示例柱状）
    cx, cy, cw, ch = Inches(6.0), Inches(1.9), Inches(6.6), Inches(4.3)
    rect(s, cx, cy, cw, ch, fill=GREEN_PALE, line=LINE, line_w=Pt(1),
         shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, cx, cy + Inches(0.15), cw, Inches(0.4),
         [{"text": chart_label, "size": 13, "color": GRAY, "bold": True}],
         align=PP_ALIGN.CENTER)
    # 示例柱状（4 根）
    bars = [0.55, 0.78, 0.45, 0.92]
    bw = Inches(0.9); gap = Inches(0.55)
    bx = cx + Inches(0.7); base = cy + ch - Inches(0.7)
    for i, h in enumerate(bars):
        bh = Inches(2.6 * h)
        rect(s, bx + i*(bw+gap), base - bh, bw, bh, fill=GREEN_DEEP)
        rect(s, bx + i*(bw+gap), base - bh, bw, Inches(0.12), fill=GREEN_BRIGHT)
    # 基线
    rect(s, cx + Inches(0.6), base, cw - Inches(1.2), Pt(2), fill=GRAY)
    brand_footer(s, None)
    return s

chart_page("第三章 · 成效展示", "数据图表页（请替换数据与图表）",
           "在右侧占位区替换为你的真实图表（柱状图 / 折线图 / 饼图等）。\n\n"
           "左侧用于写明数据来源、口径与关键结论，例如：\n"
           "• 指标同比 / 环比变化\n"
           "• 目标值与实测值对比\n"
           "• 区域或时间维度拆解",
           "图表占位 CHART（删除示例柱，粘贴你的图表）")

# =========================================================
# 6. 架构图页
# =========================================================
def arch_page(tag, title):
    s = slide()
    rect(s, 0, 0, SW, SH, fill=WHITE)
    content_header(s, tag, title)
    # 中心节点
    cw, ch = Inches(3.2), Inches(1.3)
    cx, cy = Inches(5.06), Inches(3.4)
    rect(s, cx, cy, cw, ch, fill=GREEN_DEEP, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, cx, cy, cw, ch,
         [{"text": "核心模块（占位）", "size": 16, "color": WHITE, "bold": True}],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # 四周子节点
    nodes = [
        (Inches(1.0), Inches(1.9), "子模块 A（占位）"),
        (Inches(1.0), Inches(4.6), "子模块 B（占位）"),
        (Inches(9.1), Inches(1.9), "子模块 C（占位）"),
        (Inches(9.1), Inches(4.6), "子模块 D（占位）"),
    ]
    nw, nh = Inches(2.6), Inches(1.0)
    for nx, ny, label in nodes:
        rect(s, nx, ny, nw, nh, fill=GREEN_LIGHT, line=GREEN_DEEP, line_w=Pt(1.5),
             shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        text(s, nx, ny, nw, nh,
             [{"text": label, "size": 13, "color": DARK, "bold": True}],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    text(s, Inches(0.55), Inches(6.0), Inches(11), Inches(0.5),
         [{"text": "提示：将本页替换为你的实际架构图（可用 SmartArt / 图片 / 形状连接线）。",
           "size": 12, "color": GRAY}])
    brand_footer(s, None)
    return s

arch_page("第二章 · 技术架构", "架构图页（请替换为你的架构图）")

# =========================================================
# 7. 结语 / 封底
# =========================================================
s = slide()
rect(s, 0, 0, SW, SH, fill=GREEN_DEEP)
rect(s, 0, 0, SW, Inches(0.25), fill=GREEN_BRIGHT)
logo_badge(s, Inches(0.7), Inches(0.6), scale=1.15)
text(s, 0, Inches(2.7), SW, Inches(1.1),
     [{"text": "感谢聆听", "size": 48, "color": WHITE, "bold": True}],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
text(s, 0, Inches(3.95), SW, Inches(0.5),
     [{"text": "THANK YOU", "size": 16, "color": GREEN_LIGHT, "bold": True}],
     align=PP_ALIGN.CENTER)
rect(s, Inches(5.6), Inches(4.6), Inches(2.1), Inches(0.04), fill=GREEN_BRIGHT)
text(s, 0, Inches(4.8), SW, Inches(1.0),
     [[{"text": "汇报人：__________    联系方式：__________", "size": 14, "color": WHITE}]],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# ---------- 保存 ----------
out = "国家电网风格PPT模板.pptx"
prs.save(out)
print("已生成：", out, " 共", len(prs.slides._sldIdLst), "页")

# -*- coding: utf-8 -*-
"""
生成「一站式AI办公空间，打造企业数字员工」更新版单页 PPT
- 16:9 宽屏，深色科技风
- 内容已根据 2026.08 最新动态更新（扣子→豆包工作 / 骡子快跑→千问办公）
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

FONT = "微软雅黑"

# ---------- 配色 ----------
BG       = RGBColor(0x0B, 0x12, 0x20)   # 深蓝黑底
CARD     = RGBColor(0x16, 0x21, 0x3A)   # 卡片
CARD_DIM = RGBColor(0x1E, 0x2C, 0x49)   # 维度列
CELL     = RGBColor(0x13, 0x1D, 0x34)   # 数据单元格
LINE     = RGBColor(0x2A, 0x37, 0x52)   # 描边
WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT    = RGBColor(0xDC, 0xE5, 0xF2)   # 正文浅色
MUTE     = RGBColor(0x9F, 0xB0, 0xC8)   # 次要灰
CYAN     = RGBColor(0x35, 0xE2, 0xC2)   # 强调青
BLUE     = RGBColor(0x1F, 0xA2, 0xFF)   # 腾讯
RED      = RGBColor(0xFF, 0x3B, 0x5C)   # 字节
ORANGE   = RGBColor(0xFF, 0x8A, 0x1F)   # 阿里
PURPLE   = RGBColor(0x7B, 0x61, 0xFF)   # 微软

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
SW, SH = prs.slide_width, prs.slide_height


def set_cjk(run, font=FONT):
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", font)


def rect(s, x, y, w, h, fill, line=None, line_w=None, shape=MSO_SHAPE.RECTANGLE):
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


def tbox(s, x, y, w, h, text, size, color, bold=False,
         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=None):
    tb = s.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Pt(5); tf.margin_right = Pt(5)
    tf.margin_top = Pt(2); tf.margin_bottom = Pt(2)
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(1); p.space_before = Pt(0)
        if line_spacing:
            p.line_spacing = line_spacing
        run = p.add_run(); run.text = line
        run.font.size = Pt(size); run.font.bold = bold
        run.font.color.rgb = color; set_cjk(run)
    return tb


s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, SW, SH, fill=BG)
# 左侧竖条
rect(s, 0, 0, Inches(0.16), SH, fill=CYAN)

# ---------- 标题区 ----------
tbox(s, Inches(0.55), Inches(0.30), Inches(9.6), Inches(0.55),
     "一站式AI办公空间，打造企业数字员工", 25, WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
tbox(s, Inches(0.57), Inches(0.92), Inches(9.6), Inches(0.4),
     "多智能体  ·  跨系统编排  ·  端到端交付", 13, CYAN, bold=True)
# 右上角编号 + 小标题
rect(s, Inches(10.05), Inches(0.32), Inches(0.62), Inches(0.62), fill=CYAN, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
tbox(s, Inches(10.05), Inches(0.32), Inches(0.62), Inches(0.62),
     "04", 22, BG, bold=True, align=PP_ALIGN.CENTER)
tbox(s, Inches(10.75), Inches(0.30), Inches(2.5), Inches(0.66),
     "竞争壁垒从单点模型\n转向系统级整合", 11, LIGHT, bold=True, anchor=MSO_ANCHOR.MIDDLE)
tbox(s, Inches(10.75), Inches(0.96), Inches(2.5), Inches(0.3),
     "动态截至 2026.08", 9, MUTE)
rect(s, Inches(0.55), Inches(1.34), Inches(12.23), Pt(1.5), fill=LINE)

# ---------- 五大研判卡片 ----------
judges = [
    ("01", "执行范式", "单点问答 → 多智能体跨系统编排、端到端交付", ""),
    ("02", "入口生态", "IM多端分发 + 低代码构建，AI开发平民化", "字节飞书并入豆包"),
    ("03", "商业计费", "纯席位订阅 → 按算力 / 价值混合计量", ""),
    ("04", "记忆资产", "长期记忆机制沉淀企业知识为可调资产", ""),
    ("05", "安全交付", "云端沙箱成为大企业重度自动化标配", ""),
]
cx0, cy = Inches(0.55), Inches(1.52)
cw, gap, ch = Inches(2.30), Inches(0.17), Inches(1.46)
for i, (num, title, desc, note) in enumerate(judges):
    x = cx0 + i * (cw + gap)
    rect(s, x, cy, cw, ch, fill=CARD, line=LINE, line_w=Pt(0.75), shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    rect(s, x, cy, Inches(0.10), ch, fill=CYAN, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    rect(s, x + Inches(0.22), cy + Inches(0.16), Inches(0.42), Inches(0.42), fill=CYAN, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    tbox(s, x + Inches(0.22), cy + Inches(0.16), Inches(0.42), Inches(0.42),
         num, 15, BG, bold=True, align=PP_ALIGN.CENTER)
    tbox(s, x + Inches(0.72), cy + Inches(0.14), cw - Inches(0.85), Inches(0.46),
         title, 14, WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    tbox(s, x + Inches(0.22), cy + Inches(0.62), cw - Inches(0.40), Inches(0.55),
         desc, 9.5, LIGHT, anchor=MSO_ANCHOR.TOP, line_spacing=1.05)
    if note:
        tbox(s, x + Inches(0.22), cy + Inches(1.16), cw - Inches(0.40), Inches(0.26),
             "▸ " + note, 8.5, CYAN, anchor=MSO_ANCHOR.MIDDLE)

# ---------- 四产品对比表 ----------
products = ["WorkBuddy", "豆包工作", "千问办公", "Microsoft 365 Copilot"]
subs     = ["腾讯云", "字节", "阿里", "微软云"]
brand    = [BLUE, RED, ORANGE, PURPLE]

LX = Inches(0.55)
W0 = Inches(1.55)                       # 维度列宽
Y0 = Inches(3.20)
RH0 = Inches(0.52)                      # 表头高
RH  = Inches(0.66)                      # 数据行高
colgap = Inches(0.05)
avail = SW - LX - Inches(0.45) - W0 - colgap * 3
cw2 = avail / 4

rows = [
    ["统一主线 / 云服务商",
     "CSIG 云产品六部\n(刘毅升 AGM)",
     "豆包 (赵祺统管)\n原扣子/TRAE 并入",
     "ATH / TokenFoundry\n(吴泳铭直管)",
     "M365 全家桶\n+ Graph 数据"],
    ["定位与场景",
     "企业数字员工\n个人/团队/自动化/开发",
     "AI办公统一品牌\n原扣子 + Trae 整合",
     "整合 QoderWork\n悟空 / MuleRun",
     "办公全链路\n全家桶助手"],
    ["统一入口 + 能力拉通",
     "WorkBuddy + 企微\n腾讯文档 + CodeBuddy",
     "豆包 + 飞书(已并入)\n+ 火山引擎",
     "千问办公 + 钉钉\n(陈宇森) + 通义灵码",
     "M365 + Copilot\n+ GitHub Copilot"],
    ["核心能力",
     "预制专家 / Skills\n生态连接器",
     "零代码 + 编程双线\n全渠道分发",
     "云端沙箱 · 四层记忆\n跨系统流程执行",
     "Work IQ 跨应用记忆\nStudio 低代码"],
    ["商业模式",
     "198元/人/月起\n专有云 316元合规",
     "团队 99元起\n企业 980元 · 按资源点",
     "420元/席位/月\n席位+云+Token 混合",
     "企业 $30/月/人起\n需捆绑基础许可"],
]

# 表头
rx = LX
rect(s, rx, Y0, W0, RH0, fill=CARD_DIM, line=LINE, line_w=Pt(0.75))
tbox(s, rx, Y0, W0, RH0, "对比维度", 11, CYAN, bold=True, align=PP_ALIGN.CENTER)
rx = rx + W0 + colgap
for j, (p, sub_, col) in enumerate(zip(products, subs, brand)):
    rect(s, rx, Y0, cw2, RH0, fill=col, line=LINE, line_w=Pt(0.75))
    tbox(s, rx, Y0, cw2, RH0, p + "\n" + sub_, 11, WHITE, bold=True, align=PP_ALIGN.CENTER, line_spacing=0.95)
    rx = rx + cw2 + colgap

# 数据行
for r, row in enumerate(rows):
    y = Y0 + RH0 + r * RH
    rx = LX
    # 维度单元格
    rect(s, rx, y, W0, RH, fill=CARD_DIM, line=LINE, line_w=Pt(0.75))
    tbox(s, rx, y, W0, RH, row[0], 9.5, CYAN, bold=True, align=PP_ALIGN.CENTER, line_spacing=0.95)
    rx = rx + W0 + colgap
    for j in range(4):
        rect(s, rx, y, cw2, RH, fill=CELL, line=LINE, line_w=Pt(0.75))
        tbox(s, rx, y, cw2, RH, row[j + 1], 9, LIGHT, align=PP_ALIGN.CENTER, line_spacing=1.02)
        rx = rx + cw2 + colgap

# 底部说明
tbox(s, Inches(0.55), Inches(7.12), Inches(12.2), Inches(0.3),
     "注：数据动态截至 2026 年 8 月，据公开报道整理；阿里「千问办公」由 QoderWork/悟空/MuleRun 整合，字节「豆包工作」由扣子/TRAE 并入。",
     8.5, MUTE)

out = "AI办公竞品对比_更新版.pptx"
prs.save(out)
print("已生成：", out, " 共", len(prs.slides._sldIdLst), "页")

#!/usr/bin/env python3
"""逐页生成「点亮三芯 · 同频一夏」民主生活会 PPT（华为风格 · 精装版）。

用法:
    python3 scripts/build_ppt.py [-o 输出路径.pptx]

视觉语言:
- 晶圆 die 阵列 / 电路走线 —— 芯片部门的专属图形语言，替代通用装饰
- 裁切角照片框 —— 需要贴照片处一律留白，不放任何素材图
- 橙金火种光点递增 —— 序章 1 颗，每章更亮，尾声满屏
- 顶部章节进度条 + 页脚导航 —— 全片统一的结构件
- 文字页填示例内容，用于说明版式与字号；{{}} 为待替换的真实信息
"""

from __future__ import annotations

import argparse
import math
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# ---------------------------------------------------------------- 风格常量

RED = RGBColor(0xC7, 0x00, 0x0B)        # 华为红：强调色
RED_LT = RGBColor(0xE8, 0x3A, 0x42)     # 深底上的红（提亮，保证对比度）
RED_TINT = RGBColor(0xFB, 0xEA, 0xEA)   # 极浅红：高亮底块

SPARK = RGBColor(0xE8, 0xA2, 0x3D)      # 橙金火种：光点系统专用（唯一的暖色出口）
SPARK_HALO = RGBColor(0x5E, 0x46, 0x20)  # 光点外晕

NAVY = RGBColor(0x0A, 0x19, 0x30)       # 深空蓝：章节页/游戏页底色
NAVY_D = RGBColor(0x05, 0x0D, 0x1B)     # 渐变暗端
DIE = RGBColor(0x15, 0x28, 0x45)        # 晶圆 die 色
TRACE = RGBColor(0x1B, 0x33, 0x54)      # 电路走线色
RING = RGBColor(0x22, 0x3E, 0x63)       # 晶圆环

INK = RGBColor(0x1A, 0x1A, 0x1A)        # 标题字色
BODY = RGBColor(0x3D, 0x3D, 0x3D)       # 正文字色
MUTED = RGBColor(0x8C, 0x8C, 0x8C)      # 辅助信息
FAINT = RGBColor(0xC8, 0xC8, 0xC8)      # 极淡（引号等装饰）
HAIR = RGBColor(0xE4, 0xE4, 0xE4)       # 细分隔线
TRACK = RGBColor(0xEE, 0xEE, 0xEE)      # 进度条底轨
SLOT_BG = RGBColor(0xF6, 0xF7, 0xF9)    # 照片留白框底
SLOT_BD = RGBColor(0xB4, 0xBC, 0xC8)    # 照片留白框裁切角
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DIM = RGBColor(0x92, 0xA2, 0xB8)        # 深底上的辅助字

SANS = "微软雅黑"                        # 正文/标题：Windows 通用
SERIF = "楷体"                           # 诗词/手写批注

W, H = 13.333, 7.5
M = 0.83                                # 左右页边距
CW = W - 2 * M                          # 内容宽度
TOTAL = 50                              # 全片页数（用于顶部进度条）

PAGE_NO = [0]


# ---------------------------------------------------------------- 基础绘制


def set_ea(run, name: str) -> None:
    """python-pptx 只设拉丁字体，中文需另写 a:ea / a:cs。"""
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", name)


def text(slide, x, y, w, h, s, size=16, color=BODY, bold=False, font=SANS,
         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.35, space=0):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    for i, ln in enumerate(s.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        p.space_after = Pt(space)
        r = p.add_run()
        r.text = ln
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
        r.font.name = font
        set_ea(r, font)
    return box


def shape(slide, kind, x, y, w, h, fill=None, line_color=None, line_w=0.75):
    shp = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.shadow.inherit = False
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_w)
    return shp


def rect(slide, x, y, w, h, fill=None, line_color=None, line_w=0.75):
    return shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, fill, line_color, line_w)


def ring(slide, cx, cy, r, color=RING, weight=0.75):
    return shape(slide, MSO_SHAPE.OVAL, cx - r, cy - r, 2 * r, 2 * r,
                 None, color, weight)


def hline(slide, x, y, w, color=HAIR, weight=0.75):
    ln = rect(slide, x, y, w, 0.01, fill=color)
    ln.height = Pt(weight)
    return ln


def vline(slide, x, y, h, color=HAIR, weight=0.75):
    ln = rect(slide, x, y, 0.01, h, fill=color)
    ln.width = Pt(weight)
    return ln


def gradient_bg(slide, top=NAVY, bottom=NAVY_D):
    """全幅渐变底：深空蓝 → 近黑，给深色页做纵深。"""
    bg = rect(slide, 0, 0, W, H)
    f = bg.fill
    f.gradient()
    f.gradient_stops[0].color.rgb = top
    f.gradient_stops[0].position = 0.0
    f.gradient_stops[1].color.rgb = bottom
    f.gradient_stops[1].position = 1.0
    f.gradient_angle = 60.0
    bg.line.fill.background()
    return bg


# ---------------------------------------------------------------- 芯片图形语言


def wafer(slide, cx, cy, r, cell=0.46, die=DIE, hot=None, hot_color=RED_LT):
    """晶圆 die 阵列：圆形轮廓内铺满小方块，几颗标红代表我们的三款芯片。"""
    ring(slide, cx, cy, r, RING, 1.0)
    ring(slide, cx, cy, r * 0.995, RING, 0.5)
    hot = hot or []
    gap = cell * 0.14
    n = int(r / cell) + 1
    idx = 0
    for i in range(-n, n + 1):
        for j in range(-n, n + 1):
            x, y = cx + i * cell, cy + j * cell
            # 整颗 die 需完全落在晶圆内才保留（真实晶圆的边缘废片逻辑）
            if math.hypot(abs(x - cx) + cell / 2, abs(y - cy) + cell / 2) > r:
                continue
            if x < -cell or x > W or y < -cell or y > H:
                continue
            c = hot_color if idx in hot else die
            rect(slide, x, y, cell - gap, cell - gap, fill=c)
            idx += 1
    return idx


def trace(slide, pts, color=TRACE, weight=1.1, via=True):
    """电路走线：只走横平竖直的曼哈顿路径，转角打过孔点。"""
    t = Pt(weight) / 914400
    for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
        if abs(y1 - y2) < 1e-6:
            rect(slide, min(x1, x2), y1 - t / 2, abs(x2 - x1), t, fill=color)
        else:
            rect(slide, x1 - t / 2, min(y1, y2), t, abs(y2 - y1), fill=color)
    if via:
        for x, y in pts:
            s = 0.07
            rect(slide, x - s / 2, y - s / 2, s, s, fill=color)


# 光点坐标（手工排布，避开诗词区与巨型章号区），按章节递增取前 n 颗
SPARK_POS = [
    (1.62, 1.50), (3.42, 0.92), (5.90, 1.88), (2.58, 2.42), (7.40, 1.12),
    (4.62, 2.60), (1.10, 2.05), (6.62, 2.55), (8.28, 1.74), (3.00, 6.18),
    (5.52, 6.44), (1.40, 5.96), (7.80, 6.14), (9.92, 6.48), (11.40, 5.94),
    (12.42, 6.30), (2.10, 0.62), (6.95, 0.70), (10.60, 0.92), (4.05, 5.86),
]


def glow(slide, x, y, r=0.055):
    """一颗火种：橙金实心点 + 一圈淡晕。"""
    ring(slide, x, y, r * 3.1, SPARK_HALO, 0.5)
    shape(slide, MSO_SHAPE.OVAL, x - r, y - r, 2 * r, 2 * r, SPARK)


def sparks(slide, n):
    """光点递增系统：序章 1 颗，每章更亮，尾声满屏。"""
    for i, (x, y) in enumerate(SPARK_POS[:n]):
        glow(slide, x, y, 0.05 + (i % 3) * 0.012)


def corner_frame(slide, x, y, w, h, color=SLOT_BD, arm=0.42, weight=0.055,
                 accent=None):
    """裁切角框：四角短折线，比虚线框更像摄影取景框。"""
    a, t = arm, weight
    for cx, cy, dx, dy in ((x, y, 1, 1), (x + w, y, -1, 1),
                           (x, y + h, 1, -1), (x + w, y + h, -1, -1)):
        hx = cx if dx > 0 else cx - a
        vy = cy if dy > 0 else cy - a
        rect(slide, hx, cy - (0 if dy > 0 else t), a, t, fill=color)
        rect(slide, cx - (0 if dx > 0 else t), vy, t, a, fill=color)
    if accent:
        rect(slide, x, y, arm, weight, fill=accent)
        rect(slide, x, y, weight, arm, fill=accent)


def photo_slot(slide, x, y, w, h, label, spec="", dark=False, accent=False):
    """照片留白位：底块 + 裁切角 + 中心十字标，不放任何素材图。"""
    bg = RGBColor(0x0E, 0x1E, 0x36) if dark else SLOT_BG
    fg = RGBColor(0x33, 0x4B, 0x6B) if dark else SLOT_BD
    tc = DIM if dark else MUTED
    rect(slide, x, y, w, h, fill=bg)
    corner_frame(slide, x, y, w, h, color=fg, accent=RED if accent else None)
    # 中心十字标
    cx, cy, s = x + w / 2, y + h / 2, 0.16
    rect(slide, cx - s, cy - 0.01, s * 2, 0.02, fill=fg)
    rect(slide, cx - 0.01, cy - s, 0.02, s * 2, fill=fg)
    text(slide, x, cy + 0.28, w, 0.4, f"【照片位】{label}", size=13, color=tc,
         align=PP_ALIGN.CENTER)
    if spec:
        text(slide, x, cy + 0.62, w, 0.35, spec, size=11, color=tc,
             align=PP_ALIGN.CENTER)


def note(slide, x, y, w, s, size=13, color=MUTED):
    """手写批注风格的小字（楷体），打破规整感、去 AI 味。"""
    return text(slide, x, y, w, 0.4, s, size=size, color=color, font=SERIF)


def pill(slide, x, y, w, h, label, fill=None, line_color=RED, tc=RED, size=12):
    shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, fill, line_color, 1.0)
    text(slide, x, y + (h - 0.22) / 2, w, 0.3, label, size=size, bold=True,
         color=tc, align=PP_ALIGN.CENTER)


# ---------------------------------------------------------------- 页面骨架


def new_page(prs, dark=False):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = NAVY if dark else WHITE
    if dark:
        gradient_bg(slide)
    return slide


def chrome(slide, tag: str, dark=False, count=True):
    """全片统一结构件：顶部章节进度条 + 页脚标签 + 页码。"""
    if count:
        PAGE_NO[0] += 1
    c = DIM if dark else MUTED
    if count:
        prog = PAGE_NO[0] / TOTAL
        rect(slide, 0, 0, W, 0.038, fill=RGBColor(0x1B, 0x2E, 0x4A) if dark else TRACK)
        rect(slide, 0, 0, W * prog, 0.038, fill=RED_LT if dark else RED)
    if tag:
        rect(slide, M, 6.98, 0.03, 0.16, fill=RED_LT if dark else RED)
        text(slide, M + 0.16, 6.95, 8, 0.3, tag, size=10, color=c)
    if count:
        text(slide, W - M - 1.6, 6.95, 1.6, 0.3, f"{PAGE_NO[0]:02d} / {TOTAL}",
             size=10, color=c, align=PP_ALIGN.RIGHT)


def head(slide, title, kicker=None):
    """内容页页眉：红色短标 + 标题 + 副标 + 细分隔线。"""
    rect(slide, M, 0.66, 0.06, 0.36, fill=RED)
    text(slide, M + 0.22, 0.58, CW - 2, 0.5, title, size=27, bold=True, color=INK)
    if kicker:
        text(slide, M + 0.22, 1.08, CW - 2, 0.3, kicker, size=13, color=MUTED)
    hline(slide, M, 1.5, CW)
    hline(slide, M, 1.5, 1.1, color=RED, weight=1.6)


def content_page(prs, title, kicker=None, tag="点亮三芯"):
    slide = new_page(prs)
    head(slide, title, kicker)
    chrome(slide, tag)
    return slide


def section_page(prs, no, term, poem, author, name, tag, n_sparks=1):
    """章节页：渐变深底 + 巨型章号 + 晶圆环 + 工艺术语 + 递增火种。"""
    s = new_page(prs, dark=True)
    trace(s, [(0, 1.15), (2.4, 1.15), (2.4, 0.35), (5.1, 0.35)])
    trace(s, [(W, 6.2), (10.2, 6.2), (10.2, 6.9), (7.9, 6.9)])
    ring(s, 11.9, 2.5, 2.35)
    ring(s, 11.9, 2.5, 1.72, RGBColor(0x1A, 0x30, 0x50))
    sparks(s, n_sparks)
    text(s, W - 4.6, 1.25, 3.9, 2.2, no, size=150, bold=True,
         color=RGBColor(0x14, 0x26, 0x40), align=PP_ALIGN.RIGHT)
    # 工艺术语行：真实流程术语，与诗词一冷一热
    text(s, M, 2.52, CW, 0.35, term, size=15, bold=True, color=SPARK)
    rect(s, M, 3.0, 0.62, 0.05, fill=RED_LT)
    text(s, M, 3.32, CW, 1.0, poem, size=38, color=WHITE, font=SERIF, spacing=1.25)
    text(s, M, 4.4, CW, 0.35, f"—— {author}", size=13, color=DIM, font=SERIF)
    text(s, M, 5.02, CW, 0.4, name, size=19, bold=True, color=WHITE)
    chrome(s, tag, dark=True)
    return s


def game_page(prs, name, rules, score, extra=None, tag="游戏时间"):
    """游戏页：深底 + 右上角红色角标，与正文页明确区隔。"""
    s = new_page(prs, dark=True)
    trace(s, [(0, 5.9), (1.9, 5.9), (1.9, 6.6), (4.3, 6.6)])
    ring(s, 12.4, 5.9, 1.9, RGBColor(0x18, 0x2C, 0x49))
    rect(s, W - M - 1.6, 0.62, 1.6, 0.4, fill=RED)
    text(s, W - M - 1.6, 0.71, 1.6, 0.3, "游戏时间", size=13, bold=True,
         color=WHITE, align=PP_ALIGN.CENTER)
    rect(s, M, 1.78, 0.06, 0.52, fill=RED_LT)
    text(s, M + 0.24, 1.7, 9.5, 0.7, name, size=40, bold=True, color=WHITE)
    text(s, M, 2.92, 9.8, 1.8, rules, size=17, color=RGBColor(0xE2, 0xE8, 0xF0),
         spacing=1.65)
    pill(s, M, 5.1, 3.1, 0.44, f"本局积分  {score}", None, RED_LT, RED_LT, 13)
    if extra:
        note(s, M, 5.85, 9.8, extra, color=DIM)
    chrome(s, tag, dark=True)
    return s


# ---------------------------------------------------------------- 复用版式


def big_numbers(slide, items, y=2.15):
    """成绩页：三栏大数字，编辑式排版（红顶线 + 竖细线分栏）。"""
    n = len(items)
    w = CW / n
    for i, (num, unit, desc) in enumerate(items):
        x = M + i * w
        if i:
            vline(slide, x - 0.02, y + 0.1, 2.3)
        rect(slide, x, y, 0.62, 0.05, fill=RED)
        text(slide, x, y + 0.42, w - 0.5, 1.15, num, size=58, bold=True, color=INK)
        text(slide, x, y + 1.62, w - 0.5, 0.35, unit, size=15, bold=True, color=RED)
        hline(slide, x, y + 2.06, w - 0.7)
        text(slide, x, y + 2.2, w - 0.6, 0.6, desc, size=12, color=MUTED, spacing=1.4)


def award_page(prs, chapter, award, winner, speech, hint):
    """即时颁奖页：裁切角照片位 + 巨型引号 + 颁奖词。"""
    s = content_page(prs, "即时颁奖", f"{chapter} · 事迹讲完，趁热颁奖")
    photo_slot(s, M, 1.95, 4.3, 4.5, "获奖人照片",
               "建议 3:4 竖构图 · 工作实拍优先", accent=True)
    x = M + 4.9
    pill(s, x, 1.98, 1.36, 0.34, "AWARD", RED, RED, WHITE, 11)
    text(s, x, 2.55, 7.2, 0.5, award, size=31, bold=True, color=RED)
    text(s, x, 3.18, 7.2, 0.65, winner, size=42, bold=True, color=INK)
    hline(s, x, 4.06, 6.6)
    text(s, x - 0.12, 4.05, 1.2, 1.0, "“", size=110, color=RGBColor(0xF0, 0xF0, 0xF0),
         font=SERIF)
    text(s, x, 4.32, 7.3, 1.8, speech, size=17, color=BODY, spacing=1.75)
    note(s, x, 6.2, 7.3, hint)
    return s


def story_page(prs, chapter, title, lead, paras, photo_label):
    """事迹页：大图留白（左）+ 短文案（右），一人一事一句话。"""
    s = content_page(prs, title, chapter)
    photo_slot(s, M, 1.95, 6.6, 4.5, photo_label,
               "建议 4:3 横构图 · 现场实拍，勿用素材图")
    x = M + 7.2
    rect(s, x, 2.0, 0.5, 0.05, fill=RED)
    text(s, x, 2.32, 4.65, 1.1, lead, size=23, bold=True, color=INK, spacing=1.4)
    hline(s, x, 3.55, 4.5)
    text(s, x, 3.82, 4.65, 2.6, paras, size=15, color=BODY, spacing=1.85)
    return s


# ---------------------------------------------------------------- 逐页构建


def build(out: Path) -> int:
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)

    # ---- P1 封面
    s = new_page(prs, dark=True)
    wafer(s, 10.9, 3.6, 3.5, cell=0.46, hot=[18, 43, 67])
    trace(s, [(0, 6.35), (2.1, 6.35), (2.1, 5.55), (4.0, 5.55)])
    trace(s, [(0, 1.0), (1.35, 1.0), (1.35, 1.7), (3.2, 1.7)])
    rect(s, 0, 0, 0.17, H, fill=RED)
    for x, y in [(1.30, 1.22), (2.35, 0.80), (3.62, 1.35)]:
        glow(s, x, y, 0.055)
    text(s, 1.15, 1.92, 7.6, 0.3, "{{团队名}}   ·   BRING-UP & IN SYNC   ·   SUMMER 2026",
         size=12, color=SPARK)
    text(s, 1.15, 2.42, 8.4, 1.15, "点亮三芯", size=74, bold=True, color=WHITE)
    text(s, 1.15, 3.52, 8.4, 1.15, "同频一夏", size=74, bold=True, color=SPARK)
    rect(s, 1.15, 4.82, 1.2, 0.055, fill=RED_LT)
    text(s, 1.15, 5.15, 8.4, 0.4, "民主生活会", size=24, color=WHITE)
    text(s, 1.15, 5.72, 8.4, 0.35, "{{年月}}   |   14:00 - 15:30   |   {{场地}}",
         size=14, color=DIM)
    note(s, 1.15, 6.25, 7.6, "三款芯片，四支队伍，一个夏天。")
    chrome(s, "", dark=True, count=False)
    PAGE_NO[0] = 0

    # ---- P2 议程
    s = content_page(prs, "今天的流程", "14:00 - 15:30 · 全场 90 分钟", tag="议程")
    agenda = [
        ("14:00", "开场 · 序章全景", "作战地图：三款芯片四支队伍"),
        ("14:10", "四个团队章", "成绩 → 事迹 → 章末即时颁个人奖"),
        ("14:48", "团队时刻", "西瓜三连 + 吃瓜大会 → 颁团队奖 → 合影"),
        ("15:01", "迎新 · 同袍", "新同行名片墙 → Kudos → AMA"),
        ("15:16", "氛围预告", "下半年活动 · K歌之王报名"),
        ("15:22", "尾声", "氛围之王揭晓 → 寄语 → 全员合影"),
    ]
    for i, (t, name, desc) in enumerate(agenda):
        y = 1.92 + i * 0.79
        text(s, M, y, 0.4, 0.35, f"{i + 1:02d}", size=13, bold=True, color=FAINT)
        text(s, M + 0.72, y - 0.03, 1.3, 0.4, t, size=19, bold=True, color=RED)
        text(s, M + 2.35, y - 0.01, 4.0, 0.4, name, size=17, bold=True, color=INK)
        text(s, M + 5.9, y + 0.04, 5.6, 0.4, desc, size=14, color=MUTED)
        if i < len(agenda) - 1:
            hline(s, M, y + 0.6, CW, color=RGBColor(0xF0, 0xF0, 0xF0))
    note(s, M, 6.42, 10, "四支团队全程积分赛，尾声揭晓「氛围之王」。")

    # ---- P3 序章
    section_page(prs, "01", "WAFER MAP · 晶圆全图",
                 "大鹏一日同风起，扶摇直上九万里", "李白《上李邕》",
                 "序章 · 全景", "序章", 1)

    # ---- P4 作战地图
    s = content_page(prs, "我们在打的三场仗", "三款芯片 · 四支队伍 · 一场接力", tag="序章")
    tracks = [
        ("{{商用芯片名}}", "已交付商用", 3, "样片验证团队\n商用保障团队",
         "量产爬坡中，现场问题闭环常态化"),
        ("{{AI芯片名}}", "原型验证中", 2, "原型攻坚团队",
         "关键模块逐个点亮，卡点在时序收敛"),
        ("{{预研芯片名}}", "技术预研中", 1, "预研团队",
         "方案选型与专利布局同步推进"),
    ]
    stages = ["预研", "原型", "商用"]
    colw, gap = 3.66, 0.36
    for i, (chip, stage, done, teams, mile) in enumerate(tracks):
        x = M + i * (colw + gap)
        rect(s, x, 1.95, colw, 4.35, fill=RGBColor(0xFA, 0xFA, 0xFB))
        rect(s, x, 1.95, colw, 0.06, fill=RED if done == 3 else HAIR)
        text(s, x + 0.4, 2.32, colw - 0.8, 0.5, chip, size=22, bold=True, color=INK)
        pill(s, x + 0.4, 2.95, 1.7, 0.34, stage,
             RED if done == 3 else None, RED, WHITE if done == 3 else RED, 11)
        # 三段式进程条：预研 → 原型 → 商用
        segw = (colw - 0.8 - 0.16) / 3
        for k in range(3):
            sx = x + 0.4 + k * (segw + 0.08)
            rect(s, sx, 3.62, segw, 0.12, fill=RED if k < done else RGBColor(0xE6, 0xE6, 0xE6))
            text(s, sx, 3.84, segw, 0.3, stages[k], size=10,
                 color=RED if k < done else FAINT, align=PP_ALIGN.CENTER)
        hline(s, x + 0.4, 4.42, colw - 0.8)
        text(s, x + 0.4, 4.64, colw - 0.8, 0.8, teams, size=16, bold=True,
             color=BODY, spacing=1.5)
        text(s, x + 0.4, 5.62, colw - 0.8, 0.6, mile, size=12, color=MUTED, spacing=1.4)
    note(s, M, 6.5, 11, "注：对外场合芯片名一律用代号，指标按脱敏要求处理。")

    # ---- P5 游戏①
    game_page(prs, "游戏① 猜数字揭榜",
              "本章的关键数字先遮住 —— 各队讨论 30 秒\n"
              "白板写数、同时亮牌，最接近的队得分\n"
              "翻页即揭榜",
              "第 1 名 3 分 / 第 2 名 2 分",
              "道具：小白板 ×4 + 白板笔。举牌比扫码更有现场喊叫感。")

    # ---- P6-P9 第一章
    section_page(prs, "02", "SORTING · 筛选",
                 "千淘万漉虽辛苦，吹尽狂沙始到金", "刘禹锡《浪淘沙》",
                 "第一章 · 样片验证", "第一章", 2)

    s = content_page(prs, "样片验证 · 成绩揭晓", "上半年 · 数据示例，请替换真实口径", tag="第一章")
    big_numbers(s, [("12", "轮 回归测试", "从首片回片到量产放行，逐轮收敛"),
                    ("98.6%", "用例覆盖率", "关键路径 100% 覆盖，长尾场景补齐"),
                    ("143", "个 缺陷拦截", "其中 7 个为量产阻塞级，全部前置解决")])
    note(s, M, 5.2, 11, "揭榜！刚才哪个队猜得最近？")
    rect(s, M, 5.62, 0.05, 0.85, fill=RED)
    text(s, M + 0.28, 5.6, CW - 0.5, 0.9,
         "数字背后：每一轮回归都意味着一次通宵值守。这一页不是为了报数，是为了让大家知道——"
         "商用芯片能顺利交付，是有人把它一轮一轮筛出来的。",
         size=15, color=BODY, spacing=1.7)

    story_page(prs, "第一章 · 样片验证", "事迹 · 淘真金", "凌晨三点的第 12 轮回归",
               "示例文案（请替换）：首批样片回片当晚，{{姓名}} 在实验室连守两周，"
               "把一个只在低温下偶发的时序异常复现了 40 多次，最终定位到根因。\n\n"
               "如果那次没拦住，问题会一路走到客户现场。",
               "事迹主角工作照 / 实验室实拍")

    award_page(prs, "第一章 · 样片验证", "金牌淘金人", "{{获奖人姓名}}",
               "因为他在首批样片验证中，用 40 余次复现死磕一个偶发异常，"
               "把量产阻塞级问题拦在了出厂前 ——\n我们把「金牌淘金人」颁给 {{获奖人姓名}}。",
               "颁奖词句式：因为他/她在【具体事】中【具体行为】，我们把【奖项】颁给【姓名】。禁套话。")

    # ---- P10-P14 第二章
    game_page(prs, "游戏② 猜数字揭榜",
              "第二章成绩同样先遮住\n"
              "各队 30 秒讨论，白板写数、同时亮牌\n"
              "最接近的队得分",
              "第 1 名 3 分 / 第 2 名 2 分",
              "提示：这一轮猜的是「平均响应时长」，单位是小时。")

    section_page(prs, "03", "SUSTAINING · 维护",
                 "千磨万击还坚劲，任尔东西南北风", "郑燮《竹石》",
                 "第二章 · 商用保障", "第二章", 4)

    s = content_page(prs, "商用保障 · 成绩揭晓", "上半年 · 数据示例，请替换真实口径", tag="第二章")
    big_numbers(s, [("2.4", "小时 平均响应", "7×24 值班，最快一次 18 分钟到现场"),
                    ("87", "个 问题闭环", "客户侧问题 100% 闭环，无遗留"),
                    ("15", "次 现场支持", "跨 6 个城市，最长一次驻场 11 天")])
    note(s, M, 5.2, 11, "揭榜！2.4 小时，猜中的队举个手。")
    rect(s, M, 5.62, 0.05, 0.85, fill=RED)
    text(s, M + 0.28, 5.6, CW - 0.5, 0.9,
         "交付不是终点。芯片装进客户产品的那一刻，考验才真正开始——"
         "守成果的人，往往是最不容易被看见的人。",
         size=15, color=BODY, spacing=1.7)

    story_page(prs, "第二章 · 商用保障", "事迹 · 守成果", "订好的机票退了三次",
               "示例文案（请替换）：客户产线告急，{{姓名}} 当天改签飞过去，"
               "在现场蹲了 11 天，把一个偶发复位问题从环境干扰里摘出来。\n\n"
               "客户后来专门发了封感谢信。",
               "现场支持照 / 客户产线实拍")

    award_page(prs, "第二章 · 商用保障", "最佳守夜人", "{{获奖人姓名}}",
               "因为他在客户产线告急时连续驻场 11 天，把偶发复位问题从环境干扰中定位归零 ——\n"
               "我们把「最佳守夜人」颁给 {{获奖人姓名}}。",
               "获奖人若临时缺席：团队代领，会后补单独颁奖合影。")

    # ---- P15-P20 第三章
    game_page(prs, "游戏③ 猜数字揭榜",
              "第三章成绩先遮住 —— 猜「攻坚天数」\n"
              "各队 30 秒讨论，白板写数、同时亮牌\n"
              "最接近的队得分",
              "第 1 名 3 分 / 第 2 名 2 分",
              "本轮是积分赛第三站，落后的队还有翻盘机会。")

    section_page(prs, "04", "BRING-UP · 点亮",
                 "山重水复疑无路，柳暗花明又一村", "陆游《游山西村》",
                 "第三章 · 原型攻坚", "第三章", 6)

    s = content_page(prs, "原型攻坚 · 进展揭晓", "AI 芯片原型 · 数据示例，请替换真实口径",
                     tag="第三章")
    big_numbers(s, [("9/9", "关键模块点亮", "最后一个模块比计划提前 5 天"),
                    ("3", "个 里程碑调通", "从首次上电到跑通完整推理链路"),
                    ("41", "天 攻坚周期", "其中 11 天卡在同一个时序收敛问题")])
    note(s, M, 5.2, 11, "揭榜！41 天——这 41 天是怎么熬过来的，下一页有人讲。")
    rect(s, M, 5.62, 0.05, 0.85, fill=RED)
    text(s, M + 0.28, 5.68, CW - 0.5, 0.9,
         "原型验证没有成熟路径可抄，每一步都是第一次。9/9 点亮的意思是：这条路，我们走通了。",
         size=15, color=BODY, spacing=1.7)

    story_page(prs, "第三章 · 原型攻坚", "事迹 · 破局", "卡了 11 天，第 12 天破了",
               "示例文案（请替换）：时序收敛卡死在同一处，{{姓名}} 把波形一帧帧比对，"
               "第 11 天夜里发现是一处约束写反了。\n\n"
               "破局那天，群里刷了三屏。",
               "白板推演照 / 攻坚现场实拍")

    award_page(prs, "第三章 · 原型攻坚", "破局先锋", "{{获奖人姓名}}",
               "因为他在时序收敛卡死的 11 天里逐帧比对波形，最终揪出一处写反的约束 ——\n"
               "我们把「破局先锋」颁给 {{获奖人姓名}}。",
               "颁奖动线：主管上台 → 获奖人从侧位上 → 授奖握手 → 摄影就位 → 合影。彩排必排这一段。")

    game_page(prs, "游戏④ 你划我猜 · 芯片版",
              "只许比划，不许出声\n"
              "题目全是芯片术语和团队梗：流片、时序收敛、{{团队梗}}\n"
              "每队 1 人比划、2 人猜，限时 90 秒",
              "每猜中 1 题 1 分",
              "题目在纸质题卡上，不上屏——防剧透。")

    # ---- P21-P23 第四章
    section_page(prs, "05", "EXPLORATION · 探路",
                 "路漫漫其修远兮，吾将上下而求索", "屈原《离骚》",
                 "第四章 · 预研求索", "第四章", 8)

    s = content_page(prs, "预研求索 · 为什么这条路值得走", "少数据、多愿景", tag="第四章")
    rect(s, M, 2.0, 0.5, 0.05, fill=RED)
    text(s, M, 2.32, 6.3, 0.5, "我们在赌什么", size=23, bold=True, color=INK)
    text(s, M, 3.05, 6.3, 3.2,
         "示例文案（请替换）：第三款芯片瞄准的方向，今天还没有成熟市场。\n\n"
         "预研团队做的事，是在别人还没确定要不要走这条路的时候，先把路探明白——"
         "等风来的时候，我们已经在船上。",
         size=16, color=BODY, spacing=1.85)
    x = M + 6.9
    rect(s, x, 1.95, 4.6, 4.35, fill=RGBColor(0xFA, 0xFA, 0xFB))
    rect(s, x, 1.95, 4.6, 0.06, fill=RED)
    text(s, x + 0.45, 2.35, 3.8, 0.4, "上半年落子", size=17, bold=True, color=RED)
    for i, (k, v) in enumerate([("技术方案", "4 个 · 完成选型对比"),
                                ("专利提案", "6 篇 · 2 篇已受理"),
                                ("预研课题", "2 个 · 与高校联合"),
                                ("原型验证", "启动中 · Q3 出结论")]):
        y = 3.1 + i * 0.78
        text(s, x + 0.45, y, 1.6, 0.35, k, size=14, bold=True, color=INK)
        text(s, x + 2.2, y + 0.02, 2.3, 0.35, v, size=13, color=MUTED)
        if i < 3:
            hline(s, x + 0.45, y + 0.52, 3.7, color=RGBColor(0xEC, 0xEC, 0xEC))
    note(s, M, 6.5, 10, "数据为示例，请替换真实口径并做脱敏处理。")

    award_page(prs, "第四章 · 预研求索", "远见者", "{{获奖人姓名}}",
               "因为他在方向尚未明朗时坚持把 4 套方案逐一验证到底，为团队攒下了 6 篇专利提案 ——\n"
               "我们把「远见者」颁给 {{获奖人姓名}}。",
               "四章得主来自四支团队各 1 人，优先照顾幕后角色。")

    # ---- P24-P29 团队时刻 · 西瓜三连 + 吃瓜大会
    game_page(prs, "游戏⑤ 西瓜三连",
              "第一连｜猜瓜重：每队派 1 人抱整瓜，写下你猜的重量\n"
              "第二连｜挑瓜盘：按猜得准的名次，依次挑选参赛瓜盘（四盘有大有小）\n"
              "第三连｜吃瓜赛：每队 3 人接力，吃完举手换下一棒，最先吃完夺分",
              "猜重 2 分 / 吃瓜冠军 5 分",
              "猜得准 = 挑到小盘 = 吃得快。抱瓜神算也是战斗力。")

    s = new_page(prs, dark=True)
    ring(s, 6.67, 3.75, 2.1, RGBColor(0x1C, 0x33, 0x54))
    ring(s, 6.67, 3.75, 2.55, RGBColor(0x16, 0x2A, 0x46))
    rect(s, W - M - 1.6, 0.62, 1.6, 0.4, fill=RED)
    text(s, W - M - 1.6, 0.71, 1.6, 0.3, "游戏时间", size=13, bold=True,
         color=WHITE, align=PP_ALIGN.CENTER)
    text(s, M, 1.85, CW, 0.5, "这个瓜，到底多重？", size=30, bold=True, color=WHITE)
    text(s, M, 2.95, CW, 1.6, "{{实际重量}}", size=105, bold=True, color=RED_LT,
         align=PP_ALIGN.CENTER)
    text(s, M, 4.62, CW, 0.4, "斤", size=22, color=WHITE, align=PP_ALIGN.CENTER)
    text(s, M, 5.15, CW, 0.35, "会前称好记录，此处填真实净重", size=13, color=DIM,
         align=PP_ALIGN.CENTER)
    hline(s, 5.4, 5.72, 2.5, color=RGBColor(0x2A, 0x40, 0x60))
    text(s, M, 5.95, CW, 0.4, "猜得最准的队，先挑瓜盘", size=17, bold=True,
         color=WHITE, align=PP_ALIGN.CENTER)
    chrome(s, "游戏时间", dark=True)

    game_page(prs, "游戏⑥ 吃瓜大会",
              "西瓜的瓜吃完了，接着吃时事的瓜\n"
              "选择题举牌抢答，三层递进：世界杯瓜 → 科技瓜 → 内部瓜压轴\n"
              "答对得分，答错不倒扣",
              "每题 2 分 / 内部瓜压轴 4 分",
              "利用擦手收拾的间隙出题，节奏不断档。")

    quiz = [
        ("吃瓜大会 · 世界杯瓜", [
            ("2026 世界杯决赛，西班牙 1-0 战胜的是哪支球队？",
             ["巴西", "阿根廷", "法国", "德国"], "B"),
            ("阿根廷在决赛常规时间内的射门数是？",
             ["0 次", "3 次", "7 次", "11 次"], "A"),
        ]),
        ("吃瓜大会 · 科技瓜", [
            ("{{当月芯片/AI 行业大新闻，出成选择题}}",
             ["{{选项}}", "{{选项}}", "{{选项}}", "{{选项}}"], "{{}}"),
            ("{{当月芯片/AI 行业大新闻，出成选择题}}",
             ["{{选项}}", "{{选项}}", "{{选项}}", "{{选项}}"], "{{}}"),
        ]),
    ]
    for tag_name, qs in quiz:
        s = content_page(prs, tag_name, "举牌抢答 · 翻页揭晓答案", tag="游戏时间")
        for qi, (q, opts, ans) in enumerate(qs):
            y = 1.95 + qi * 2.4
            text(s, M, y, 0.9, 0.4, f"Q{qi + 1}", size=15, bold=True, color=RED)
            text(s, M + 0.95, y - 0.04, CW - 2.6, 0.5, q, size=20, bold=True,
                 color=INK, spacing=1.4)
            for oi, opt in enumerate(opts):
                ox = M + 0.95 + (oi % 2) * 5.35
                oy = y + 0.72 + (oi // 2) * 0.66
                right = "ABCD"[oi] == ans
                rect(s, ox, oy, 4.95, 0.54,
                     fill=RED_TINT if right else RGBColor(0xF7, 0xF7, 0xF8))
                rect(s, ox, oy, 0.42, 0.54, fill=RED if right else RGBColor(0xE2, 0xE2, 0xE4))
                text(s, ox, oy + 0.13, 0.42, 0.3, "ABCD"[oi], size=13, bold=True,
                     color=WHITE if right else MUTED, align=PP_ALIGN.CENTER)
                text(s, ox + 0.62, oy + 0.14, 4.2, 0.3, opt, size=15,
                     color=INK if right else BODY)
            text(s, W - M - 1.5, y + 0.02, 1.5, 0.35, f"答案 {ans}", size=13,
                 bold=True, color=RED, align=PP_ALIGN.RIGHT)
        note(s, M, 6.45, 11, "答案底色为放映时的揭晓态，出题时先用遮罩盖住。")

    s = content_page(prs, "吃瓜大会 · 内部瓜（压轴）", "从天下事，收回自家事", tag="游戏时间")
    text(s, M, 2.05, 0.9, 0.4, "Q5", size=17, bold=True, color=RED)
    text(s, M + 1.0, 2.0, CW - 1.2, 0.6,
         "上半年，我们团队一共消灭了多少箱零食？", size=27, bold=True, color=INK)
    for oi, opt in enumerate(["{{选项}}", "{{选项}}", "{{选项}}", "{{选项}}"]):
        ox = M + 1.0 + (oi % 2) * 5.35
        oy = 3.1 + (oi // 2) * 0.8
        rect(s, ox, oy, 4.95, 0.64, fill=RGBColor(0xF7, 0xF7, 0xF8))
        rect(s, ox, oy, 0.5, 0.64, fill=RGBColor(0xE2, 0xE2, 0xE4))
        text(s, ox, oy + 0.17, 0.5, 0.3, "ABCD"[oi], size=14, bold=True,
             color=MUTED, align=PP_ALIGN.CENTER)
        text(s, ox + 0.72, oy + 0.18, 4.1, 0.3, opt, size=17, color=BODY)
    text(s, M + 1.0, 5.0, 6, 0.4, "答案：{{}}", size=18, bold=True, color=RED)
    note(s, M, 5.75, 11,
         "内部瓜只出正面趣闻：谁的专利刚授权、哪个群消息最多、上半年加了几次餐。笑点 + 归属感双杀。")

    # ---- P30-P32 团队时刻
    section_page(prs, "06", "INTEGRATION · 集成",
                 "二人同心，其利断金", "《周易 · 系辞上》",
                 "第五章 · 团队时刻", "团队时刻", 11)

    s = content_page(prs, "团队奖 · 跨团队协作奖", "全场情绪最高点", tag="团队时刻")
    pill(s, M, 1.98, 1.36, 0.34, "TEAM", RED, RED, WHITE, 11)
    text(s, M, 2.55, 8, 0.5, "{{团队奖名称}}", size=32, bold=True, color=RED)
    text(s, M, 3.22, CW, 0.5, "{{获奖团队 / 跨团队协作组}}", size=27, bold=True, color=INK)
    hline(s, M, 3.98, 6.4)
    text(s, M, 4.25, 6.4, 2.0,
         "示例颁奖词（请替换）：因为这两支团队在样片回片的关键 30 天里合并了作战节奏，"
         "把验证与保障拧成一条线，我们把「{{团队奖名称}}」颁给你们。",
         size=17, color=BODY, spacing=1.8)
    photo_slot(s, M + 7.1, 1.98, 4.4, 4.3, "获奖团队合照", "建议 3:4 竖构图",
               accent=True)

    s = new_page(prs)
    head(s, "团队合影", "四支队伍，一张照片")
    chrome(s, "团队时刻")
    photo_slot(s, M, 1.95, CW, 4.4, "四支团队大合影",
               "建议 16:9 横构图 · 现场拍完当场投屏", accent=True)
    note(s, M, 6.48, 11, "摄影提前就位；这张照片会进下次活动的「时光照片墙」。")

    # ---- P33-P38 迎新
    section_page(prs, "07", "POWER-ON · 上电",
                 "少年负壮气，奋烈自有时", "李白《少年行》",
                 "第六章 · 迎新", "迎新", 13)

    def card_wall(title, kicker, cards):
        s = content_page(prs, title, kicker, tag="迎新")
        cw_, gap_ = 3.58, 0.3
        for i, (name, tag_txt, kws) in enumerate(cards):
            cx = M + (i % 3) * (cw_ + gap_)
            cy = 1.95 + (i // 3) * 2.45
            rect(s, cx, cy, cw_, 2.22, fill=RGBColor(0xFA, 0xFA, 0xFB))
            rect(s, cx, cy, 0.05, 2.22, fill=RED)
            photo_slot(s, cx + 0.22, cy + 0.24, 1.1, 1.35, "照片", "")
            text(s, cx + 1.52, cy + 0.3, 1.9, 0.35, name, size=17, bold=True, color=INK)
            text(s, cx + 1.52, cy + 0.74, 1.9, 0.3, tag_txt, size=11, color=RED)
            text(s, cx + 1.52, cy + 1.1, 1.9, 0.55, kws, size=11, color=MUTED, spacing=1.4)
            hline(s, cx + 0.22, cy + 1.76, cw_ - 0.44, color=RGBColor(0xEC, 0xEC, 0xEC))
            text(s, cx + 0.22, cy + 1.86, cw_ - 0.44, 0.35, "「{{一句自我期待}}」",
                 size=12, color=BODY, font=SERIF)
        return s

    card_wall("新同行 · 名片墙（一）", "新员工 / 校招 / 转岗 —— 统一版式，不分高低", [
        ("{{姓名}}", "社招 · {{岗位}}", "关键词一 / 关键词二 / 关键词三"),
        ("{{姓名}}", "社招 · {{岗位}}", "关键词一 / 关键词二 / 关键词三"),
        ("{{姓名}}", "校招 · {{岗位}}", "关键词一 / 关键词二 / 关键词三"),
        ("{{姓名}}", "转岗 · {{原团队}} → {{新角色}}", "熟面孔 / 新征程 / 关键词"),
        ("{{姓名}}", "转岗 · {{原团队}} → {{新角色}}", "熟面孔 / 新征程 / 关键词"),
        ("{{姓名}}", "校招 · {{岗位}}", "关键词一 / 关键词二 / 关键词三"),
    ])

    s = card_wall("新同行 · 名片墙（二）", "实习生 —— 同一版式，不做降级处理", [
        ("{{姓名}}", "实习 · {{学校}}", "{{方向}} / {{课题}} / 关键词"),
        ("{{姓名}}", "实习 · {{学校}}", "{{方向}} / {{课题}} / 关键词"),
        ("{{姓名}}", "实习 · {{学校}}", "{{方向}} / {{课题}} / 关键词"),
    ])
    note(s, M, 4.65, 11, "每人附一句导师寄语，由导师本人现场念——比主持人代读有温度。")

    s = content_page(prs, "HRBP · 专属亮相", "能帮大家什么", tag="迎新")
    photo_slot(s, M, 1.95, 3.4, 4.35, "HRBP 照片", "建议 3:4 竖构图")
    x = M + 4.0
    text(s, x, 1.98, 7.5, 0.55, "{{HRBP 姓名}}", size=34, bold=True, color=INK)
    text(s, x, 2.7, 7.5, 0.35, "{{团队名}} HRBP", size=15, color=RED)
    hline(s, x, 3.22, 7.5)
    for i, (k, v) in enumerate([("招聘", "岗位需求对接、内推流程、面试安排"),
                                ("晋升", "职级标准解读、答辩辅导、材料准备"),
                                ("关怀", "入职融入、调岗咨询、你说了算的那些事")]):
        y = 3.55 + i * 0.88
        rect(s, x, y, 0.05, 0.52, fill=RED)
        text(s, x + 0.28, y - 0.02, 1.2, 0.35, k, size=17, bold=True, color=INK)
        text(s, x + 1.65, y + 0.04, 5.85, 0.4, v, size=14, color=BODY)
    note(s, x, 6.3, 7.5, "「有事直接找我，不用绕。」")

    s = content_page(prs, "两真一假", "新同行出题，全场竞猜", tag="迎新")
    text(s, M, 1.98, 6.5, 0.45, "{{新同行姓名}} 说：", size=22, bold=True, color=INK)
    for i, txt in enumerate(["{{自我描述一}}", "{{自我描述二}}", "{{自我描述三}}"]):
        y = 2.7 + i * 1.08
        rect(s, M, y, 7.6, 0.86, fill=RGBColor(0xF7, 0xF7, 0xF8))
        rect(s, M, y, 0.62, 0.86, fill=RGBColor(0xE2, 0xE2, 0xE4))
        text(s, M, y + 0.26, 0.62, 0.35, "①②③"[i], size=17, bold=True,
             color=MUTED, align=PP_ALIGN.CENTER)
        text(s, M + 0.88, y + 0.27, 6.5, 0.4, txt, size=18, color=BODY)
    x = M + 8.3
    rect(s, x, 2.7, 0.05, 0.4, fill=RED)
    text(s, x + 0.25, 2.68, 3.2, 0.4, "哪一句是假的？", size=20, bold=True, color=RED)
    text(s, x, 3.45, 3.4, 1.8, "全场举手竞猜\n猜中的队 +2 分\n\n答案由本人揭晓",
         size=14, color=MUTED, spacing=1.7)
    note(s, M, 6.15, 11,
         "只安排提前沟通过、意愿明确的新人；其余名片墙带过即可，别让人当众社死。")

    game_page(prs, "游戏⑦ 数字抱团",
              "全员起立，新老同事打散站位\n"
              "主持人喊数字，就地抱成对应人数的团\n"
              "落单的淘汰，坚持到最后的队得分",
              "冠军队 3 分",
              "口播规则即可。这个游戏的真正目的是——让新人一分钟内认识五个人。")

    # ---- P39-P43 互动同袍
    section_page(prs, "08", "HANDSHAKE · 握手",
                 "岂曰无衣？与子同袍", "《诗经 · 秦风 · 无衣》",
                 "第七章 · 互动同袍", "同袍", 15)

    game_page(prs, "游戏⑧ 心有灵犀",
              "每队 2 人一组，背对背坐\n"
              "同一道题各自写答案：「TA 最常点的外卖是？」\n"
              "两人答案一致即得分",
              "每题 2 分",
              "老搭档容易翻车，新同事反而常常心有灵犀。")

    s = content_page(prs, "Kudos · 谢谢你", "点名感谢一位同事，必须说具体的事", tag="同袍")
    text(s, M, 1.92, CW, 0.4,
         "规则：说名字 + 说那件事 + 说为什么。不许说「感谢大家」。", size=16, color=BODY)
    kudos = [
        ("谢谢 {{姓名}}", "上次我卡在环境搭不起来，你直接过来坐我旁边弄了一下午。", 0.0),
        ("谢谢 {{姓名}}", "那份交接文档写得太清楚了，我照着做没踩一个坑。", -1.1),
        ("谢谢 {{姓名}}", "我请假那周，你把我的活儿全接了还没跟我提过一句。", 0.8),
    ]
    for i, (who, what, tilt) in enumerate(kudos):
        x = M + i * 3.95
        card = rect(s, x, 2.65, 3.6, 2.5, fill=RGBColor(0xFF, 0xF8, 0xE1),
                    line_color=RGBColor(0xF0, 0xE2, 0xB8))
        card.rotation = tilt
        rect(s, x + 1.5, 2.55, 0.6, 0.22, fill=RGBColor(0xE8, 0xE4, 0xD6))
        text(s, x + 0.35, 2.98, 3.0, 0.4, who, size=17, bold=True, color=INK)
        text(s, x + 0.35, 3.55, 2.95, 1.4, what, size=13, color=BODY,
             font=SERIF, spacing=1.7)
    note(s, M, 5.6, 11, "以上为预埋打样（便利贴样式）。主持人先念这三条，破冰后再请现场发言。")

    s = content_page(prs, "AMA · 有话直说", "管理层答问 · 问题匿名收集", tag="同袍")
    for i, q in enumerate(["{{匿名问题一}}", "{{匿名问题二}}", "{{匿名问题三}}"]):
        y = 2.0 + i * 1.02
        rect(s, M, y, CW, 0.82, fill=RGBColor(0xFA, 0xFA, 0xFB))
        rect(s, M, y, 0.05, 0.82, fill=RED)
        text(s, M + 0.4, y + 0.24, 0.5, 0.4, "Q", size=17, bold=True, color=RED)
        text(s, M + 1.0, y + 0.25, CW - 1.6, 0.4, q, size=18, color=BODY)
    box = rect(s, M, 5.2, CW, 0.95, fill=None, line_color=RGBColor(0xD6, 0xD6, 0xD8))
    box.line.width = Pt(1.0)
    text(s, M, 5.45, CW, 0.5, "现场提问位 —— 举手就行，不记名",
         size=17, bold=True, color=MUTED, align=PP_ALIGN.CENTER)
    note(s, M, 6.45, 11, "时间不够时，AMA 缩至 3 个问题；这一页可直接跳过。")

    # ---- P44-P45 氛围预告
    section_page(prs, "09", "NEXT TAPE-OUT · 下一次流片",
                 "人生得意须尽欢", "李白《将进酒》",
                 "第八章 · 氛围预告", "氛围预告", 17)

    s = content_page(prs, "下半年，我们还要一起做这些", "预告片", tag="氛围预告")
    events = [
        ("8 月", "K歌之王", "全员海选 + 决赛之夜", True),
        ("9 月", "秋日团建", "户外 · 两天一夜", False),
        ("10 月", "生日会", "季度集体庆生", False),
        ("12 月", "年终盛典", "年度颁奖 + 尾牙", False),
    ]
    cw_, gap_ = 2.75, 0.29
    for i, (month, name, desc, star) in enumerate(events):
        x = M + i * (cw_ + gap_)
        rect(s, x, 2.0, cw_, 3.2, fill=NAVY if star else RGBColor(0xFA, 0xFA, 0xFB))
        rect(s, x, 2.0, cw_, 0.06, fill=RED)
        text(s, x + 0.35, 2.35, cw_ - 0.7, 0.35, month, size=15, bold=True,
             color=RED_LT if star else RED)
        text(s, x + 0.35, 2.9, cw_ - 0.7, 0.5, name, size=24, bold=True,
             color=WHITE if star else INK)
        hline(s, x + 0.35, 3.55, cw_ - 0.7,
              color=RGBColor(0x2A, 0x40, 0x60) if star else RGBColor(0xEC, 0xEC, 0xEC))
        text(s, x + 0.35, 3.75, cw_ - 0.7, 0.7, desc, size=13,
             color=DIM if star else MUTED, spacing=1.4)
        if star:
            pill(s, x + 0.35, 4.5, 2.0, 0.4, "现在就能报名 →", None, RED_LT, WHITE, 12)
    photo_slot(s, M + 9.55, 5.42, 1.2, 1.2, "二维码", "")
    text(s, M, 5.55, 8.8, 0.9,
         "扫右边的码：报名 K歌之王，或者投票「最想看谁上台」。\n现在扫，散会前公示结果。",
         size=15, color=BODY, spacing=1.7)

    # ---- P46-P50 尾声
    section_page(prs, "10", "ALL LIT · 全亮",
                 "长风破浪会有时，直挂云帆济沧海", "李白《行路难》",
                 "尾声", "尾声", 20)

    s = content_page(prs, "「氛围之王」揭晓", "全场积分赛 · 最终排名", tag="尾声")
    rect(s, M, 1.95, 7.0, 2.35, fill=NAVY)
    rect(s, M, 1.95, 7.0, 0.06, fill=RED)
    text(s, M + 0.5, 2.28, 2.2, 0.35, "CHAMPION", size=12, bold=True, color=RED_LT)
    text(s, M + 0.5, 2.72, 6.0, 0.9, "{{冠军队名}}", size=48, bold=True, color=WHITE)
    text(s, M + 0.5, 3.72, 6.0, 0.4, "总积分 {{分数}} 分", size=17, color=DIM)
    ring(s, 7.5, 3.1, 0.95, RGBColor(0x25, 0x40, 0x66))
    x = M + 7.4
    for i, r in enumerate(["第 2 名", "第 3 名", "第 4 名"]):
        y = 1.95 + i * 0.8
        text(s, x, y + 0.12, 1.0, 0.35, f"{i + 2:02d}", size=20, bold=True, color=FAINT)
        text(s, x + 0.95, y + 0.18, 2.0, 0.35, "{{队名}}", size=16, color=INK)
        text(s, x + 2.8, y + 0.2, 1.2, 0.35, "{{分}} 分", size=14, color=MUTED,
             align=PP_ALIGN.RIGHT)
        hline(s, x, y + 0.68, 4.0, color=RGBColor(0xEE, 0xEE, 0xEE))
    note(s, M, 4.75, 11, "过程计分用现场白板手写，这一页只做最终揭晓。")
    text(s, M, 5.35, CW, 0.4, "奖品：零食礼包 + 流动奖杯（下次活动前由冠军队保管）",
         size=15, color=BODY)

    s = content_page(prs, "感谢罐 · 想对你说", "抽读 3 条", tag="尾声")
    text(s, M, 2.05, 6.5, 2.6,
         "会前一周收集的匿名感谢，现场随机抽读三条。\n\n"
         "念到名字的同学，站起来让大家看见你。\n\n"
         "没抽到的，会后一条不落地转达给本人。",
         size=17, color=BODY, spacing=1.9)
    card = rect(s, M + 7.0, 2.0, 4.5, 3.5, fill=RGBColor(0xFF, 0xF8, 0xE1),
                line_color=RGBColor(0xF0, 0xE2, 0xB8))
    card.rotation = -1.2
    text(s, M + 7.4, 2.4, 3.7, 0.4, "示例", size=12, color=MUTED)
    text(s, M + 7.4, 2.9, 3.75, 2.2,
         "「{{姓名}}，那天我搞砸了一个测试，\n是你陪我一起重跑到半夜，\n"
         "还说没关系，谁都有第一次。」",
         size=15, color=BODY, font=SERIF, spacing=1.9)
    note(s, M, 6.3, 11, "抽读顺序提前排好，避免连续抽到同一个团队。")

    s = content_page(prs, "管理者寄语", "", tag="尾声")
    text(s, M, 2.2, 1.0, 1.0, "“", size=120, color=RGBColor(0xF0, 0xF0, 0xF0), font=SERIF)
    text(s, M + 0.55, 2.45, CW - 1.0, 2.6,
         "{{寄语第一句，不超过 3 行}}\n\n{{寄语第二句}}\n\n{{寄语第三句}}",
         size=26, color=INK, font=SERIF, spacing=1.9)
    hline(s, W - M - 3.5, 5.75, 3.5)
    text(s, M, 5.95, CW, 0.4, "—— {{主管姓名}}", size=16, color=MUTED,
         align=PP_ALIGN.RIGHT)

    s = new_page(prs, dark=True)
    trace(s, [(0, 6.6), (2.2, 6.6), (2.2, 5.9), (4.1, 5.9)])
    rect(s, 0, 0, 0.17, H, fill=RED)
    # 尾声满屏火种：光点系统的终点
    for i, (x, y) in enumerate(SPARK_POS):
        if y < 1.9 or y > 6.1:
            glow(s, x, y, 0.05 + (i % 3) * 0.014)
    text(s, 1.15, 0.88, 10.5, 0.8, "这个夏天，我们都被点亮了", size=40, bold=True,
         color=WHITE)
    rect(s, 1.15, 1.82, 1.2, 0.05, fill=SPARK)
    photo_slot(s, 1.15, 2.18, 10.6, 3.8, "全员大合影",
               "现场拍完立即投屏 · 16:9 横构图", dark=True)
    note(s, 1.15, 6.3, 10, "散会前 24 小时内发全员群。", color=DIM)
    chrome(s, "尾声", dark=True)

    # ---- 封底
    s = new_page(prs, dark=True)
    wafer(s, 2.1, 3.75, 2.6, cell=0.44, hot=[12, 30])
    for x, y in [(6.2, 1.75), (7.9, 1.35), (10.4, 1.9), (11.8, 5.6), (9.2, 6.1)]:
        glow(s, x, y, 0.055)
    text(s, 5.9, 2.85, 6.5, 0.9, "谢谢大家", size=46, bold=True, color=WHITE)
    rect(s, 5.9, 3.95, 1.2, 0.05, fill=SPARK)
    text(s, 5.9, 4.3, 6.5, 0.4, "点亮三芯 · 同频一夏", size=19, color=SPARK)
    text(s, 5.9, 4.85, 6.5, 0.35, "{{团队名}}  ·  {{年月}}", size=15, color=DIM)
    hline(s, 5.9, 6.15, 5.6, color=RGBColor(0x22, 0x38, 0x58))
    text(s, 5.9, 6.35, 6.5, 0.3,
         "本次民主生活会由 AI 协作策划 · {{制作耗时}}完成", size=11, color=DIM)
    chrome(s, "", dark=True, count=False)

    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return len(prs.slides._sldIdLst)


def main() -> int:
    ap = argparse.ArgumentParser(description="生成「点亮三芯 · 同频一夏」民主生活会 PPT")
    ap.add_argument("-o", "--output", default="output/点亮三芯_同频一夏.pptx")
    args = ap.parse_args()
    out = Path(args.output)
    n = build(out)
    print(f"OK -> {out}  共 {n} 页")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

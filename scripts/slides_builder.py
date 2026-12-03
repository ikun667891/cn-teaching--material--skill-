# -*- coding: utf-8 -*-
"""
slides_builder —— 讲课课件版式库（16:9）

统一版式：白底 · 深蓝 #1F4E79 · 橙 #C55A11 · 左侧竖条 · 标题下橙线
答案默认隐藏，教师单击后淡入，且精确落在题目括号正中。

用法：
    from slides_builder import Deck

    d = Deck()
    d.cover("1.1 反比例函数的概念", "人教版数学九年级下册 · 第 26 章")
    s = d.page("反比例函数的定义", tag="26.1")
    d.bullets(s, ["形如 y = k/x（k≠0）", "k 叫比例系数"])
    d.choice(s, 0, "y = 3/x", "是", "k = 3")
    d.save("out/slides.pptx")

命令行：
    python slides_builder.py --demo
"""

from __future__ import annotations

import os
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

try:
    from pptx_click_animation import add_click_animations
except ImportError:  # 允许从项目根目录运行
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from pptx_click_animation import add_click_animations

NAVY = RGBColor(0x1F, 0x4E, 0x79)
ORANGE = RGBColor(0xC5, 0x5A, 0x11)
RED = RGBColor(0xC0, 0x00, 0x00)
GREEN = RGBColor(0x2E, 0x6B, 0x3E)
DARK = RGBColor(0x33, 0x33, 0x33)
GRAY = RGBColor(0x7F, 0x7F, 0x7F)
LIGHT = RGBColor(0xEE, 0xF3, 0xF9)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT = "微软雅黑"
SLIDE_W, SLIDE_H = 13.333, 7.5


def _set_font(run, size=18, bold=False, color=DARK, font=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            rPr.append(parse_xml('<%s %s typeface="%s"/>' % (tag, nsdecls("a"), font)))
        else:
            el.set("typeface", font)


class Deck:
    """一份课件的构建器。"""

    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width = Inches(SLIDE_W)
        self.prs.slide_height = Inches(SLIDE_H)
        self._n = 0

    # ---------------- 基础元素 ----------------

    def _slide(self):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self._rect(s, 0, 0, SLIDE_W, SLIDE_H, WHITE)
        self._n += 1
        return s

    def _rect(self, slide, l, t, w, h, color):
        sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = color
        sh.line.fill.background()
        sh.shadow.inherit = False
        return sh

    def _card(self, slide, l, t, w, h, fill=LIGHT):
        sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(l), Inches(t), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
        sh.line.color.rgb = RGBColor(0xD4, 0xE4, 0xF2)
        sh.line.width = Pt(1)
        sh.shadow.inherit = False
        try:
            sh.adjustments[0] = 0.05
        except Exception:
            pass
        return sh

    def _text(self, slide, l, t, w, h, lines, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
        """
        lines: [(text, size, bold, color)] 或
               [(text, size, bold, color, space_before)] 或
               [(text, size, bold, color, space_before, line_spacing)]
        """
        box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, m, 0)
        for i, item in enumerate(lines):
            text, size, bold, color = item[0], item[1], item[2], item[3]
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = item[5] if len(item) > 5 else 1.3
            if len(item) > 4:
                p.space_before = Pt(item[4])
            r = p.add_run()
            r.text = text
            _set_font(r, size, bold, color)
        return box

    # ---------------- 页面模板 ----------------

    def cover(self, title, subtitle="", meta="", footer=""):
        """封面：左侧深蓝 + 橙双竖条，右上三层同心圆。"""
        s = self._slide()
        self._rect(s, 0, 0, 0.55, SLIDE_H, NAVY)
        self._rect(s, 0.55, 0, 0.12, SLIDE_H, ORANGE)
        for d, c in ((2.6, RGBColor(0xE8, 0xF0, 0xF8)),
                     (1.9, RGBColor(0xD4, 0xE4, 0xF2)),
                     (1.2, RGBColor(0xBF, 0xD6, 0xEA))):
            sh = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(12.6 - d / 2),
                                    Inches(1.9 - d / 2), Inches(d), Inches(d))
            sh.fill.solid()
            sh.fill.fore_color.rgb = c
            sh.line.fill.background()
            sh.shadow.inherit = False

        if subtitle:
            self._text(s, 1.6, 1.72, 10.4, 0.5, [(subtitle, 16, False, GRAY)])
        self._text(s, 1.6, 2.32, 10.4, 1.1, [(title, 44, True, NAVY)])
        self._rect(s, 1.65, 3.62, 1.9, 0.07, ORANGE)
        if meta:
            self._text(s, 1.6, 3.92, 10.4, 0.5, [(meta, 18, False, DARK)])
        if footer:
            self._text(s, 1.6, 6.52, 10.4, 0.4, [(footer, 12, False, GRAY)])
        return s

    def page(self, title, tag="", pno=True, line=True):
        """内容页：左侧竖条 + 30pt 标题 + 橙色短线 + 右上标签 + 右下页码。"""
        s = self._slide()
        self._rect(s, 0, 0, 0.28, SLIDE_H, NAVY)
        self._text(s, 0.78, 0.52, 9.4, 0.7, [(title, 30, True, NAVY)])
        if line:
            self._rect(s, 0.80, 1.30, 1.15, 0.06, ORANGE)
        if tag:
            self._text(s, 9.9, 0.60, 2.8, 0.4, [(tag, 12, False, GRAY)], align=PP_ALIGN.RIGHT)
        if pno:
            self._text(s, 12.0, 6.98, 0.8, 0.32, [(str(self._n), 11, False, GRAY)],
                       align=PP_ALIGN.RIGHT)
        return s

    # ---------------- 内容块 ----------------

    def bullets(self, slide, items, top=1.85, height=1.25, gap=1.55, left=0.85, width=11.6,
                accent=ORANGE, size=20, note_size=15):
        """
        items: [(主句, 说明)] 或 [主句, ...]
        每项一张卡片 + 左侧色条。
        """
        for i, it in enumerate(items):
            head, note = (it if isinstance(it, (tuple, list)) else (it, None))
            y = top + i * gap
            self._card(slide, left, y, width, height)
            self._rect(slide, left, y, 0.09, height, accent)
            self._text(slide, left + 0.33, y + 0.20, width - 0.5, 0.5,
                       [(head, size, True, NAVY)])
            if note:
                self._text(slide, left + 0.33, y + 0.74, width - 0.5, 0.42,
                           [(note, note_size, False, GRAY)])

    def formula(self, slide, formula, desc=None, top=2.35, size=32):
        """居中大公式 + 可选说明。"""
        self._text(slide, 0.85, top, 11.6, 0.9, [(formula, size, True, NAVY)],
                   align=PP_ALIGN.CENTER)
        if desc:
            self._text(slide, 0.85, top + 1.0, 11.6, 0.6, [(desc, 18, False, DARK)],
                       align=PP_ALIGN.CENTER)

    def choice(self, slide, index, question, answer, note="", top=2.10, row_h=1.16,
               answer_size=18):
        """
        一道「括号内填答案」的选择/判断题。

        - 题目、括号、答案三个文本框 left/top/width/height 完全一致地垂直居中对齐
        - 答案默认隐藏，单击后淡入
        - 解析在题目同一行右侧

        返回 (答案 shape id, 解析 shape id)
        """
        qy = top + index * row_h
        self._card(slide, 0.85, qy, 11.6, 1.0, WHITE)
        row_t, row_h2 = qy + 0.24, 0.52

        self._text(slide, 1.10, row_t, 3.9, row_h2, [(question, 19, False, DARK)],
                   anchor=MSO_ANCHOR.MIDDLE)
        self._text(slide, 5.05, row_t, 0.95, row_h2, [("（　）", 19, False, DARK)],
                   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        a_box = self._text(slide, 5.05, row_t, 0.95, row_h2,
                           [(answer, answer_size, True, GREEN)],
                           align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        n_box = self._text(slide, 6.15, row_t, 6.1, row_h2, [(note, 15, False, GRAY)],
                           anchor=MSO_ANCHOR.MIDDLE)
        return a_box.shape_id, n_box.shape_id

    def reveal(self, slide, shape_ids, duration=400, effect="fade"):
        """给一批 shape 挂「单击出现」。每次调用 = 一个点击步骤。"""
        return add_click_animations(slide, list(shape_ids), duration=duration, effect=effect)

    def save(self, path):
        os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
        self.prs.save(path)
        return path


# --------------------------------------------------------------------------
# 示例
# --------------------------------------------------------------------------

def _demo():
    d = Deck()
    d.cover("1.1  反比例函数的概念",
            "人教版数学 · 九年级下册 · 第 26 章",
            "第 1 课时  ·  40 分钟  ·  新授课",
            "2024 年审定")

    s = d.page("这节课学什么", tag="26.1")
    d.bullets(s, [
        ("一", "什么样的两个量，叫成反比例"),
        ("二", "y = k / x 里的 k 是什么，k 为什么不能是 0"),
        ("三", "给出一对 x、y 的值，怎么把式子求出来"),
    ])

    s = d.page("反比例函数的定义", tag="26.1")
    d._card(s, 0.85, 1.72, 11.6, 1.72, RGBColor(0xF7, 0xF7, 0xF7))
    d._text(s, 1.15, 1.92, 11.0, 1.4, [
        ("一般地，形如  y = k / x  （k 为常数，k ≠ 0）", 22, False, DARK),
        ("的函数叫做反比例函数，k 叫做比例系数。", 22, False, DARK, 10),
    ])
    d._text(s, 0.85, 3.72, 11.6, 0.45, [("三种写法，说的是同一个东西", 17, True, ORANGE)])
    for i, (f, note) in enumerate([("y = k / x", "分母是 x"),
                                   ("x · y = k", "乘积是定值"),
                                   ("y = k x⁻¹", "负指数")]):
        x = 0.85 + i * 3.95
        d._card(s, x, 4.25, 3.65, 1.65)
        d._text(s, x, 4.55, 3.65, 0.6, [(f, 26, True, NAVY)], align=PP_ALIGN.CENTER)
        d._text(s, x, 5.28, 3.65, 0.4, [(note, 14, False, GRAY)], align=PP_ALIGN.CENTER)

    s = d.page("判断练习", tag="26.1")
    d._text(s, 0.85, 1.62, 11.6, 0.4,
            [("判断下面各式是不是反比例函数，是的话写出 k。", 16, False, GRAY)])
    rows = [
        ("1.  y = 3 / x", "是", "k = 3"),
        ("2.  y = -x / 3", "不是", "这是正比例函数，k = -1/3"),
        ("3.  y = 1 / (5x)", "是", "k = 1/5"),
        ("4.  y = -1 / (11x)", "是", "k = -1/11"),
    ]
    for i, (q, a, n) in enumerate(rows):
        ids = d.choice(s, i, q, a, n)
        d.reveal(s, ids)          # 每题一个独立点击

    s = d.page("已知一对 x、y，求表达式", tag="26.1")
    d._card(s, 0.85, 1.72, 11.6, 1.1, RGBColor(0xF7, 0xF7, 0xF7))
    d._text(s, 1.15, 1.94, 11.0, 0.7,
            [("y 是 x 的反比例函数，当 x = 3 时，y = -4。求 y 与 x 的关系式。", 19, False, DARK)])
    steps = [("设", "y = k / x", "先按定义把式子设出来"),
             ("代", "-4 = k / 3", "把 x = 3、y = -4 代进去"),
             ("求", "k = -12", "解出比例系数"),
             ("写", "y = -12 / x", "把 k 写回式子")]
    ids = []
    for i, (k, f, note) in enumerate(steps):
        y = 3.02 + i * 1.02
        d._rect(s, 0.95, y + 0.06, 0.62, 0.62, NAVY)
        d._text(s, 0.95, y + 0.13, 0.62, 0.5, [(k, 20, True, WHITE)], align=PP_ALIGN.CENTER)
        box = d._text(s, 1.80, y + 0.08, 3.6, 0.55, [(f, 22, True, ORANGE)])
        d._text(s, 5.70, y + 0.16, 6.4, 0.45, [(note, 15, False, GRAY)])
        ids.append(box.shape_id)
    d.reveal(s, ids)              # 点一下，四步依次淡入

    s = d.page("作业", tag="26.1")
    for i, (head, text, color) in enumerate([
        ("课堂作业", "教材第 11 页  习题 26.1  第 1、2、4 题", NAVY),
        ("思考题", "若 y = (m+2)x^(m²-3) 是反比例函数，求 m 的值。", ORANGE),
        ("挑战一下", "在同一坐标系里画 y = 6/x 和 y = -6/x，看两支分别落在哪两个象限。", GRAY),
    ]):
        y = 1.75 + i * 1.72
        d._card(s, 0.85, y, 11.6, 1.5, RGBColor(0xF7, 0xF7, 0xF7) if i == 2 else LIGHT)
        d._rect(s, 0.85, y, 0.09, 1.5, color)
        d._text(s, 1.18, y + 0.22, 11.0, 0.45, [(head, 18, True, color)])
        d._text(s, 1.18, y + 0.75, 10.9, 0.6, [(text, 16, False, DARK)])

    out_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "out")
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, "slides_demo.pptx")
    d.save(out)
    print("已生成:", os.path.abspath(out))
    print("页数:", len(d.prs.slides._sldIdLst))
    print("大小: %.1f KB" % (os.path.getsize(out) / 1024))


if __name__ == "__main__":
    if "--demo" in sys.argv:
        _demo()
    else:
        print(__doc__)

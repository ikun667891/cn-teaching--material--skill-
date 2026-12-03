# -*- coding: utf-8 -*-
"""
lesson_docx —— 教案 Word 排版库

A4 / 页边距 2.5cm / 标题 19pt 加粗居中 / 一级标题 15pt 加粗 / 正文 12pt 宋体 1.5 倍行距

用法：
    from lesson_docx import new_doc, title, h1, body, process_table

    doc = new_doc()
    title(doc, "《反比例函数的概念》教学设计教案", "人教版数学九年级下册 · 26.1")
    h1(doc, "一、教材分析")
    body(doc, "本课是……")
    process_table(doc, [(环节, 教师活动, 学生活动, 评价, 设计意图), ...])
    doc.save("lesson.docx")

命令行：
    python lesson_docx.py --demo     # 生成 out/lesson_demo.docx
"""

from __future__ import annotations

import os
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

BODY_FONT = "宋体"
HEAD_FONT = "黑体"
WEST_FONT = "Times New Roman"

# 教学过程表五列宽度（cm），合计 16.0 = A4 21cm - 左右边距 5cm
PROCESS_WIDTHS = (2.9, 4.6, 3.0, 2.7, 2.8)


def _set_cn(run, font_name: str) -> None:
    """同时设置西文与中文字体（只设 font.name 中文会回退宋体）。"""
    run.font.name = WEST_FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def new_doc() -> Document:
    """A4 纵向，四周 2.5cm 页边距，正文 12pt 宋体。"""
    d = Document()
    s = d.sections[0]
    s.page_width = Cm(21.0)
    s.page_height = Cm(29.7)
    for attr in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(s, attr, Cm(2.5))
    st = d.styles["Normal"]
    st.font.name = WEST_FONT
    st.font.size = Pt(12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
    return d


def title(doc: Document, text: str, subtitle: str | None = None) -> None:
    """封面标题：19pt 加粗居中 + 12pt 加粗副标题。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(19)
    _set_cn(r, HEAD_FONT)
    if subtitle:
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(14)
        r2 = p2.add_run(subtitle)
        r2.bold = True
        r2.font.size = Pt(12)
        _set_cn(r2, BODY_FONT)


def h1(doc: Document, text: str) -> None:
    """一级标题：15pt 加粗。"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after = Pt(6)
    pf.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(15)
    _set_cn(r, HEAD_FONT)


def h2(doc: Document, text: str) -> None:
    """二级标题 / 表题：12pt 加粗。"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(8)
    pf.space_after = Pt(4)
    pf.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(12)
    _set_cn(r, BODY_FONT)


def body(doc: Document, text: str, indent: bool = True) -> None:
    """正文：12pt，1.5 倍行距，首行缩进 2 字符。支持 **加粗** 行内标记。"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    if indent:
        pf.first_line_indent = Cm(0.74)
    pf.line_spacing = 1.5
    pf.space_after = Pt(3)
    for i, seg in enumerate(text.split("**")):
        if not seg:
            continue
        r = p.add_run(seg)
        r.bold = i % 2 == 1
        r.font.size = Pt(12)
        _set_cn(r, BODY_FONT)


def _shade(cell, hex_color: str = "D9D9D9") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _cell(cell, text, bold=False, size=10.5, center=False) -> None:
    cell.text = ""
    par = cell.paragraphs[0]
    par.paragraph_format.space_before = Pt(3)
    par.paragraph_format.space_after = Pt(3)
    par.paragraph_format.line_spacing = 1.25
    if center:
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for j, seg in enumerate(str(text).split("\n")):
        if j > 0:
            par = cell.add_paragraph()
            par.paragraph_format.space_before = Pt(0)
            par.paragraph_format.space_after = Pt(3)
            par.paragraph_format.line_spacing = 1.25
            if center:
                par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for i, s in enumerate(seg.split("**")):
            if not s:
                continue
            r = par.add_run(s)
            r.bold = bold or (i % 2 == 1)
            r.font.size = Pt(size)
            _set_cn(r, BODY_FONT)


def _finish_table(tb, widths, header_shade=True) -> None:
    """列宽 + 单元格内边距 + 表头跨页重复。"""
    for j, w in enumerate(widths):
        for row in tb.rows:
            row.cells[j].width = Cm(w)

    tblPr = tb._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", 80), ("bottom", 80), ("left", 120), ("right", 120)):
        el = OxmlElement("w:%s" % side)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)

    trPr = tb.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)


def table(doc, header, rows, widths, size=10.5, first_col_bold=False, center_cols=()):
    """通用表格。header 为表头列表，rows 为二维列表。"""
    tb = doc.add_table(rows=1 + len(rows), cols=len(widths))
    tb.style = "Table Grid"
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    tb.autofit = False

    for j, h in enumerate(header):
        _cell(tb.rows[0].cells[j], h, bold=True, size=size, center=True)
        _shade(tb.rows[0].cells[j])

    for i, row in enumerate(rows, start=1):
        for j in range(len(widths)):
            val = row[j] if j < len(row) else ""
            _cell(tb.rows[i].cells[j], val,
                  bold=(first_col_bold and j == 0), size=size,
                  center=(j in center_cols))
    _finish_table(tb, widths)
    return tb


def process_table(doc, rows):
    """
    教学过程五列表。

    rows: list of (教学环节, 教师活动, 学生活动, 评价, 设计意图)
          教学环节里可用 \\n 分行，例如 "复习导入\\n（2 分钟）\\n〔课+板〕"
    """
    return table(
        doc,
        ["教学环节（用时）", "教师活动", "学生活动", "评价（达标标准）", "设计意图"],
        rows,
        PROCESS_WIDTHS,
        first_col_bold=True,
        center_cols=(0,),
    )


def support_table(doc, rows):
    """
    支架预设表（学生答不出时的降阶路径）。

    rows: list of (卡点, 学生可能卡住, 第一层降阶, 第二层降阶)
    """
    return table(
        doc,
        ["卡点（环节）", "学生可能卡住", "第一层降阶（更小的步子）", "第二层降阶（退到具体数值）"],
        rows,
        (3.0, 4.2, 4.4, 4.4),
        first_col_bold=True,
    )


def kv_table(doc, pairs, widths=(3.2, 12.8)):
    """基本信息两列表（课题 / 教材 / 课型课时 …）。"""
    tb = doc.add_table(rows=len(pairs), cols=2)
    tb.style = "Table Grid"
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    tb.autofit = False
    for i, (k, v) in enumerate(pairs):
        _cell(tb.rows[i].cells[0], k, bold=True, center=True)
        _shade(tb.rows[i].cells[0], "F2F2F2")
        _cell(tb.rows[i].cells[1], v)
        tb.rows[i].cells[0].width = Cm(widths[0])
        tb.rows[i].cells[1].width = Cm(widths[1])
    return tb


def page_break(doc) -> None:
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


# --------------------------------------------------------------------------
# 示例
# --------------------------------------------------------------------------

def _demo() -> None:
    doc = new_doc()
    title(doc, "《反比例函数的概念》教学设计教案",
          "人教版数学九年级下册 · 第 26 章 反比例函数 · 26.1")
    kv_table(doc, [
        ("课题", "26.1 反比例函数的概念"),
        ("选用教材", "人教版数学九年级下册（2024 审定）"),
        ("课型 / 课时", "新授课 / 1 课时（40 分钟）"),
        ("适用对象", "九年级学生；供青年教师与有经验教师共用"),
    ])

    h1(doc, "一、教材分析")
    body(doc, "本课是反比例函数的起始概念课。学生已学过正比例函数、一次函数与函数一般概念，"
              "本节要把「两个量的乘积是定值」这一关系提炼成 y = k/x 的形式，"
              "为后续图象与性质、实际应用打底。")

    h1(doc, "二、学情分析")
    body(doc, "学生能由实际情境列出关系式，但常把「和一定」「差一定」误判为反比例；"
              "对 k ≠ 0 的必要性缺少追问；负指数形式 y = kx⁻¹ 识别困难。")

    h1(doc, "三、教学目标")
    body(doc, "**目标 1** 能从路程、总价、总量三类情境中归纳「乘积是定值」的判据，"
              "独立写出 y = k/x 形式（课堂练习 4 题，做对不少于 3 题）。")
    body(doc, "**目标 2** 能判断给定式子是否为反比例函数并写出比例系数 k"
              "（探索单 5 行判对不少于 4 行，含负指数与分母带系数两类变式）。")
    body(doc, "**目标 3** 能说明 k = 0 时 y 恒为 0、不随 x 变化，从而解释 k ≠ 0 的必要性。")

    h1(doc, "四、教学重难点")
    body(doc, "**重点**：反比例函数的概念与一般式、三种等价形式、比例系数 k 的识别。")
    body(doc, "**难点**：k ≠ 0 的必要性；自变量取值范围的双重依据；伪反比例函数（分母为 x+1、x²）的辨别。")

    h1(doc, "五、教学方法与教学准备")
    body(doc, "**教学方法**：情境教学、对比归纳、讲练结合、例题示范与变式辨析。")
    body(doc, "**教学用具**：多媒体课件、探索单（只印题目）、当堂检测小测纸（只印题目）。")

    h1(doc, "六、教学过程")
    process_table(doc, [
        ("复习导入\n（2 分钟）\n〔课+板〕",
         "课件竖排出示三组数：3 配 4、6 配 2、12 配 1，数与数之间留白。教师逐个读出配法，"
         "约 15 秒。问：「看出来我按什么配的吗？」",
         "读出三组数对的配法，观察后说出「每两个数乘起来都是 12」。\n"
         "抢答 4 接 3、2 接 6、1 接 12。",
         "能说出「乘起来都是 12」（口头，覆盖 80% 以上）；抢答三次至少答对两次。",
         "三个动作给 2 分钟，第 2 分钟末必须进入情境。原稿五个动作会让开场同时记两条规则，"
         "已下移到情境环节。"),
        ("情境探究\n（3 分钟）\n〔课+板〕",
         "出示教材「做一做」：小明家离学校 2 km，步行速度 v km/h，所用时间 t h；留白填 vt = ＿＿。"
         "同一屏右侧并排 y = 2x。",
         "独立填空 vt = 2，说出关系式 t = 2/v。\n齐答 y = 2x 的对应值（x=1 时 y=2、x=2 时 y=4）。",
         "能说出乘积一定、看出 x 在分母与 y = 2x 的差别，指出 v 与 t 成反比例关系。",
         "情境只保留一个生活锚点，与 y = 2x 同屏并排对照：常数不同、只换 x 的位置，"
         "差别归到「x 在分子还是分母」。"),
    ])

    h1(doc, "附表 2  支架预设（学生答不出时的降阶路径）")
    support_table(doc, [
        ("① 复习导入\n三组数配对",
         "抢答报 5 时卡住，说不出「为什么每次只有一个答案」",
         "「3 乘几是 12？6 呢？12 呢？把三组横着乘一乘，看得数一样吗？」",
         "「报 4 时你接 3，4 乘 3 是几？报 1 时接 12，1 乘 12 是几？」"),
        ("② 情境探究\n与 y = 2x 对照",
         "只说「一个变大一个变小」，说不清「反」在哪",
         "「把两个量乘一乘，等号右边是几？换个速度值再乘，还是它吗？」",
         "「v=1、2、4 分别代进 y = 2x 与 t = 2/v，一个变大一个变小，差别在 v 的什么位置？」"),
    ])

    h1(doc, "七、教学图表补充与参考答案")
    h2(doc, "表 1  三类函数对比")
    table(doc, ["函数类型", "一般式", "常量条件", "自变量取值范围"], [
        ("正比例函数", "y = kx（k≠0）", "k≠0", "全体实数"),
        ("一次函数", "y = kx + b（k≠0）", "k≠0，b 为任意实数", "全体实数"),
        ("反比例函数", "y = k/x（k≠0）", "k≠0", "x ≠ 0"),
    ], (3.2, 4.6, 3.6, 4.6), first_col_bold=True)

    h1(doc, "八、板书设计（主板 / 副板分栏）")
    body(doc, "主板从上课第一分钟保留到下课，只放整节课要保留的内容；副板写满即擦。")
    table(doc, ["主板（不擦）", "副板（写满即擦）"], [(
        "一、定义：y = k/x（k≠0），k 为比例系数\n"
        "二、自变量取值范围：x ≠ 0\n"
        "三、三种写法：y=k/x ｜ xy=k ｜ y=kx⁻¹\n"
        "四、判断两步：先看分母是不是单独的 x，再看 k≠0",
        "· 学生举例与辨析记录\n· y=2x（x 在分子）｜ t=2/v（x 在分母）\n· 课堂练习演算区"
    )], (8.0, 8.0))

    h1(doc, "九、课堂总结与下节课预告")
    h2(doc, "（一）填空式总结")
    body(doc, "1. 两个变量 x、y 的乘积是＿＿＿＿＿＿（非零常数），它们的关系可以写成＿＿＿＿＿＿（k≠0）。")
    body(doc, "2. 反比例函数的三种等价形式是＿＿＿＿＿＿、＿＿＿＿＿＿、＿＿＿＿＿＿。")
    body(doc, "3. 判断一个式子是不是反比例函数，先＿＿＿＿＿＿，再看＿＿＿＿＿＿。")

    h1(doc, "十、课后反思（空白表格，课后填写）")
    table(doc, ["反思维度", "记录"], [
        ("目标达成", ""), ("时间分配", ""), ("卡点与降阶", ""), ("下次改进", ""),
    ], (4.0, 12.0), first_col_bold=True)

    h1(doc, "十一、上课使用建议")
    body(doc, "1. 概念课节奏：实例归纳与「尝试写一般式」是起点，只讲两条共性、不提前给 k≠0。")
    body(doc, "2. 课件节奏：导入一屏竖排三组数，配法与 xy=12 留白，说完再点出。")
    body(doc, "3. 提问节制：设问只留在思维必经的关节处，不串珠式追问。")
    body(doc, "4. 当堂检测：限时 1.5 分钟，只做「求参数」一问，讲评必须点明舍去 m=3 的理由。")

    out_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "out")
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, "lesson_demo.docx")
    doc.save(out)
    print("已生成:", os.path.abspath(out))
    print("大小: %.1f KB" % (os.path.getsize(out) / 1024))


if __name__ == "__main__":
    if "--demo" in sys.argv:
        _demo()
    else:
        print(__doc__)

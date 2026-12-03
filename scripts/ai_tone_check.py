# -*- coding: utf-8 -*-
"""
ai_tone_check —— 检查教案 docx / 课件 pptx 里的 AI 话术与模板腔

用法：
    python ai_tone_check.py 教案.docx
    python ai_tone_check.py 课件.pptx
    python ai_tone_check.py out/*.docx out/*.pptx

退出码：
    0 没有问题
    1 有命中词（需要改写）
    2 文件读不了

分级：
    L1  教学 AI 套话，必须清
    L2  模板腔 / 空转表达，出现即改写
    L3  可疑标点与格式
"""

from __future__ import annotations

import os
import re
import sys

# ---- L1：必须清除 ----
L1 = [
    "让学生", "请学生", "引导学生", "启发学生", "鼓励学生",
    "学生回答：", "学生活动：", "学生发现：", "学生齐答", "学生汇报", "学生讨论",
    "小组讨论", "合作探究", "自主探究", "探究新知", "新知探究", "合作学习",
    "师生互动", "生生互动",
]

# ---- L2：模板腔 ----
L2 = [
    "让我们一起", "同学们", "通过本节课的学习", "本节课我们", "通过今天的学习",
    "培养了", "落实了", "核心素养", "深度学习", "旨在", "致力于",
    "为今后", "奠定基础", "打下基础", "综上所述", "值得注意的是", "需要指出的是",
    "不难发现", "显而易见", "层层递进", "环环相扣", "由浅入深", "循序渐进地",
    "精彩纷呈", "生动有趣", "丰富多彩", "极大地",
    "不仅", "一方面", "另一方面",
    "赋能", "助力", "抓手", "闭环", "多维度", "维度化", "生态",
    "不做也可以", "选做", "必做", "有兴趣的同学", "有余力的同学",
]

# ---- L3：标点格式 ----
L3 = ["——", "……"]


def _scan_text(text: str) -> list[tuple[str, str]]:
    hits = []
    for w in L1:
        if w in text:
            hits.append(("L1", w))
    for w in L2:
        if w in text:
            hits.append(("L2", w))
    for w in L3:
        if w in text:
            hits.append(("L3", w))
    # ①②③ 滥用
    circled = re.findall(r"[①②③④⑤⑥⑦⑧⑨⑩]", text)
    if len(circled) > 5:
        hits.append(("L3", "带圈编号 %d 个（超过 5 个）" % len(circled)))
    return hits


def check_pptx(path: str) -> int:
    from pptx import Presentation

    prs = Presentation(path)
    total = 0
    print("\n[PPTX] %s  (%d 页)" % (os.path.basename(path), len(prs.slides._sldIdLst)))
    for i, slide in enumerate(prs.slides, 1):
        texts = []
        for sh in slide.shapes:
            if sh.has_text_frame and sh.text_frame.text.strip():
                texts.append(sh.text_frame.text)
        joined = "\n".join(texts)
        hits = _scan_text(joined)
        for level, word in hits:
            print("  第 %-2d 页  [%s] %s" % (i, level, word))
            total += 1
    return total


def check_docx(path: str) -> int:
    from docx import Document

    d = Document(path)
    blocks = []
    for p in d.paragraphs:
        if p.text.strip():
            blocks.append(("段落", p.text))
    for ti, tb in enumerate(d.tables, 1):
        for row in tb.rows:
            for cell in row.cells:
                if cell.text.strip():
                    blocks.append(("表%d" % ti, cell.text))

    total = 0
    print("\n[DOCX] %s  (%d 个文本块)" % (os.path.basename(path), len(blocks)))
    for where, text in blocks:
        for level, word in _scan_text(text):
            snippet = text.strip().replace("\n", " ")[:48]
            print("  %-6s [%s] %-10s … %s" % (where, level, word, snippet))
            total += 1
    return total


def main(argv: list[str]) -> int:
    paths = [a for a in argv if not a.startswith("-")]
    if not paths:
        print(__doc__)
        return 2

    grand = 0
    failed = []
    for p in paths:
        if not os.path.exists(p):
            print("找不到文件:", p)
            failed.append(p)
            continue
        ext = p.lower().rsplit(".", 1)[-1]
        try:
            if ext == "pptx":
                grand += check_pptx(p)
            elif ext == "docx":
                grand += check_docx(p)
            else:
                print("跳过（只支持 .docx / .pptx）:", p)
        except Exception as e:
            print("读取失败 %s: %s" % (p, e))
            failed.append(p)

    print("\n" + "=" * 46)
    if grand == 0 and not failed:
        print("✅ 未发现 AI 话术，可以交付")
        return 0
    print("⚠️  命中 %d 处，请按 L1 → L2 → L3 顺序改写" % grand)
    if failed:
        print("   无法读取: %d 个文件" % len(failed))
    return 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

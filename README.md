# cn-teaching-material-skill

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Python](https://img.shields.io/badge/python-3.9%2B-blue.svg)]()
[![Format](https://img.shields.io/badge/output-.docx%20%2B%20.pptx-success.svg)]()

**把一节教材内容，变成教师明天可以直接拿去上课的教案 Word + 讲课课件 PPT。**

An agent skill + Python toolkit that turns a textbook chapter into a
classroom-ready Chinese lesson plan (`.docx`) and a styled slide deck
(`.pptx`) — with click-to-reveal answers and an AI-tone checker.

---

## 它解决什么问题

一线教师备一节课，通常要做三件事：

1. 写教案 —— 但要写到「第 3 分钟教师说什么、学生做什么、怎么判断达标」这个粒度
2. 做课件 —— 要和教案环节对齐，答案不能提前露出来
3. 保证语言是自己的 —— 不能一眼看出是 AI 写的

这三件事都琐碎，但都有固定结构。本项目把它们沉淀成规范 + 可执行代码：

| 交付物 | 规格 |
| :--- | :--- |
| 教案 `.docx` | A4，11 个部分，五列教学过程表，约 20 页 |
| 课件 `.pptx` | 16:9 彩色，统一版式，答案单击才出现 |
| 质检 | AI 话术扫描器，L1/L2/L3 三级，必须 0 命中才交付 |

## 演示

```bash
pip install -r scripts/requirements.txt

python scripts/lesson_docx.py --demo      # → out/lesson_demo.docx
python scripts/slides_builder.py --demo   # → out/slides_demo.pptx
python scripts/ai_tone_check.py out/lesson_demo.docx out/slides_demo.pptx
```

输出：

```
已生成: out/lesson_demo.docx    (40.1 KB)
已生成: out/slides_demo.pptx    (39.3 KB, 6 页)

[DOCX] lesson_demo.docx  (94 个文本块)
[PPTX] slides_demo.pptx  (6 页)
✅ 未发现 AI 话术，可以交付
```

---

## 教案结构（11 个部分）

| # | 部分 | 关键要求 |
| :-: | :--- | :--- |
| — | 封面 | 标题 19pt 居中 + 基本信息表 |
| 一 | 教材分析 | 本节位置、前后衔接、本课时知识点清单 |
| 二 | 学情分析 | 3~5 条**具体**前概念与错因 |
| 三 | 教学目标 | 三条，每条带**可量化**达标标准 |
| 四 | 教学重难点 | 难点要说明「难在哪一步」 |
| 五 | 教学方法与准备 | 方法 + 教具 |
| 六 | 教学过程 | **五列表格**（核心）|
| 附 | 支架预设表 | 四列：卡点 / 卡在哪 / 一层降阶 / 二层降阶 |
| 七 | 教学图表与参考答案 | 表格化素材 |
| 八 | 板书设计 | 主板 / 副板分区 |
| 九 | 填空式总结 + 下节预告 | 学生记笔记用 |
| 十 | 课后反思 | 空白表格，课后手填 |
| 十一 | 上课使用建议 | 5~7 条 |

### 五列教学过程表

| 教学环节（用时） | 教师活动 | 学生活动 | 评价（达标标准） | 设计意图 |
| :--- | :--- | :--- | :--- | :--- |
| 环境名<br>（N 分钟）<br>〔课〕〔板〕 | 教师说什么、做什么、演示什么 | 具体行为 | 量化到「几题对几题」 | 为什么这样设计、删了什么 |

- 用时总和 = 课时长度（40 / 45 分钟）
- 〔课〕= 归课件，〔板〕= 归板书
- 「设计意图」写取舍理由，不写「培养能力」

---

## 课件版式

| 要素 | 规格 |
| :--- | :--- |
| 画布 | 16:9（13.333 × 7.5 in）|
| 底色 | 白 |
| 主色 | 深蓝 `#1F4E79` |
| 强调 | 橙 `#C55A11` |
| 易错 | 红 `#C00000` |
| 左侧竖条 | 0.28" 通高 |
| 标题 | 30pt 加粗 + 1.15" 橙色短线 |
| 正文 | 18~20pt，行距 1.3 |

**页面标题用教师会直接说出口的话**，不用「情境导入 / 探究新知 / 巩固练习」：

| ❌ | ✅ |
| :--- | :--- |
| 情境导入 | 先看一个走路的问题 |
| 探究新知 | 三个例子的共同点 |
| 新知讲解 | 反比例函数的定义 |
| 巩固练习 | 判断练习 |
| 课堂小结 | 三句话记住 |

### 答案单击才出现

括号与答案用**完全相同**的 `left/top/width/height`，都设水平居中 + 垂直居中，
物理位置重合，答案必然落在括号正中：

```python
d = Deck()
s = d.page("判断练习")
ids = d.choice(s, 0, "1.  y = 3 / x", "是", "k = 3")   # (题目, 答案, 解析)
d.reveal(s, ids)                                        # 点一下才出现
```

演示里做到了「一题一点击」——四道题分四次点击，而不是一次全露。

---

## AI 话术检查

```bash
python scripts/ai_tone_check.py 教案.docx 课件.pptx
```

| 级别 | 内容 | 处理 |
| :--- | :--- | :--- |
| **L1** | 让学生 / 请学生 / 引导学生 / 学生活动：/ 小组讨论 … | 必清 |
| **L2** | 通过本节课的学习 / 培养学生 / 核心素养 / 层层递进 / 不做也可以 … | 出现即改写 |
| **L3** | 破折号 ——、省略号 ……、超过 5 个的 ①②③ | 改标点 |

改写不是删词，是把「谁做什么」写成具体动作：

| ❌ | ✅ |
| :--- | :--- |
| 让学生看到「一个变大一个变小」 | 看「一个变大一个变小」 |
| 请学生逐行口述 | 逐行口述 |

> 注意：`学生活动`（教案表格列名）是标准结构，不算话术；只有带冒号的
> `学生活动：` 才判定为 AI 腔。检查器已经做了这个区分。

---

## 目录结构

```
cn-teaching-material-skill/
├── SKILL.md                    # Agent skill 定义（何时用、怎么做）
├── README.md
├── LICENSE
├── scripts/
│   ├── lesson_docx.py          # 教案排版库
│   ├── slides_builder.py       # 课件版式库
│   ├── pptx_click_animation.py # 单击动画（来自 pptx-click-animation）
│   ├── ai_tone_check.py        # AI 话术扫描
│   └── requirements.txt
└── out/                        # 示例输出（git 忽略）
```

## 作为 Agent Skill 使用

把整个目录放进你的 agent skills 目录（如 `~/.hermes/skills/` 或
`.claude/skills/`），agent 会在识别到「写教案 / 做课件 / 备课」类请求时自动加载
`SKILL.md`，按其中的规范与脚本工作。

## 依赖

```
python-docx>=1.1.0
python-pptx>=0.6.23
Pillow>=9.0.0
lxml>=4.9.0
```

## 已知限制

- 教案结构按中国 K-12 教学常规设计，学科通用，但**数学/理科的例题排版**适配最好
- 课件只做 16:9；4:3 需要改 `SLIDE_W/SLIDE_H`
- 不包含教材内容本身，需要使用者提供原文（教材、OCR 文本或教师口述）
- AI 话术词表是启发式的，不是分类模型；边界情况需人工判断

## License

MIT

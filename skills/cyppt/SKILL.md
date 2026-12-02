---
name: cyppt
description: >-
  做精致、可在 PowerPoint 里继续编辑的 .pptx 演示文稿的总入口。凡是用户要做 PPT / 幻灯片 / 演示文稿 /
  汇报 / 述职 / 年终总结 / 工作报告 / 路演 / 方案宣讲 / 课件，或者要把 Word、Markdown、文章、数据整理成
  PPT，或者要"照着这份 PPT 的风格做一份新的"、"把去年的 PPT 改成今年的"，都用这个 skill，哪怕用户没提
  PPT 三个字（例如"帮我把这份述职报告做成能讲的东西"）。有参照 PPT 时沿用它的版式与配色；没有参照时
  用 guizang-ppt-skill 选一套风格起步。导图/图表遵循 diagram-design，排版遵循 impeccable，全部用原生
  形状生成。Use for any request to create or restyle a PowerPoint deck, slides or presentation.
---

# cyppt

把一份内容（Word / Markdown / 文本 / 旧 PPT）做成一份**精致、原生、可编辑**的 .pptx。

- 有参照 PPT：沿用它的版式和配色，内容和排版按新材料的框架重新组织。
- 没有参照：从 guizang-ppt-skill 的风格体系里选一套，转成 PPTX 主题。
- 图示（导图、流程、时间线、架构、图表）遵循 diagram-design 的规则，用原生形状画，不贴图片。
- 排版（层级、留白、网格、字号、密度）遵循 impeccable 的原则。
- 产物始终是 .pptx。所有文字、形状、表格、图表都能在 PowerPoint 里直接改。

`<skill_dir>` 指本文件所在目录。脚本都在 `<skill_dir>/scripts/`，参考文档在 `<skill_dir>/references/`。

## 0. 环境（每个会话一次）

```bash
python <skill_dir>/scripts/doctor.py
```

- 打印 `READY`：记下它给出的 Python 路径，以及三个伴生 skill（guizang-ppt-skill、diagram-design、impeccable）的目录，后面要读它们的文件。
- 打印 `NOT READY`：运行 `python <skill_dir>/scripts/setup.py`，装完再跑一次 doctor。setup 会装 Python 包，再用 `npx skills add` 补齐伴生 skill。缺渲染器（PowerPoint 或 LibreOffice）时，它会给出安装命令，这一步需要用户自己动手确认。
- 机器上有多个 Python 时，后面所有脚本都用 doctor 报出的那个解释器跑。

## 1. 收材料，定路线

1. 在用户的工作目录下建一个工作文件夹（例如 `<deck名>_build/`）。原始文件只读不改，需要拆的先复制进来。
2. 把内容源转成 Markdown 通读一遍：`python <skill_dir>/scripts/read_source.py 源文件 > build/source.md`。Word 里的 一、/（一）/1. 层级和表格会按原顺序保留。
3. 定路线：
   - 用户给了 .pptx，并且说要沿用它的样式（"按这个风格""照去年的做"），走**路线 A**，读 `references/route-reference.md`。
   - 没有参照，走**路线 B**，读 `references/route-fresh.md`。
   - 参照 PPT 同时也是内容源（例如"把去年的改成今年的"）时，仍然走路线 A，内容以新材料为准。
4. 只问推断不出来的事，一轮问完。常见的有：受众和场合、页数或时长、封面署名和日期、品牌色或 logo、哪些数据不能公开。用户说"直接做"就按合理默认值往下走，在交付说明里写明你做了哪些假设。

## 2. 页面规划

先规划，再动手画。

- **结构跟着内容源走**。章节就是 deck 的章节；每一节拆成若干页，**一页只讲一个结论**。
- 每页写出：结论句（放在标题下面的那一句话）、用什么视觉形式（查 `references/diagrams.md` 的选型表）、用到哪些数据。
- 写成一张规划表，保存为 `build/plan.md`。用户在场就给他过目一次；用户说直接做就继续。
- 一页装不下就拆成两页，不要缩字号硬塞。正文不小于 12pt，表格不小于 11pt。
- 篇幅参考：现场讲的 deck 每页 1.5–2 分钟；需要发出去自己看的 deck，可以多放一些字。

## 3. 视觉系统

按路线读对应文档，产出三样东西：

1. 一个主题字典，传给 `set_theme()`，键见 `references/lib.md`。
2. 内容页的页面框架（`chrome` 函数）：标题、logo、分隔线、页码放在哪、长什么样。
3. 要复用的模板页清单（封面、目录、章节页、结尾页）。路线 B 没有模板页，这几页自己画。

## 4. 搭建

- 复制 `<skill_dir>/assets/build_template.py` 到工作文件夹，改成 `build.py`。它已经接好了 `pptlib`（绘图）和 `deck`（页序、复制页、页面框架、组件），API 见 `references/lib.md`。
- **画图示之前**，读 `references/diagrams.md`，再按它的指引读 diagram-design 的规则和对应图形类型的文档。
- **排版之前**，读 `references/layout.md`，再按它的指引读 impeccable 的几份原则文档。
- 每张内容页的演讲者备注里放对应的原文段落，方便讲的人对照，内容也不会因为排版删减而丢失。
- 用文件写入工具来写 build.py，不要用 shell heredoc：heredoc 会把字符串里的 `\n` 变成真换行，导致语法错误。

## 5. 质检循环（不可省略）

每改一轮都要跑：

```bash
python <skill_dir>/scripts/check.py out.pptx --forbid "旧年份,旧名称" --fonts "微软雅黑,Arial" --require-notes 3-20
python <skill_dir>/scripts/render.py out.pptx build/png --sheet
```

- `check.py` 是粗筛，会报出超出页面、可能溢出、单字孤行、残留旧文字、多余字体、缺备注。OVERFLOW 和 ORPHAN 是估算出来的，要在渲染图里确认。
- `render.py` 有 PowerPoint 时用 PowerPoint 渲染，否则用 LibreOffice。LibreOffice 的中文断行和 PowerPoint 不完全一样，临界处要留余量。
- **每一张 PNG 都要亲眼看**，先看 sheet.png 的整体节奏，再逐页放大看。对照 `references/layout.md` 末尾的清单，找文字溢出、单字孤行、重叠、对不齐、空洞、配色越界。
- 一次看完再统一修，修完重新渲染。直到一轮看下来没有需要改的地方才算完成。
- 如果装了 Anthropic 的 pptx skill（doctor 里显示 `pptx ok`），再跑一次它的 `scripts/office/validate.py out.pptx`。路线 A 加 `--original 参照.pptx`。

## 6. 交付

- 把 .pptx 放到用户的工作目录，文件名用中文标题。build 文件夹留着，方便以后改。
- 交付说明里写清楚：
  - 页数和章节结构；
  - 沿用了参照的哪些部分，或者选了哪套风格；
  - **内容源本身的问题**：比例或合计算不对的数字、已经过期的时间点（以今天的日期为准）、前后不一致的说法。照原文保留，逐条指出来让用户核实，不要自己悄悄改掉；
  - 你做过的假设，以及还需要用户补的东西（署名、logo、待定数据）。

## 踩过的坑

- python-pptx 写中文时要同时设置 `latin`、`ea`、`cs` 三种字体（`pptlib.fill_text` 已经处理），否则中文会退回主题字体。
- 新建的自选图形带着 `<p:style>`，会套上主题的描边和阴影。`pptlib.box` 已经删掉它；自己用 `add_shape` 时记得调用 `clear_style`。
- 原生图表的文字默认是 Calibri，要用 `style_chart` 或 `bar_chart` 写入中文字体。
- 复制含图表的页时，图表必须深拷贝（`Deck.duplicate` 已处理）。两页共用一个图表部件时，PowerPoint 会直接拒绝打开，validate 也查不出来。
- 删页要同时删关系（`Deck.order` 已处理），只从 sldIdLst 里移除会留下孤儿页。
- 模板里组合内的文字框加宽时，组合的 `chOff/chExt` 也要跟着改（见 `deck.widen_in_group`），否则文字会被压回原来的宽度。
- 用 PowerPoint COM 渲染时只关自己打开的那份文件，不要退出用户正在用的 PowerPoint。`render_powerpoint.ps1` 已经这样处理。
- 参照 PPT 和用户的源文件可能含有个人信息或内部数据。只在本地用，不要上传到任何外部服务。

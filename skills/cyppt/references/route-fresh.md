# 路线 B：没有参照，从 guizang-ppt-skill 选风格

guizang-ppt-skill 本身生成的是 HTML 网页幻灯片。cyppt 只借用它的**风格体系**：两大视觉家族、9 套调好的配色、版式清单和设计原则，再用 pptlib 画成原生 .pptx。不要把它的 HTML/CSS 复制进来，也不要把它的文件复制进本仓库，它是 AGPL 协议。运行时从 doctor 报出的 guizang 目录里读取即可。

## 1. 读 guizang

在 guizang 目录（下文记作 `<gz>`）里读这几处：

- `SKILL.md` 的 "这个 Skill 做什么"（两种风格的定位）和 "核心设计原则"。
- `references/themes-swiss.md` 和 `references/themes.md`：9 套主题，以及各自的适用场景表。
- `references/layouts-swiss.md` 的 "设计语言基线"、"P0 对齐法则"、"选版式索引"、"选版式 P0 原则"；杂志风读 `references/layouts.md` 的各个 Layout 小节。
- 需求澄清可以参考 `SKILL.md` Step 1 的 7 个问题，但只问推断不出来的。

## 2. 选家族和主题

| 场合 | 家族 | 起步主题 |
|---|---|---|
| 工作汇报、述职、经营分析、方案、方法论、数据多 | Style B 瑞士国际主义 | `ikb`（克莱因蓝）。品牌偏暖或偏活力时选 `safety-orange` 或 `lemon` |
| 演讲、观点分享、行业观察、人文、品牌故事 | Style A 电子杂志 | `ink-classic`；科技选 `indigo-porcelain`，可持续选 `forest-ink` |

用户给了品牌色或 logo 主色时，**不要直接用那个色值**。让 guizang 把它收进调好的明度和彩度区间：

```bash
python <skill_dir>/scripts/guizang_theme.py <gz> --brand "#1F6FB2" --family swiss > build/theme.json
```

没有品牌色时选一套预设：

```bash
python <skill_dir>/scripts/guizang_theme.py <gz> --list
python <skill_dir>/scripts/guizang_theme.py <gz> ikb > build/theme.json
```

build.py 里用 `set_theme(json.load(open("build/theme.json", encoding="utf-8")))` 加载。告诉用户选的是哪一套，例如"用了瑞士风 · 克莱因蓝"。

字体只用 Office 自带的字体，因为 .pptx 是在放映那台电脑上用它装的字体渲染的：瑞士风用微软雅黑配 Arial，杂志风的标题用华文中宋、正文用微软雅黑、数字用 Georgia。用户公司有规定字体时以规定为准。

## 3. 把风格规则翻译成 PPT

**瑞士国际主义（Style B）**
- 网格就是一切：12 栏，左右边距 0.6"，栏间距 0.2"。所有块的左边缘都落在栏线上，同一行的块顶端对齐。
- 只有一个高亮色（accent），其余全部是灰阶。`accent2` 已经映射成中性灰，不要再引入第二个彩色。
- 全部直角：`kind="rect"`，不要圆角，不要阴影（`card(..., shadow=False, r=0)` 或者直接用 `box`），不要渐变。
- 字号反差拉大：KPI 数字 54–96pt，标题 26–32pt，正文 12–14pt。用发丝线（0.5–0.75pt，`line` 色）分区，不靠底色块分区。
- 页面框架：左上大标题，底部一条发丝线，左下写 deck 名（muted 色，10–11pt），右下写页码 `03 / 18`。标题上方不加章节小标签（kicker/eyebrow），这是 impeccable 明令禁止的写法；读者在哪一章，由章节页和页脚交代。

**电子杂志（Style A）**
- 留白比瑞士风更多，单页信息更少。标题用衬线体，内容按叙事节奏排。
- 用细线、字号反差和衬线标题建立层次；金句用大号衬线引语。标题上方同样不加小标签。
- 底色用主题的 paper（暖米白），卡片用 surface 色，不加阴影。圆角要么不用，要么不超过 0.04"。
- 一套 deck 里最多两三页用 accent 满底色（章节页、结尾页），其他页保持浅底。

## 4. 页型对照

guizang 的版式名对应到 cyppt 里的画法：

| guizang 版式 | 在 PPT 里的画法 |
|---|---|
| Cover / Hero Cover | 满版 paper 底；大标题在左下三分之一处；一条 accent 粗短线或色块作为锚点；副标题和日期用 muted 色 |
| Act Divider 章节幕封 | 巨大的章节号（120pt 以上，accent 或 ink 色）加章节名，其余留白 |
| Statement 极简陈述 | 一句话 32–40pt 居左，下面一行出处或注释 |
| KPI Tower / Big Numbers | 3–4 个 `stat()` 横排，数字下方配说明；高低差用不等高的柱体表达 |
| H-Bar Chart | `bar_chart(..., horizontal=True)`，只给主角那一项用 accent，其余用灰 |
| Duo Compare 双轨对照 | 左右两栏，中间一条竖线；左边是灰色的"旧"，右边是 accent 的"新" |
| Vertical / Horizontal Timeline | 一条细线贯穿，节点是小圆点或方块；已完成的实心，计划中的用虚线或空心 |
| Loop Diagram 闭环 | 4–6 个节点围成环，用直角连线连接（见 diagrams.md），中心写闭环的名字 |
| Three / Four Cards | 等宽的列卡片，前提是这几项内容确实同级，否则改成主次布局 |
| Closing Manifesto | 结论或口号 36pt 以上，加联系人或日期 |

封面、章节页、结尾页在路线 B 里没有模板可以复用，用同一个 Deck 自己画：调用 `d.prs.slides.add_slide(d.layout())` 得到空白页，再按上面的规则画；只有内容页才用 `d.new()` 加页面框架。

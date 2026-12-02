# cyppt

做 PPT 的 Agent Skill：把 Word、Markdown 或旧 PPT 做成**精致、原生、可编辑**的 .pptx。

- **有参照 PPT**：沿用参照的封面、目录、章节页、页面框架和配色，内容和排版按新材料重新组织。
- **没有参照**：从 [guizang-ppt-skill](https://github.com/op7418/guizang-ppt-skill) 的瑞士风或杂志风里挑一套配色和版式，转成 PPTX 主题。
- **导图和图表**遵循 [diagram-design](https://github.com/cathrynlavery/diagram-design) 的规则：直角连线、焦点克制、不超过 9 个节点。
- **排版**遵循 [impeccable](https://github.com/pbakaus/impeccable) 的原则：层级、分组、留白、字号阶梯。
- 所有内容都是原生形状、表格和图表，在 PowerPoint 里能直接改。每一轮都会渲染成图片逐页检查，直到没有溢出、孤行和错位。

适用于 Kimi Code、Codex、Claude Code、Cursor 等支持 [Agent Skills](https://agentskills.io) 的 agent。

## 安装

需要先装好 Python 3.9+、Node.js 18+，以及 Microsoft PowerPoint 或 LibreOffice（用来渲染检查）。

**方式一：克隆后一键安装（推荐）**

```powershell
git clone https://github.com/yuzisama224/cyppt
cd cyppt
.\setup.ps1          # macOS / Linux: sh setup.sh
```

脚本会自动找到本机装了哪些 agent，然后：
1. 把 cyppt 和依赖的 skill（guizang-ppt-skill、diagram-design、impeccable、Anthropic 的 pptx）装到这些 agent 的全局 skills 目录；
2. 安装 Python 包（python-pptx、lxml、Pillow、python-docx、PyMuPDF）；
3. 运行环境自检。

只想装给某个 agent：`.\setup.ps1 --agents kimi-code-cli`。可用的名字见 [skills CLI 的 agent 列表](https://github.com/vercel-labs/skills/blob/main/docs/agents.md)。

**方式二：让 agent 自己装**

把这段话发给你的 agent：

> 帮我安装 cyppt：执行 `npx skills add yuzisama224/cyppt -g -y`，然后运行装好的 `cyppt/scripts/setup.py`，最后告诉我 doctor 的检查结果。

**方式三：只装 skill，第一次用时再补环境**

```bash
npx skills add yuzisama224/cyppt -g
```

第一次触发时，cyppt 会先运行 `doctor.py` 自检；缺什么，它会自己运行 `setup.py` 补上。

## 使用

直接说需求就会触发，不需要提 skill 的名字：

```text
这是去年的述职 PPT 和今年的述职报告 Word，照去年的风格做一份今年的。
把这篇 Markdown 做成 10 页左右的汇报 PPT，配色用我们的品牌色 #1F6FB2。
帮我把这份年度经营分析做成能讲的幻灯片。
```

也可以手动调用：Kimi Code 里输入 `/skill:cyppt`，Claude Code 里输入 `/cyppt`，Codex 里输入 `$cyppt`。

## 工作流程

1. **环境自检**：`doctor.py`，缺什么由 `setup.py` 补。
2. **读材料，定路线**：`read_source.py` 把 Word、PPT 转成 Markdown；有参照走路线 A，没有走路线 B。
3. **页面规划**：沿用原文的章节框架，一页一个结论，并为每页选好视觉形式。
4. **视觉系统**：
   - 路线 A：`inspect_ref.py` 拆出参照的配色、字体、页面框架和图片素材，复用它的模板页。
   - 路线 B：`guizang_theme.py` 把 guizang 的主题或品牌色转成 PPTX 主题。
5. **搭建**：用 `pptlib.py`（绘图）和 `deck.py`（页序、复制页、页面框架、组件）写 build.py。
6. **质检循环**：
   - `check.py` 粗筛溢出、孤行、残留旧文字、字体、备注；
   - `render.py` 用 PowerPoint 或 LibreOffice 把每页渲染成图片，逐页看过再修，直到干净。
7. **交付**：交付说明里写清页面结构、做过的假设，以及原文里算不对的数字和已经过期的日期。

## 目录

```
skills/cyppt/
├── SKILL.md                 主流程
├── references/
│   ├── route-reference.md   路线 A：有参照
│   ├── route-fresh.md       路线 B：guizang 风格
│   ├── diagrams.md          diagram-design 规则怎么用 PPT 原生形状实现
│   ├── layout.md            impeccable 原则怎么用在幻灯片上，加交付前检查清单
│   └── lib.md               pptlib / deck API
├── scripts/                 doctor / setup / read_source / inspect_ref / guizang_theme /
│                            pptlib / deck / check / render
└── assets/build_template.py
```

## 说明

- 渲染：Windows 上装了 PowerPoint 时用 PowerPoint 渲染，效果和放映时一样；其他情况用 LibreOffice，中文断行可能和 PowerPoint 略有出入。
- 图标用的是 Windows 自带的 Segoe Fluent Icons 字体。在 macOS 或 Linux 上没有这个字体时，图标会画成圆点；也可以用 `CYPPT_ICON_FONT` 指定别的图标字体。
- 依赖的几个 skill 都由各自的仓库安装，本仓库不包含它们的文件。guizang-ppt-skill 是 AGPL-3.0 协议。

## License

MIT

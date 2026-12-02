# 图示：diagram-design 的规则，用 PPT 原生形状来画

diagram-design 产出的是 HTML/SVG，cyppt 只借它的**选型方法和绘图规则**，在 PPT 里用 pptlib 的原生形状实现。这样用户以后能在 PowerPoint 里直接改字、改数字、挪位置。只有 PowerPoint 确实画不出来的图（例如桑基图）才导出 PNG 插进来，而且要在交付说明里说明。

## 先读 diagram-design（目录见 doctor 输出，下文记作 `<dd>`）

- `<dd>/SKILL.md` 的 §1 Philosophy、§2 When to Use、§3 Selection、§4 Universal Anti-patterns、§6 Mandatory connector rules。
- 选定图形类型后，再读 `<dd>/references/type-<类型>.md`，学它的布局语法：节点怎么排、主次怎么分、标签放在哪。
- 跳过它的 §0 风格引导（首次配置样式）和 HTML 输出部分。配色以 deck 的主题为准。

## 角色映射

| diagram-design 角色 | pptlib 主题键 | 用法 |
|---|---|---|
| ink | `ink` | 节点名称、主线条 |
| muted / soft | `muted` | 次要文字、默认连线 |
| rule | `line` | 卡片描边、分隔线 |
| paper-2 | `surface` | 容器底色 |
| accent（每张图 1–2 处） | `accent`、`accent_tint` | 焦点节点、主路径 |
| link / 第二色 | `accent2` | 第二条线索，例如另一条业务线 |

## 选型：内容长什么样，就用什么图

| 内容 | 图形 | 要点 |
|---|---|---|
| 组织、分工、两三条主线 | tree / org chart | 根在左或上，直角折线分叉，每支下面挂若干 chip |
| 先后步骤、流程 | steps / process | 编号块加 chevron，或者用带箭头的直角连线；不超过 6 步 |
| 里程碑、进度 | timeline | 已完成的实线实心，计划中的虚线空心，"今天"用 accent 标出 |
| 多条并行的进度 | swimlane | 每条泳道一行，左侧写泳道名 |
| 系统分层、架构 | layer stack | 从上到下由近及远，焦点层用 accent |
| 信用或资金的传导链路 | data flow | 左进右出，中间是阶段节点，终点给出一个结果数字 |
| 原因分析 | fishbone 或 2×2 卡片 | 问题多于 4 个时先分组 |
| 两个维度的优先级 | quadrant | 坐标轴用 muted 色，只高亮一个象限 |
| 关键指标 | stat 数字墙 | 3–6 个，一个主数字放大 |
| 各类别的数值比较 | `bar_chart` | 数值直接标在柱上，隐藏数值轴 |
| 精确数字、同比 | `table` | 增长用 `[[红]]`，下降用 `((绿))`，右对齐 |
| 趋势 | 原生折线图 | python-pptx 的 `XL_CHART_TYPE.LINE`，然后调用 `style_chart` |

能用一张三列表格说清楚的，就用表格，不画图。

## 必须遵守的绘图规则

1. **只用直角连线**。两个节点不在同一条水平线或竖线上时，用 `poly(s, [(x1,y1),(xm,y1),(xm,y2),(x2,y2)], tail="triangle")` 画折线；完全对齐时才用 `line`。不画斜线。
2. **连线先画，节点后画**。PPT 的叠放顺序就是创建顺序，这样连线会被节点盖住，不会穿过节点。
3. **连线不重叠**。平行的连线至少错开 0.12"；同一条边上有多根连线时，分别从这条边的 1/(N+1)、2/(N+1)… 处引出。
4. **连线标签**放在一个不透明的小 chip 上，和线保持一点距离，不要压在线上。
5. **焦点只给 1–2 处**。accent 实心填充只给真正的主角，其余节点用白底配 `line` 描边，或者用 `surface` 底。
6. **虚线表示"计划、可选、未完成"**：`dash="dash"`。
7. **节点不超过 9 个**。超过就拆成总览图加明细图两页。
8. **不要贴边色条**：卡片一侧的细彩色竖条是 AI 味很重的装饰。要区分类别，用编号块、圆点或标题颜色。
9. **阴影只用一层轻阴影**：`card()` 默认的就是，透明度不超过 10%。瑞士风完全不用阴影。
10. **同类节点等高等宽，间距相等**。坐标先算好再画，不要凭感觉摆。

## 写法示例

```python
# 根节点分出两条线（tree）
poly(s, [(2.55, 3.4), (2.78, 3.4), (2.78, 2.9), (3.05, 2.9)], T["accent"], 1.5, tail="triangle")
poly(s, [(2.55, 3.7), (2.78, 3.7), (2.78, 4.85), (3.05, 4.85)], T["accent2"], 1.5, tail="triangle")
box(s, 0.6, 2.95, 1.95, 1.2, fill=T["accent"], kind="round", radius=0.08,
    paras=[{"t": "部门", "size": 19, "bold": True}, {"t": "两条主线", "size": 12}], color=T["accent_on"])

# 里程碑：已完成实心，计划中虚线空心
line(s, 1.0, 3.0, 12.0, 3.0, T["line"], 1.5)
for k, (label, done) in enumerate(milestones):
    x = 1.2 + k * 2.6
    box(s, x - 0.09, 2.91, 0.18, 0.18, kind="oval", fill=T["accent"] if done else "FFFFFF",
        line=T["accent"], dash=None if done else "dash")
    text(s, x - 1.1, 3.2, 2.2, 0.6, [label], size=12, align="c")
```

# pptlib / deck 速查

单位都是英寸，颜色是不带 `#` 的 6 位十六进制。`T` 是当前主题字典，例如 `T["accent"]`。

## 主题键（`set_theme({...})`，没给的键用默认值，写错键名会直接报错）

| 键 | 含义 |
|---|---|
| `paper` | 页面底色 |
| `ink` / `body` / `muted` | 标题色、正文色、辅助文字和默认连线色 |
| `line` / `surface` | 描边和分隔线色、安静的底色块 |
| `accent` / `accent_ink` / `accent_on` / `accent_tint` | 主色、主色做小字时的颜色、主色色块上的文字色、主色的浅底 |
| `accent2` / `accent2_ink` / `accent2_tint` | 第二色（同一页里最多用来做一件事） |
| `up` / `down` | 涨、跌的颜色（默认红涨绿跌） |
| `font` / `font_head` / `font_num` | 正文字体、标题字体、数字和西文字体 |

`mix(c1, c2, t)` 用来调色，例如 `mix(T["accent"], "FFFFFF", 0.88)` 得到主色的浅底。

## 文字

```python
text(s, x, y, w, h, paras, size=14, color=None, bold=False, align="l"|"c"|"r"|"j", anchor="t"|"m"|"b",
     ls=1.2, margin=(l,t,r,b), font=None, wrap=True, space_after=0, autofit=False, name=None)
```

`paras` 可以是：

- 字符串；
- 字符串列表（每个元素一段）；
- 字典列表：`{"t": 文本, "size", "color", "bold", "align", "bullet": "dot"|"arrow"|"square"|"dash", "indent", "busz", "bucolor", "sa", "sb", "ls", "font", "spc"}`；
- 带 `runs` 的字典：`{"runs": [(文本, 字号, 颜色, 粗体), ...]}`，用于一行里混排不同字号或颜色。

行内标记：`**加粗墨色**`、`[[涨色]]`、`((跌色))`、`{{主色}}`、`<<第二色>>`。

## 形状

```python
box(s, x, y, w, h, fill=None, line=None, lw=0.75, kind="rect"|"round"|"oval"|"tri"|"chevron"|"pent"|
    "rarrow"|"darrow"|"hex"|"diamond", radius=None, shadow=False|True|dict, alpha=None, dash=None,
    paras=None, **text_kwargs)       # 有 paras 时文字默认水平、垂直都居中
line(s, x1, y1, x2, y2, color=None, w=1, dash=None, head=None, tail="triangle")
poly(s, [(x,y),...], color=None, w=1, dash=None, tail="triangle")      # 直角折线
icon(s, name, x, y, size, color=None)           # 名称见 pptlib.ICONS；没有图标字体时画成圆点
icon_badge(s, name, x, y, d, bg=None, fg=None)  # 圆形底的图标
set_fill / set_line / set_shadow / set_grad / clear_style   # 修改已有形状
```

## 表格和图表

```python
table(s, x, y, [列宽...], 行高, rows, header_fill=None, band=None, size=13, head_size=13,
      aligns=["l","r",...], cell_color=lambda i, j, v: hex, bold_first_col=True)
bar_chart(s, x, y, w, h, categories, {"系列": [...]}, colors=None, horizontal=False, labels=True,
          number_format="#,##0.00", gap=80, legend=None)
style_chart(chart, size=11)      # 自己用 add_chart 建的图表，用它写入中文字体和颜色
```

## 页面（deck.py）

```python
d = Deck(path=None)                  # 不传路径就新建一份 13.333×7.5 的空白 deck
d.W, d.H                             # 页面尺寸（英寸）
d.by_part()                          # {'/ppt/slides/slideN.xml': slide}，用来定位模板页
d.duplicate(slide)                   # 复制一页追加到末尾，图表会一起深拷贝
d.chrome = my_chrome                 # def my_chrome(slide, title, page): 画标题、logo、页码
s = d.new(title, notes=None, layout=None)   # 新内容页：空白版式 + 页面框架 + 自动页码
d.order([s1, s2, ...])               # 最终页序；没列进来的页会被删除
d.save(path)

walk(shapes) / find(slide, name)     # 遍历形状（包括组合里的）/ 按名字查找
set_para(paragraph, text)            # 换文字但保留格式
clone_para_after(paragraph)          # 复制一段（含格式）
widen_in_group(shape, x, cx, [inner, ..., outer])   # 加宽组合里的文字框

lead(s, msg, tag=None, W=d.W)        # 标题下面的结论句，可以带一个标签
card(s, x, y, w, h, shadow=True)     # 白底、细描边、轻阴影、小圆角
chip(s, x, y, w, h, label)           # 浅底标签
tab(s, x, y, w, h, "01")             # 实心编号块
chevron(s, x, ymid) / arrow(s, x1, y, x2)
stat(s, x, y, w, "400", "亿元+", "累计开立金额", size=40)
```

## 演讲者备注

`d.new(title, notes=...)` 会自动写入备注；其他页用 `set_notes(s, text)`。

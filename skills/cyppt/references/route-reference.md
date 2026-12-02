# 路线 A：有参照 PPT

目标是让新 deck 看起来和参照出自同一套模板：封面、目录、章节页、结尾页直接复用，内容页的页面框架照原样重建，配色和字体沿用参照。**内容页的版式不照搬**，按新材料的结构重新设计，但视觉语言（卡片、色块、编号签、图标的用法）延续参照的。

## 1. 拆解参照

```bash
cp 参照.pptx build/ref.pptx
python <skill_dir>/scripts/inspect_ref.py build/ref.pptx --out build/ref --media
python <skill_dir>/scripts/render.py build/ref.pptx build/ref_png --sheet
```

读 `build/ref.md`，再看 `build/ref_png/sheet.png` 和几张有代表性的单页。要弄清下面这些：

| 要弄清的 | 去哪看 |
|---|---|
| 页面尺寸 | ref.md 第二行。按参照的尺寸来，不要默认 13.333×7.5 |
| 每页是什么角色：封面、目录、章节页、内容页、结尾页 | sheet.png 加上每页的 shape 清单 |
| 内容页的页面框架：logo、标题前的图形、标题框、分隔线、页码签 | ref.md 的 "recurring pictures" 和 "recurring text positions"，再加上单页 shape 清单里的位置、填充色、字号 |
| 主色、辅色、强调色 | "colour frequency"（排除黑、白、灰）和 theme colors。出现次数最多的品牌色是 accent，其次是 accent2 |
| 字体 | "explicit fonts" 里排第一的中文字体就是正文字体 |
| 视觉语言 | 内容页上反复出现的卡片圆角、色块编号、表头底色、表格斑马纹、图标风格 |

## 2. 写主题和页面框架

- 把颜色填进主题字典：`accent` 是主色；`accent_ink` 一般等于主色，主色太浅时取它更深的一档；`accent2` 是辅色；`accent_tint` 和 `accent2_tint` 用 `mix(色, "FFFFFF", 0.88)` 算出来；`ink`、`body`、`muted` 从参照的标题色和正文色里取；`up`、`down` 沿用参照的涨跌色（中文财务口径通常红涨绿跌）。
- 页面框架按 ref.md 里的坐标逐项重建，写成 `chrome(slide, title, page)`：
  - 图片元素（logo、标题前的小图形）直接用参照里的图片数据：`find(slide, "图片 6").image.blob`，或者用 `--media` 导出的文件。
  - 文字元素（标题、页码）用参照里的字号、颜色、粗细和位置，页码格式也照抄（例如 `PAGE: 01`）。
  - 线条和色块用参照的颜色和粗细。
- 拿不准的位置就先渲染一页，和参照的内容页并排对比，差几毫米也要对齐。

## 3. 复用模板页

```python
d = Deck("build/ref.pptx")
P = d.by_part()                        # {'/ppt/slides/slide3.xml': slide}
cover, toc, sec, end = P[".../slide1.xml"], P[".../slide2.xml"], P[".../slide3.xml"], P[".../slide16.xml"]
secs = [sec] + [d.duplicate(sec) for _ in range(n_chapters - 1)]   # 每章一张章节页
```

- 改文字用 `set_para(paragraph, "新文字")`，它会保留原有格式。不要直接改 `text_frame.text`，那样会丢格式。
- 需要多一行时用 `clone_para_after`，比如封面上要同时写部门和日期。
- 新标题比原来长时，加宽文字框，不要缩小字号。文字框在组合里时用 `widen_in_group`。
- 目录项数和参照不一样时，删掉多余的那组形状，或者复制一组；记得改编号。
- 参照里的旧内容页不要留：所有内容页都用 `d.new(...)` 重新画，最后由 `d.order([...])` 统一排序并删掉旧页。

## 4. 排序与清理

```python
d.order([cover, toc, secs[0], *ch1, secs[1], *ch2, ..., end])
d.save("out.pptx")
```

- 从参照里挑出旧年份、旧部门名、旧数字、旧人名，放进 check 的 `--forbid`，确保没有残留。
- 页码：`d.new` 会自动从 1 开始递增。参照的页码只编内容页时，这样正好；如果参照连章节页也编号，就在 chrome 里自己算。
- validate 时加 `--original build/ref.pptx`，参照文件本身已有的 schema 问题就不会算到新 deck 头上。

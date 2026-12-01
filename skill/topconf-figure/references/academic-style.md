# 学术风格：去掉 AI 味，保留版式与设计感

1:1 复刻会把 AI 草图的"AI 味"一起复刻下来。学术风格（`set_style("academic")`）复用同一份构建脚本里的全部测量结果：**布局、内容、小图标都不动**，只把字体、字号层级、配色、线宽、圆角、填充统一到论文图的习惯。目标不是素到死板，而是克制、有层次、好看。

```bash
python3 build.py --style academic --render        # demo 脚本的开关
FIGKIT_STYLE=academic python3 build.py            # 任何构建脚本，不改代码
```
```python
set_style("academic", scheme="mixed", palette="okabe-ito", print_width_in=6.75)   # 写在 new_slide 之前
```
不是 figkit 构建出来的现成 PPT，用同一套规则做后处理：`scripts/restyle.py in.pptx --render`（`ppt-paper-style` skill）。它会解析主题色，去掉主题带来的渐变和阴影，按字符数把字号收敛为最多 4 级；图片原样保留，自定义矢量绘图默认也不改色。

## 依据：顶会 Figure 1 的统计
从图库里抽了 180 张 2023 年以后的框架图 / 流程图 / 架构图（AAAI、ACL、CVPR、ICLR、ICML、NeurIPS 各 30 张），并测了 demo 草图：

| 指标 | 顶会 p10 / 中位数 / p90 | AI 草图 | 1:1 复刻 | 学术风格 |
| --- | --- | --- | --- | --- |
| 近白底（L\*>95, C\*<6） | 34% / 65% / 79% | **20%** | **20%** | 73% |
| 浅色填充面积（C\*≥6, L\*≥80） | 3% / 11% / 38% | **61%** | **61%** | 15% |
| 高饱和像素（C\*≥40） | 0.1% / 1.7% / 7.2% | 5.2% | 5.7% | 1.6% |
| 深色墨迹：线条 + 文字（L\*<35） | 1.4% / 3.6% / 9.5% | 6.6% | 5.5% | 2.6% |

AI 味主要不来自"颜色太艳"（两边填充色的彩度差不多），而是来自**大面积铺色、处处粗描边和粗体、图内大标题**。任何渲染图都可以用 `measure.py style a.png b.png …` 对照这张表。

## AI 味问题清单与处理（按价值排序）

| # | 问题 | 草图里的样子 | 论文图的做法 | 学术风格怎么处理 |
| --- | --- | --- | --- | --- |
| 1 | 大面积铺色 | 三个面板整块浅紫、浅蓝、浅橙 | 白底为主，面板只用细框或极浅的底色 | 覆盖幻灯片 6% 以上的形状视为面板：底色降到 L\*≈97、只保留一点色相，边框用同色系中间调（自动） |
| 2 | 界面字体、拉伸字距 | Roboto / Roboto Condensed，字距被拉到贴合草图 | Times 或 Helvetica/Arial；中文配宋体或黑体 | 按角色统一字体，字距恢复正常；每个 run 同时写 `a:latin`、`a:ea`、`a:cs`（自动） |
| 3 | 字号层级乱、粗体过多 | 标题 27 pt、面板标题 22 pt、正文 15–17 pt，几乎每个标签都加粗 | 印刷后 7–9 pt，只有两级加粗 | 按印刷尺寸分四级：面板标题 9 pt 粗、组件名 8 pt 粗、正文 8 pt、注释 7 pt（`print_width_in` 换算到幻灯片）。构建脚本给每段文字标 `role`；没标的按"加粗即 head，否则 body"处理 |
| 4 | 图内大标题横幅 | 顶部一行 "RouteLite: …" | 标题写在 caption 里 | `role="title"` 不进图，写到 `<输出>.caption.txt`，并裁掉留下的空带（自动） |
| 5 | 渐变 | LM 框从上到下的渐变 | 纯色 | 渐变改成两端颜色的均值，再映射到色板（自动） |
| 6 | 配色不是色盲友好 | 红、绿交通灯配色 | Okabe–Ito、Paul Tol 等色板 | 全图的颜色按色相聚类，每类分配一个色板色系（按使用次数加权，取全局最优）；只出现一次的颜色就近共用色系；保留原色相最多 ±12° 的偏移；明度按原值单调压缩到浅色区，所以进度条和它的轨道仍有对比。之后做色盲模拟（Machado 2009），太近就拉开明度，`save()` 会报告结果（自动） |
| 7 | 粗重、不统一的线和箭头 | 5–6 px 深蓝连线，三种箭头尺寸，处处近黑描边 | 细线、统一箭头 | 印刷线宽：连线 0.9 pt、边框 0.6 pt、坐标轴 0.6 pt、数据线 1.1 pt；箭头统一用原生线端（可编辑）；近黑线改深灰 #404040，面板和图例框用中灰（自动） |
| 8 | 叠纸卡片、波浪底 | 卡片底边波浪，背后还叠一张 | 平整的圆角矩形 | `doc_card` 画成普通圆角框，不画叠纸（自动） |
| 9 | 圆角过大 | 面板 22 px、节点 12–14 px | 小圆角 | 半径 ×0.6，上限为印刷尺寸 2.5 pt（自动） |
| 10 | 表格网格线 | 每个单元格都有黑框，表头灰底 | 三线表（booktabs） | `table()` 只画顶线、表头下线、底线，高亮行保留浅色底（自动） |
| 11 | 面板标题千篇一律 | 黑色粗体居中 | 有的论文给分区标题配色 | 面板标题取所在面板色系的深色调（`accent_titles`，设计感，可关） |
| 12 | 小图标有玻璃质感 | 金币高光、机器人光泽 | — | **保持原样**：图标按草图原样抠出，学术风格不改材质，只在背景变化时把抠图做干净（不留旧底色）。`flat_icon` 仅在显式传 `flat=True` 时启用 |
| 13 | 文字过密、废话多 | — | 短标签、关键词 | 不自动改内容：在提示词阶段约束，或重建时和用户商量删减 |

## 字体方案

| 字体类 | 首选（已安装才用，商业字体不打包） | 回退（仓库 `fonts/` 自带，安装脚本安装） | 再往后 |
| --- | --- | --- | --- |
| serif（英文衬线） | Times New Roman | **Liberation Serif**（OFL，TrueType，字宽与 TNR 完全相同） | TeX Gyre Termes、Tinos、Nimbus Roman |
| sans（英文无衬线） | Arial | **Liberation Sans**（OFL，字宽与 Arial 相同） | Helvetica、TeX Gyre Heros、Arimo |
| serif-cjk（宋体） | SimSun（Windows）、Songti SC / STSong（macOS） | **Noto Serif CJK SC**（思源宋体，OFL，GB2312 子集） | Source Han Serif SC |
| sans-cjk（黑体） | SimHei（Windows）、Heiti SC / STHeiti（macOS） | **Noto Sans CJK SC**（思源黑体，OFL，GB2312 子集） | Source Han Sans SC |

- **搭配**：宋体配英文衬线，黑体配英文无衬线。`scheme="mixed"`（默认）面板标题用黑体 + Arial 系，其余用宋体 + Times 系；`"serif"` 全部衬线；`"sans"` 全部无衬线。微软雅黑、苹方是界面字体，故意不放进链。
- **解析**：生成时取链上第一个已安装的字体写进 PPTX（`save()` 会打印选了谁、跳过了谁）。在 Windows 上生成的文件写 Times New Roman，在 Linux 上写 Liberation Serif。两者字宽一致，所以换机器打开时版面不会乱。`FIGKIT_PORTABLE=1` 只用仓库自带的字体。`a:latin` / `a:ea` 附带 panose 和 charset，缺字体时 PowerPoint 能挑到同类字体替代。
- **为什么不用 TeX Gyre Termes 作为默认回退**：它只有 CFF 轮廓的 OTF，PowerPoint 无法嵌入；Liberation Serif 是 TrueType，可以嵌入，换成 TNR 也不会改变版面。Termes 留在链上，装了也会用到。
- **CJK 子集化的取舍**：完整的 SC 字体每个字重 16–27 MB。GB2312（6763 个汉字加符号、标点、拉丁字母）子集只打包 Regular 字重：宋体 4.1 MB、黑体 3.0 MB，合计约 7 MB；粗体由 PowerPoint / WPS 合成。只收 3755 个一级字能降到 2.4 / 1.7 MB，但会缺专业文本常用的二级字，所以没有采用。子集保留原家族名，这样别人机器上的完整思源字体也能匹配。安装脚本**只在系统没有同类中文字体时**才安装子集，避免覆盖完整版。
- **嵌入**：TrueType 字体整套嵌入；大于 2 MB 的（中文 TrueType，例如 SimSun）只嵌入用到的字；CFF 字体（思源 OTF、TeX Gyre）PowerPoint 嵌入不了，会跳过并在报告里说明。**WPS 不读嵌入字体**，必须安装。
- **公式**：不受影响，仍用 pdfLaTeX + newtxtext / newtxmath。学术风格下公式按所在角色的字号排版；公式里的普通词用 `tex_text("…")`，衬线方案下得到 `\textrm`，否则是 `\textsf`。

## 构建脚本里要做的事
- 给文字标角色：`trace_text(..., role="panel" | "head" | "body" | "note" | "title")`；`text()`、`box(lines=…)` 同理。
- 文字块的对齐方式会自动判断（多行左对齐还是居中），单行默认居中；贴着图标或公式的标签写 `align="l"` / `"r"`。文字后面紧跟公式的，用 `LAST_INK[-1]` 拿到新文字的右边界，再放公式（见 demo 里的 "Queries (q)"）。
- 线条写清 `role`：`poly(..., role="axis" | "data" | "connector")`。
- 表格用 `table()`，卡片用 `doc_card(..., back=(dx, dy, dh))`，小图标用 `trace_icon()`。这样两种风格都由同一个脚本得到。
- 色板选择：`okabe-ito`（默认）、`tol-light`（适合带文字的填充区，偏粉彩）、`tol-muted`（素雅）、`tol-bright`。某个源颜色要指定色系时写 `families={"#B5D9AB": "green"}`。

## 交付前检查
- `save()` 报告：`font:` 每类字体选了谁；`colour:` 每个色相类映射到哪个色系；`colour-blind check` 三种色盲下框填充之间的最小 ΔE（低于 8 会标出来，这类框必须有文字标签）；`caption:` 被移出图的标题；`shrunk:` 按角色字号放不下而缩小的文字（扩大框或缩短文字）。
- `measure.py style 渲染图.png`：四项指标应落在顶会图的 p10–p90 区间内。
- `measure.py cvd 渲染图.png 模拟.png`：查看三种色盲视角下的效果。
- 和 1:1 版并排放大核对：文字基线与草图一致，图标没有残留旧底色，公式没有压到线上。

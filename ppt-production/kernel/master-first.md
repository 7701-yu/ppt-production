# 母版优先：A+C 组合（唯一权威）

权威范围：母版资产、命名版式、非空六件、空白母版判据、母版化硬检查、页面侧只写内容、原生可编辑图形、版式清单、实测边界、自检。
配套脚本：`scripts/build_master_asset.py`（产出母版资产）、`scripts/deck_builder.py`（消费母版建页）、`scripts/verify_master_inheritance.py`（母版体检 + 继承性自检）、`scripts/archive_master.py`（母版版本归档进唯一母版库 `_history` 并登记 INDEX）、`scripts/figure_builder.py`（原生示意图）。
字体 run 级规则见 `typography.md`；母版库与几何规格见 `masters.md`；COM 启动纪律见 `master-notes.md`。

## 0. 结论

做 PPT **先出母版资产（0 页 .pptx），再按母版生成页面**：页面只写文字、只插表格图片，位置与文字格式从版式继承。

但「先建母版」不等于「母版承载设计」。2026-12-09 复检一份按流程做的稿子，**打开母版视图全是空白**：脚本确实先建了母版，母版里却只有纯色底和空占位符，页眉带、卡片、投影、渐变、页码全在页面脚本里逐页重画。所以有两条并列要求：

1. **母版里真的有设计**（§2 六件必备 + §3 判据）；
2. **页面里真的没有设计**（§5，`Deck.audit()` 负责断言）。

只做到第 1 条会退化，只做到第 2 条会空白，两条都做到才是母版化。

- **A｜母版是资产，脚本只消费版式**：产出一个 0 页的 `.pptx`，里面装好母版主题（`<p:txStyles>`）+ 命名版式 + 可编辑占位符。构建脚本 `Presentation(母版.pptx)` → `add_slide(对应版式)` → **只写文字**，不写坐标、不写字号、不写颜色；位置与格式在渲染时从版式实时继承。
- **C｜用宿主 COM 建 / 验母版（默认 WPS）**：`/Automation` 启动 `wpp.exe` + ROT 附加 `KWPP.Application`（见 `master-notes.md`）。2026-12-26 实测 WPS 可用：`ApplyTemplate(母版.pptx)` 成功识别全部 8 个命名版式，`CustomLayouts.Add(12)` 11→12 成功。MS Office 走同一条 `/Automation` + ROT 链路（`PowerPoint.Application`），只在用 Office 制作、或需要跨软件对照时用（对照是可选项）。

## 1. 旧结论为什么被推翻

旧版技能写的是「母版背景 / 主题 / 框架层 + 页面内容层，内容按冻结坐标填入」。实测产物：

| 检查项 | 实测结果 |
|---|---|
| 母版 | 1 个，但全是 Office 默认模板的 11 个默认版式，没有一个是本稿设计 |
| 页面用到的版式 | 全部是「空白」 |
| 幻灯片占位符总数 | **0** |
| 形状 | 234 个（160 文本框 + 73 自选图形 + 1 图片），全部绝对定位 |

根因在构建脚本：COM `AddTextbox` / `AddShape` 按绝对坐标画形状，设计令牌写死在 Python 字典，页眉页脚每页重画一遍。代价：改一处视觉要改常量并重跑整册；新增页没有版式可沿用；「重设幻灯片」没有对象可重置；大纲里没有标题结构。

## 2. 母版六件必备（缺一件就退化成空白母版）

| # | 必备件 | 落地方式 |
|---|---|---|
| 1 | 背景 | `set_bg(layout, grad=(c1, c2, angle))` 写 `<p:bg><p:bgPr><a:gradFill>`，不用 Office 默认白底；**母版本体（母版视图第一屏）也要有自己的背景基调** |
| 2 | 结构图形 | 标题区细线 / 小色标、页脚带、几何点缀、分栏线等 `<p:sp>`；标题区**不做整幅大色块**（2026-12-26 用户定：正文页标题区的大色块占地方） |
| 3 | 美术效果 | 卡片 / 底衬至少一处 `<a:outerShdw>`；重点图形至少一处 `<a:scene3d>` + `<a:sp3d><a:bevelT>` |
| 4 | 文本框与文字格式 | 占位符（`<p:ph type idx>`）+ `<p:txBody><a:lstStyle><a:lvl1pPr><a:defRPr sz b …>` |
| 5 | 预留插入位 | 图片占位符 `type="pic"`；具名矩形「内容区」给表格 / 图表落位 |
| 6 | 目录版式 | 封面 / 目录 / 章节页 / 正文 / 收尾 标准套件（缺目录是最常见漏项） |

字体的中西分离写在 `defRPr` 里：`<a:latin typeface="Times New Roman"/><a:ea typeface="Noto Sans SC"/>`，数字与英文词走 latin、中文走 ea（规则见 `typography.md`）。

## 3. 空白母版三层判据（任一条命中即打回）

**母版本体**：`p:bg` 不能停在 `bgRef`（默认白底）；主题 `majorFont` / `minorFont` 的 `latin` / `ea` 必须是项目字体。母版本体管背景基调与全局字级字色——白底 + 5 个默认占位符就是「母版是空白」。

**机器**（`verify_master_inheritance.py` 逐版式打印）：

- 版式级图形 ≥ 3、占位符 ≥ 2、有渐变背景、内容类版式有页码域（`type="slidenum"`）；
- 整册合计：投影 ≥ 1、立体 ≥ 1（不要求每个版式都有——扁平设计的目录页不该为过闸门硬加投影）；
- 必备版式齐：封面 / 目录 / 章节页 / 正文（任一）/ 收尾。

**人工**：打开「视图 → 幻灯片母版」，先看母版本体有没有背景，再逐个版式看——没有背景图形、没有投影 / 立体、占位符里没有字号字体颜色，就是空白母版。

阈值定在三层：母版本体保证打开母版视图不像白纸，版式级保证每页都有结构，整册级保证美术效果真的存在，同时不把校验标准凌驾在设计之上。

## 4. 母版化硬检查（缺一即不算母版化）

- 每页占位符数 > 0；每个占位符 `has_own_xfrm = false`（幻灯片侧一旦写坐标，继承即断）。
- 改一个版式占位符的坐标后重渲染：受影响的那一页像素必须变，其余页必须逐字节不变。
- 母版自带页眉 / 页脚 / 页码与深浅两套底色；「证据截止日期」是版式级页脚内容，不逐页画。
- 页码走版式级 `sldNum` 占位符 + `a:fld type="slidenum"`，**不在页面画文本框**；但 `python-pptx` 的 `add_slide()` 会跳过页码占位符，必须在页面里补回来（见 §8）。
- `python scripts/verify_master_inheritance.py <输出目录>` 必须打印 `MASTER_RESULT: PASS`（母版非空 / 必备版式齐 / 页面无装饰形状 / 改版式只影响目标页）。
- 页面脚本里出现 `add_shape` / `add_textbox` / 手工画卡片，就说明这些件本该在母版里（`audit()` 会报「页面装饰形状数 ≠ 0」）。

## 5. 页面侧：只写内容

```python
from deck_builder import Deck

d = Deck("deck/ppt-master-out/master_only.pptx", font_cn="Noto Sans SC", font_en="Times New Roman")
s = d.slide("正文｜要点×5")
d.write(s, 0, "标题")                       # 位置/字号/颜色来自版式；字体显式写到每个 run
d.write(s, 10, ["要点一", "要点二"])
d.picture(s, 10, "fig.png")                # 插进版式的图片占位符
d.table(s, rows, weights=[3, 2, 4])        # 落在版式「内容区」内，列宽按权重收
d.notes(s, "讲稿……")
d.save("out.pptx")
print(d.audit())                           # 必须 clean=True
```

`audit()` 断言：页面装饰形状 = 0（表格与 `fig|` 前缀的原生图形除外）；占位符不自带 `<a:xfrm>`；占位符 idx 不重复；`no_font` 为空（字体声明，见 `typography.md`）；`blank_placeholders` 为空（`Deck.prune()` 已在保存前删掉「无文字、无图片、非页码域」的占位符）。

## 6. 内容性图形必须原生可编辑（不可动）

2026-12-09 用户指着示意图说「圈起来的位置，文字都是不能编辑的」。根因不是排版问题，是制作方式：用 PIL 把漏斗 / 三关 / 阶梯 / 时间轴连同文字画成一张 PNG 再插进去，图里的字变成像素，在 PowerPoint 里点不动、改不了、换不了字体、搜不到。

**三条硬要求**（不因场景定义放宽）：

1. 图里的字必须能点开改 → 内容性图形一律用宿主原生对象，**不烧字 PNG**；
2. 装饰件（页眉带、光斑、遮罩、强调条）放母版版式，页面不画；
3. 图形文字的字体中英分开（见 `typography.md`）——SmartArt 例外，见 §6.2。默认走原生形状组合时这条没有例外。

### 6.1 默认：原生形状组合（首选）

内容性图示（流程 / 结构 / 时间线 / 多节点关系 / 漏斗 / 阶梯 / 矩阵）**默认用原生形状组合**——字体、颜色、节点数、间距全部可控，也不受宿主 SmartArt 引擎的限制（2026-12-26 用户定：SmartArt 调不动字体，不如自己用原生图形组合）。

| 图形类型 | 首选 | 怎么生成 |
|---|---|---|
| 流程 / 结构 / 时间线 / 多节点关系 / 漏斗 / 阶梯 / 矩阵 | **原生形状组合（默认）** | `scripts/figure_builder.py`（形状是原生 `p:sp`，含 `a:custGeom`；文字是文本框里的 `a:r`），或按同样口径自写原生形状组合 |
| 数据对比 | **原生图表** | WPS MCP `wps_ppt_add_chart` / `wps_ppt_insert_ppt_chart`，或 python-pptx `add_chart` |
| 照片 / 写实插画 | 图片 | 走 `asset-policy.md` 的配图政策（方案阶段定用不用、用几张；不强制先查后画） |
| 智能图形（SmartArt） | **可选补充，不是默认** | 只在 §6.2 的两个条件下用 |

自写原生形状组合同样守这几条：形状用 `p:sp`、文字写在文本框的 `a:r` 里、形状统一命名 `fig|…` 前缀（`audit()` 放行）、字体中英分开（见 `typography.md`）。

判定方法：`python figure_builder.py <pptx>` 或看页面里 `shape_type==13`（PICTURE）的数量。内容页出现整幅图片，就问一句「这张图里的字要改吗」，要改就必须原生重画。不要去重画装饰性插画：这条只管「图里有必须能被编辑的文字」。

### 6.2 可选补充：智能图形（SmartArt）

**只在两种情况下用**：① 用户明确要求用 SmartArt / 智能图形；② 需要快速原型，且该版式的默认节点数刚好合适。其他情况一律走 §6.1 的原生形状组合——SmartArt 的字体、配色、节点数、间距都不受控（见下）。

**用之前必须先做**：把主题字体（`majorFont` / `minorFont` 的 `latin` / `ea`）改成项目字体（默认 **Noto Sans SC** / Times New Roman）——SmartArt 文字只随主题字体，run 级声明不生效、`audit()` 也扫不到。WPS 新建稿的主题默认是 **Arial + 微软雅黑**。

**用之后必须写**：交付说明写明「哪一页用了 SmartArt、用的哪个版式」以及版式限制（节点数为版式默认值、配色走主题色板、MS Office 侧只读不可改）。

**实测边界（2026-12-26，WPS 12.1.0.30323）**

**能做的**：

- 插入：`Shapes.AddSmartArt(SmartArtLayout, Left, Top, Width, Height)` → `shape_type==24`、`HasSmartArt` 为真。产物是**真 OOXML 图示**（`ppt/diagrams/{data1,layout1,quickStyle1,colors1,drawing1}.xml` + 页面里 `<dgm:relIds>`），不是形状拼的；
- 版式库：`app.SmartArtLayouts` 共 **134 个中文版式**（基本流程 / 垂直流程 / 层次结构 / 组织结构图 / 基本循环 / 漏斗 / 基本棱锥图 / 基本矩阵 / 齿轮 / 基本目标图 …）；
- 改字：`SmartArt.AllNodes(i).TextFrame2.TextRange.Text = "…"`；
- 改名：`shp.Name = "fig|smartart-1"`（**必做**，否则 `audit()` 判成页面装饰形状）；
- python-pptx 往返**零丢件**（diagram 部件与 rels 全保），WPS 重开后节点与文字不变。

**不能做的（别再试错）**：

- **加节点**：`Nodes.Add()` / `AllNodes.Add()` → E_FAIL；`Nodes(1).AddNode()` → RPC_E_SERVERFAULT。**节点数只能是该版式默认值**；
- **设配色 / 快速样式**：`sa.Color = app.SmartArtColors(n)` / `sa.QuickStyle = app.SmartArtQuickStyles(n)` → RPC_E_SERVERFAULT（集合本身可读：38 色 / 5 个快速样式）。要换配色就改主题色板，不要动 SmartArt 颜色对象；
- **手改 `data1.xml` 加节点**：数据模型读得到 4 个节点，但 `drawing1.xml` 缓存不重排，渲染仍是 3 个，重存也不重排；丢掉 drawing + pres 层则节点集合读不出来；
- **部分版式插不进去**（E_FAIL）：分阶段流程 / 流程箭头 / 详细流程 / 递增箭头流程 / 文本循环 / 基本维恩图 / 螺旋图 / 对立观点。

**常用版式的默认节点数**（要更多节点就换版式，或回到 §6.1 的原生形状组合）：

| 节点数 | 版式 |
|---|---|
| 3 | 基本流程、垂直流程、连续箭头流程、交错流程、循环关系、基本棱锥图、齿轮、基本目标图、基本饼图 |
| 4 | 漏斗、基本矩阵、聚合射线 |
| 5 | 基本蛇形流程、基本循环、组织结构图、基本列表、基本射线图 |
| 6 | 步骤下移流程、层次结构、水平层次结构 |
| 9 | 垂直块列表、梯形列表 |

**两个坑**：

- SmartArt 文字的字体**不受 run 级控制**：`data1.xml` / `drawing1.xml` 里 `a:latin` / `a:ea` 数量为 0（设了 `NameFarEast` 也不落盘），`audit()` 也扫不到（graphicFrame 没有 text_frame）→ 只能靠**主题 fontScheme**（`majorFont` / `minorFont` 的 `latin` / `ea`）。WPS 新建稿的主题默认是 **Arial + 微软雅黑**，必须先改成项目字体再插 SmartArt；
- 在同一页反复插入再删除 SmartArt 会**留下残留形状**（渲染图可见）→ 试版式、探能力一律放临时页或临时稿，不要在成品页上试。

### 6.3 跨软件实测边界（Office ↔ WPS；记录，不是必做项）

- WPS 生成的 SmartArt，MS Office 能打开、能渲染，画面与 WPS 一致；
- 但本机 MS Office 的 SmartArt 引擎不可用（`Application.SmartArtLayouts` 报 `Object does not exist`，改节点文字 E_FAIL）→ **SmartArt 只能在 WPS 侧生成与改字**，Office 侧只读只渲染——这也是 SmartArt 只作可选补充的原因之一；
- （可选）收件人明确用 Office 打开时，可自行加一次 `render_pptx_wps.py --engine office` 对照；不是必做步骤，不做不影响交付。

## 7. 版式清单（`build_master_asset.py` 默认产出 8 个）

| 版式 | 占位符 idx | 结构件 | 用途 |
|---|---|---|---|
| 封面 | pic 20 / title 0 / subTitle 1 / body 2 | 左文右图 + 渐变底 + 光斑 + 分栏线 + 立体强调条 | 第 1 页 |
| 目录 | 眉标 1 / title 0 / 目录号 10–15 / 目录文字 20–25 / 页脚 30 / 页码 31 | 标题区细线 + 小色标 + 6 条目录行线 + 页脚带 | 目录页（最常被漏掉的版式） |
| 章节页 | 水印 0 / title 1 / body 2 / 页脚 30 / 页码 31 | 两枚大圆 + 强调线 + 150pt 序号水印 | 分章 |
| 正文｜要点×5 | title 0 / 要点 10–14 / 页脚 30 / 页码 31 | 5 张投影卡片 + 序号块 | 要点列表 |
| 正文｜双栏×4 | title 0 / 栏标题 10、20 / 栏条目 12–15、22–25 / 页脚 30 / 页码 31 | 两张投影栏卡 + 栏标题线；条目圆点是 `buChar` | 对照 / 两栏 |
| 正文｜表格 | title 0 / 表注 10 / 页脚 30 / 页码 31 | 投影内容区（60,104,840,364） | 表格 |
| 正文｜图示 | title 0 / 图示位 10(pic) / 图注 11 / 页脚 30 / 页码 31 | 投影内容区 + 图片位（76,118,808,314） | 示意图 |
| 收尾 | pic 10 / title 0 / body 1 / 页脚 2 / 页码 31 | 深色左栏 + 右整幅图 + 分栏线 + 立体强调条；页码在深色区内 | 结论 / 收尾 |

现役三份母版（`standard-master` / `charcoal-orange-master` / `midcentury-walnut-master`，登记见 `masters.md`）都提供上表 8 个带设计版式。前两份的目录与四个正文版式标题区已改成「留白 + 细线 + 小色标」：删掉整幅页眉色块与只在大色块上成立的点缀圆，加一枚标题色标、一条细线与一段短强调线，标题与眉标改成深色字；`midcentury-walnut-master` 标题区为底部橄榄短强调线 + 细线。三份的版式名、占位符 idx 与内容区几何都一致，脚本消费侧不受影响。

**封面不是全技能共用一张**：上表「封面」是每个母版各自的封面版式；封面实际长什么样由**所选母版**与**本次场景定义 / 方向卡**（配色、是否配图、配图方案）决定。本技能没有「所有稿子必须套同一种封面」的硬规定——硬规则只有「母版优先 / 版式继承」与「同一册内封面 / 章节 / 收尾极性一致」。

版式名带 `×N` 表示固定槽位数，但**只有版式级图形承载的槽位必须填满**：

- **图形槽位**（要点×5 的序号块 01–05、卡片底衬）：版式里真实画出来的图形，页面留空就露出空卡和空号。内容不够时拆细条目补满，或换更宽的版式（双栏 / 图示），不要交一页有空号的稿子。
- **文字级槽位**（双栏×4 的 `a:buChar` 圆点、纯文本占位符）：留空什么也不画，不会出孤点。3 条内容就填 3 个，剩下一个 `clear()` 掉。

判断方法：看这个槽位的装饰是「版式里的 `<p:sp>`」还是「占位符 `lstStyle` 里的 `a:buChar`」。前者必须填满，后者可空。

## 8. 实测边界（照抄，别再试错）

| 说法 | 实测 |
|---|---|
| python-pptx 打开 `.potx` | ❌ `ValueError: content type is ...template.main+xml` → 母版资产存 `.pptx` |
| `prst="oval"` | ❌ 不是合法 DrawingML 预设名，合法为 `ellipse`。含椭圆的文件 PowerPoint 完全打不开，导出报 `-2147352567` |
| 版式里的非占位符图形 | 永远画在**页面形状之下**。页面往图片位插整幅图，会把版式的遮罩层 / 光斑 / 强调条全部盖掉（实测封面强调条像素取样是遮罩色）。**装饰件只能放在图片位之外**；需要压在图片上的效果做不到，封面 / 收尾按「左文右图 + 分栏线」排 |
| 列表圆点 / 序号画成版式图形 | ❌ 图形无条件绘制，页面只填 3 条时第 4 个圆点照画成孤点。必须用 `a:buChar` / `a:buAutoNum` 写成文字格式 |
| `shapes.add_slide()` 的页码位 | 不克隆：只克隆 TITLE/BODY/OBJECT，自动排除 DATE/FOOTER/SLIDE_NUMBER → 页码永远不显示 |
| 补页码 | `copy.deepcopy` 版式 sldNum 元素 → 删 `<a:xfrm>` → 按 idx 去重 append 到 `spTree` |
| `shapes.clone_layout_placeholders(lay)` | ❌ 会重复克隆已有占位符（idx 出现两次），PowerPoint 报文件损坏 |
| `layout.shapes.add_shape()` | ❌ `LayoutShapes` 没有该方法 |
| `slide.shapes.clone_layout_placeholder(lph)`（单数） | ❌ 不存在 |
| 表格 / 图片坐标 | 没有原生占位符，但框必须从版式取（`Deck.frame(slide, '内容区')`）。手写列宽 `sum=840` 从 `l=72` 起排，右端 912pt 越出内容区右界 900pt |
| `master.part.drop_rel(rId)` 单独删版式 | ❌ 无效（11→11）；须同时删母版 XML 里的 `<p:sldLayoutId>` 引用（11→10），或走 COM `CustomLayouts(i).Delete()` |
| 版式占位符 `<a:defRPr>` 子元素顺序 | `solidFill` 必须在 `latin` / `ea` **之前**，否则 PowerPoint 忽略填充——症状是「字号生效、颜色不生效」（深色页标题变成深蓝压深蓝） |
| `CT_TextBody` | 没有 `get_or_add_lstStyle()`，按 schema 手工插 `bodyPr → lstStyle → p` |
| 单元格文字字体 | 表格没有 `lstStyle` 可继承，每个 run 要显式写 `a:latin` / `a:ea` |
| 字体默认值写进函数签名 | ❌ `def placeholder(..., cn='Noto Sans SC', en='Arial')` 在 import 时就求值，外部 `tokens.json` 的 `font_cn` / `font_en` 永远覆盖不到，而检查照样 PASS。签名一律 `cn=None, en=None`，函数体内解析 `TOKENS['font_cn']` / `TOKENS['font_en']` |
| 体检脚本用默认 token 重建母版 | ❌ 会把项目定制的字体 / 色板悄悄换回内置默认，而打印结果仍然全 PASS——比报错更危险。已有母版就复用，只有显式传入 `tokens.json` 或母版缺失时才重建 |
| 项目脚本写死技能 `scripts` 绝对路径 | ❌ 换机器、改技能目录名、把项目拷给别人就 `ModuleNotFoundError`，报错还落在 import 行。探测顺序：环境变量 `PPT_SKILL_SCRIPTS` → 从脚本自身位置向上找 `scripts/`、`skills/ppt-production/scripts/`、`ppt-production/scripts/` → `~/.agents/skills`、`~/.minimax/skills`、`~/.claude/skills` → 已经能 import 的位置；全都找不到再把尝试过的路径全打出来 |
| 图片占位符插入 | `insert_picture()` 按「填满」裁切：等比缩放的 PNG 插进不同长宽比的框会被切掉一块；原生图形没有这个问题 |
| 空占位符 | 必须在保存前删掉（`Deck.prune()`）：判据是「无 `a:t` 文字 + 无 `a:blip` 图片 + 无 `a:fld` 页码域」；页码位含 `a:fld`，不会被误删 |
| 自检认原生图形 | 非占位符形状原名一律算「页面装饰」，会把示意图全部误判。图形形状统一命名 `fig|` 前缀，`audit()` 放行这个前缀 |
| 子进程抓输出 | 显式 `encoding='utf-8'`，本机默认 GBK 会抛 `UnicodeDecodeError` |
| COM `New-Object -ComObject PowerPoint.Application` / `win32.Dispatch` | ❌ 被 WPS 在 HKCU 层劫持并弹窗；必须 `/Automation` 启动真实 `POWERPNT.EXE` + ROT 附加（见 `master-notes.md`） |
| `/Automation` 启动的 Office | 每次起独立进程，不会被已有实例吞掉；用户的可见实例一律不关不杀 |
| 自动化实例 | 不要设 `app.Visible = False`（报「Hiding the application window is not allowed」） |
| WPS 自动化 | `/Automation` 会拉起一个**可见**的 `PP11FrameClass` 窗口（标题「WPS 演示」）；`app.Visible` 为 True 且**不能设为 False**（E_FAIL）→ 导出期间屏幕上可能出现 WPS 窗口 |
| WPS SmartArt | 见 §6.2：能插入 / 改字 / 改名，**不能加节点、不能设配色与快速样式** |
| WPS `ApplyTemplate` | ✅ 成功识别 `standard-master.pptx` 的 8 个命名版式 |
| WPS `CustomLayouts.Add(12)` | ✅ 11 → 12 |
| MS Office SmartArt | `Application.SmartArtLayouts` 三种取法都报 `Object does not exist`；能打开并渲染 WPS 的 SmartArt，但改节点文字 E_FAIL |
| python-pptx 与 SmartArt | 无创建 / 编辑 API（`SlideShapes` 只有 add_chart / connector / group / movie / ole / picture / shape / table / textbox / freeform；SmartArt 的 `shape_type` 返回 None）；**往返保存零丢件** |
| WPS 导出文件名 | 本地化 `幻灯片N.PNG`；`render_pptx_wps.py` 统一改名 `slide-01.png` |

## 9. 自检怎么跑

```powershell
python scripts/build_master_asset.py <输出目录> [tokens.json]
python scripts/verify_master_inheritance.py <输出目录>
python scripts/deck_builder.py <成品.pptx>        # 只做页面级自检
```

`verify_master_inheritance.py` 会自己写一个 8 页的 `proof.pptx`（每版式一页，占位符填字），所以不依赖项目脚本。四道检查：

1. 母版非空（逐版式打印 图形 / 占位 / 投影 / 立体 / 渐变 / 页码 与结论）；
2. 必备版式齐；
3. 页面只写内容（无装饰形状、无自带 xfrm、无重复 idx）；
4. 改版式「要点1」坐标后重渲染——目标页像素变、其余页逐字节不变，且渲染器是本次声明的宿主（默认 WPS 演示；`PPT_RENDER_ENGINE=wps|office` 可指定）。

全部通过才打印 `MASTER_RESULT: PASS`。

**打印 PASS 之后必须归档（强制，见 §12）**：

```powershell
python scripts/archive_master.py <母版.pptx> --slug <slug> --version <N> --source "<源项目 / 来源>" --summary "<改动摘要>"
```

脚本会再体检一次，PASS 后复制到 `~/DesignAssets/masters\_history\YYYY-MM-DD_<slug>_vN.pptx` 并更新 `_history\INDEX.md`；然后把该版本复制为库根 `masters\<slug>.pptx` 并登记 `masters.md` §1。

## 10. 迁移旧稿的判断

- **不能直接套**：0 占位符的稿子，「重设幻灯片」没有对象可重置。
- **可以迁**：新页建到目标版式 → 旧标题写进标题占位符 → 旧要点逐条写进正文占位符 → 旧页眉页脚丢弃（改由版式提供）。
- 图形 / 表格接不住普通占位符，需给版式加图片 / 图表占位符，或保留为图片、由版式只管标题与注释。
- 旧稿里「每页都在脚本里画」的视觉件，先归并成版式，再迁内容；顺序反过来会重做两遍。

## 11. WPS 侧背景信息

WPS COM 的 `AddPlaceholder` 同样 E_FAIL；WPS MCP 有母版 / 布局 / 背景 / 导出工具但无占位符创建工具，**也没有 SmartArt 插入工具**（`wps_ppt_create_flow_chart` / `create_org_chart` 是形状拼的，产物不是 `ppt/diagrams/*`）；`wps_ppt_beautify_all_slides` 会覆盖自定义视觉，只能在副本上试（探测步骤见 `master-notes.md`）。真占位符母版走本文件的 python-pptx 路线，母版的 COM 建 / 验默认走 WPS（`ApplyTemplate` / `CustomLayouts.Add` 实测可用）。

## 12. 母版版本归档（强制，跨 Agent）

**每一次新建或修改母版，都要在 `MASTER_RESULT: PASS` 之后把该版本归档到唯一母版库并留索引**；四步流程的权威文本在 `masters.md` §1.1。

- **唯一母版库**：`~/DesignAssets/masters\`（跨 Agent 平台通用的同一绝对路径）；**归档目录**：`~/DesignAssets/masters\_history\`；**索引清单**：`_history\INDEX.md`。
- **顺序**：建 / 改（可在项目 `_work\master` / `ppt-master-out` 工作）→ `verify_master_inheritance.py` 打印 `MASTER_RESULT: PASS` → `archive_master.py` 复制进 `_history\YYYY-MM-DD_<slug>_vN.pptx`（**永不覆盖**）并登记 INDEX（旧「当前版本」改「历史版本」，新行标「当前版本」）→ 更新库根 `masters\<slug>.pptx` 与 `masters.md` §1 表。
- **不能只留在项目里**：不允许把母版唯一副本留在某个事项 artifacts、Agent 工作目录或临时目录。
- **缺路径先问**：宿主系统 / 机器没有 `~/DesignAssets/masters`（非本机、远程容器、Linux / macOS 等）时，先向用户确认映射或设置再继续，**不得静默写到别处**；环境变量 `PPT_MASTER_LIBRARY` 只可在用户同意后指向确认过的映射目录。
- **回滚 / 复用**：从 `_history` 复制出目标版本另存再用，不在 `_history` 里就地修改。


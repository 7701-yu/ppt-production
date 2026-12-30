# CHANGELOG · ppt-production

## 2.6.7 / 2026-12-30

**母版气质文件（palettes）——配色抽成 json，生成脚本可切配色与开关（B 折中：现役四份母版 pptx 保持不动）。**

- 新增 `assets/masters/palettes/`：四份气质文件 `standard.json` / `charcoal-orange.json` / `midcentury-walnut.json` / `retro-garage.json`。每份含 ① 色值 `colors`（18 个标准 token 键，与 `build_master_asset.py` 的 `TOKENS["c"]` 同名；charcoal-orange 另带附加点缀键 `yellow` = `#FFC53D`）② `title_marker.enabled` 标题标记（有/无）③ `header_band.enabled` 页眉带（有/无）④ `cover_composition` 封面构图名（`封面` / `封面｜四缸条` / `封面｜定妆照`）⑤ `type_families` 标题与数字字族（`title.cn` / `title.en` / `numbers.en`），另带 `poster` 与 `mood` 一句气质。
- `scripts/build_master_asset.py` 读取气质文件：`python build_master_asset.py <输出目录> [tokens.json] [--palette <气质文件名>]`；`--list-palettes` 列出随包气质文件；`load_palette()` / `palette_tokens()` / `list_palettes()` 可 import。优先级 `tokens.json` > `--palette` > 内置默认 `TOKENS`。四组开关落到版式：`title_marker=false` 不画「标题色标」（midcentury 无左侧竖条）、`header_band=false` 不画「页眉分隔线」（charcoal / 海报方向无整宽细线）、`cover_composition` 决定「封面」槽位用哪种封面构图、`type_families` 决定 `font_cn` / `font_en` 并写进主题字体。
- 四份现役母版 pptx **未改动**（哈希不变：retro-garage `72938421…3009F`、standard `8C063267…`、charcoal-orange `19FC96BE…`、midcentury-walnut `01D7BF58…`）；`build_master_asset.py` 不给 `--palette` 时输出与 v2.6.6 一致（开关默认 `title_marker=True` / `header_band=not poster`）。
- 文档：`kernel/masters.md` 新增 §1.3 气质文件（字段表 + 命令 + 各母版开关取值）；`SKILL.md` 文件地图与版本史、README 目录树与版本、`UPLOAD-CHECKLIST.md`、`MANIFEST-v2.6.7.txt` 同步。

## 2.6.6 / 2026-12-30

**母版版式样张随仓库发布（回应「打开母版看不到目录页」）。**

- 新增 `scripts/make_master_previews.py`：对给定母版按每个带设计版式各建 1 页示例页（按占位符名填中文示例文字，图片位留空并移除；表格页只示版式与表注，表格本体由内容页写入）→ `render_pptx_wps.py` 渲染 → PIL 拼成 4 列 `contact-sheet.png`（带版式名与序号）。
- `assets/masters/previews/<母版名>/`：四份随包母版各一份——`contact-sheet.png`（拼图）+ `<母版名>-layouts.pptx`（样张册）；README 树与「母版从仓库取」、`SKILL.md` 文件地图、`kernel/masters.md` §1 均说明：**母版是 0 页模板（只带版式），单独打开看不到任何页面，看样张即可看到目录 / 章节页 / 收尾 / 正文各变体长什么样**；样张文字只示版式结构，不是内容。
- 不改任何版式几何与规则；`SKILL.md` 标题与版本史升 v2.6.6；`MANIFEST-v2.6.6.txt` 重算。

## 2.6.5 / 2026-12-30

**归档脚本修复 + 母版层「页眉单标记 / 密排紧凑」+ 正向要求「中段换底 / 封面年份只一次」（豆包石英表成稿视觉评审后的收口）。**

- **修 `scripts/archive_master.py`**：旧版只写 `_history` 与 INDEX，**从不更新母版库根**，却打印 `copied: true`（v2.6.3 v11、v2.6.4 quartz v3 两次都出现「报 copied 但库根还是旧版」）。现在归档后脚本自己执行：把归档副本复制到 `<library>/<slug>.pptx` → 复算库根 SHA256 → 与归档副本比对，一致才成功并把 `root` / `root_sha256` / `root_synced` 写进 `RESULT_JSON`；不一致直接非零退出。归档时另打印「已同步母版库根：…（哈希与归档副本一致）」。
- **母版构建规则**（`scripts/build_master_asset.py`）：
  - `_band` 海报方向页眉**只留竖条一个标记**——删掉「标题基线」细线（旧版竖条 + 下划线是双标记，CB750 早期即被否）；标题不双标记写进构建规则，所有 poster 母版重建都生效。
  - `正文｜密排×6` 行距 **88 → 68**（紧凑档 64–72）、块在内容区垂直居中（行起 200，行线 y+56，占位高 54）；配套口径：单行短语走紧凑档，若每条要多行说明则每条补一句 12–14pt 说明句。
- **`retro-garage-master` 升 v12**：按新规则重建（14 版式不变），`MASTER_RESULT: PASS`，`_history/2026-12-30_retro-garage-master_v12.pptx`，SHA256 `72938421BF23E580877CCDAD28536A9837A4BB322DB4A99C933E98C81173009F`；归档后由修复版脚本自动同步库根并复核一致（`root_synced: true`）。仓库 `assets/masters/retro-garage-master.pptx` 同步为 v12。
- **`quartz-lab-master` 升 v4**：沿用 `build_quartz_v4.py`（豆包项目 `_work/quartz-master-build/`，继承 v3 已删 `封面｜四缸条` / `封面｜定妆照`）按新规则重建：页眉只剩黄铜竖条（无青下划线）、密排紧凑；`MASTER_RESULT: PASS`，`_history/2026-12-30_quartz-lab-master_v4.pptx`，SHA256 `29A4F70BDDFF72D068C540B156896259420B14C5EFDAB028E006BF5227E135EC`，库根 `root_synced: true`。实测库根包含「标题基线」的版式数 0、密排行线顶 256/324pt（= 行起 200 + 68）。
- **正向判据**（`kernel/render-qa.md` §3.2）：新增 **P5 中段换底**——中段（封面与收尾之间）每 3 页至少 1 页换底（浅色块底 / 满幅图 / 深色），不得连续 4 页以上同一底色。
- **封面年份规则**（`references/creative-director.md` §3②、`kernel/qa-check.md` §9）：**大年份全页只出现一次**，副题 / 标题含年份须删掉年份只留月日或事件。
- **`kernel/qa-check.md` §9**：加「封面大年份只出现一次」「版式名与视觉密度一致」「中段换底（P5）」「标题不双标记」。
- **`kernel/masters.md`**：`retro-garage` 当前版本改 v12 并记 v2.6.5 构建规则；`SKILL.md`、README、`MANIFEST-v2.6.5.txt` 同步。
- 豆包石英表成稿（`石英表介绍-8页-2026-12-30.pptx`）记录在案：`aesthetic_check` H=0/S=0；成稿视觉评审遗留两条内容项不属本技能发布——P4「日差 ±0.2 秒 / 月差 ±5 秒」口径未注明（需台账 / 页脚补「厂方标称」或只留日差一项）；该稿基于 quartz v2 母版，未按 v4 重出。

## 2.6.4 / 2026-12-30

**版式语义防线 + 随包母版补全（豆包第三方试跑「石英表」暴露的语义盲区）。**

- **图形语义表**（`kernel/masters.md` 新增 §1.2）：逐母版 / 逐版式标「图形语义 / 风格边界 / 可用于」——`retro-garage-master` = 复古机车车库；`封面｜四缸条` 的 4 根竖条 = **CB750 四气筒**，仅机车 / 发动机 / 四缸机械类题；`封面｜定妆照` 满幅机车定妆照，仅题材匹配时；其余三份旧母版无题材专属图形。
- **派生母版硬规则**：从现役母版派生项目专用母版，先删与本题材无关的主题专属版式——**版式名和图形一起删**（不得只删名留图形），再体检 PASS → 归档。
- **创意方向**（`references/creative-director.md`）：§3② 加「图形主语」硬约束（每个封面概念须写明「版式里的图形在本题材里指什么」，答不出就不得使用该版式）；§3① 禁用清单⑦「主题专属图形跨题材复用」；§4-8「推荐理由必须写气质匹配度；仅因没有其他现成母版而推荐的标『现实妥协』并同时给出须新建的方向」；情绪板链接须可长期溯源（不吃临时 CDN / 会话附件地址）。
- **禁用清单不豁免**（`creative-director.md`、`qa-check.md`）：母版自带元素（色条、下划线、卡片、投影、圆斑等）同样要过禁用清单，违规则改版式或删元素；《视觉宪法》里不得写「母版自带…除外」。
- **质检**（`kernel/qa-check.md` §9）：加「题目与母版图形不矛盾」「禁用清单不因母版自带豁免」「派生母版清理」「方向卡推荐栏写气质匹配度」「情绪板链接可长期溯源」。
- **台账**（`kernel/evidence-core.md`）：多口径数字并列时须注明厂方标称 / 实测（测试条件）；换算彼此对不上的数字不并排当同一口径。
- **随包母版四份**：仓库 `ppt-production/assets/masters/` 补 `standard-master.pptx`、`charcoal-orange-master.pptx`、`midcentury-walnut-master.pptx`（+ 现役 `retro-garage-master.pptx` v11）；README 列出每份气质与适用题材；`SKILL.md` / `masters.md` 同步。
- **本机 quartz-lab-master 清理**：删 `封面｜四缸条` / `封面｜定妆照`（图形与版式名一起删）→ 升 v3，`MASTER_RESULT: PASS`，归档 `_history/2026-12-30_quartz-lab-master_v3.pptx`。
- 豆包试跑结论（记录在案）：流程可跑通（快路 → 新建项目母版 → 归档 → 8 页 → WPS 渲染 → 自检 → 交付）；第一版把 `封面｜四缸条` 套在石英表上被用户否决；成稿 `aesthetic_check` H=0/S=0（工匠复跑确认）；来源名粘连为会话页抓取丢分隔符，成稿页脚正常，不属技能缺陷。

## 2.6.3 / 2026-12-30

**封面返工收口（CB750 方向 A）：撤回「出边」、年份整字在页内、竖排留白口径 1.15–1.6、移除旧封面、母版随仓库发布。**

- **撤回「出边」**：字形 / 数字不得出边裁切（掩边、负内边距、半字出画）写入 `references/creative-director.md` 封面概念硬约束与《视觉宪法》禁用清单⑥；封面年份必须**整字在页内，距右缘 / 下缘 ≥40px**；仅装饰色块可出血。`SKILL.md`、`kernel/gate-brief.md`、`kernel/gate-sample.md` 同步。
- **竖向留白口径**（`kernel/masters.md` §2）：**下留白大于上留白**为必须前置条件，且下/上比值落在 **1.15–1.6**（实测 P3 53/84、P5 102/120、P6 80/101 = 1.18–1.58；旧稿写的 1.2–1.6 作废）。
- **封面版式**：新增 `封面｜四缸条`（满版赛车红 `#A8321E` + 128pt 暖纸两行标题 + 右下 4 根 40×270 竖条 / 间距 16pt / 右端 900pt + 96pt 年份右对齐 900）与 `封面｜定妆照`（版式级图片底图 `hero_image` + 单条遮罩 0..600pt（0–53% 实、100% 透明）+ 红条 54×7.5 + 88pt 年份 + 16pt 副题）；新增 helper `_fill_grad_alpha`、`add_layout_picture`、`shape(gradx=)`；tokens 加 `hero_image`。实测：版式级图形永远在页面图片占位符之下，故照片走版式级图片。
- **移除 `封面｜全幅标题`**（v2.6.0 旧封面，细网格 + 右下大年份，用户判「普通」）：`build_master_asset.py` 删 `layout_cover_full` 与注册；现役例改写为 `封面｜四缸条` / `封面｜定妆照`（`SKILL.md`、`creative-director.md` §4-2、`gate-brief.md`、`gate-sample.md`、`masters.md`）。母版 14 版式。
- **不普通自检**：出封面样张时，样张说明必须带一行「相对上一份稿 / 常见套路换掉了什么」（`creative-director.md` §4-7、`gate-brief.md`、`gate-sample.md`）。
- `retro-garage-master` 升 **v11**：`MASTER_RESULT: PASS`，`_history/2026-12-30_retro-garage-master_v11.pptx`，SHA256 `CEA0F4F0789E2DEA9B314F02A56D4C3A99B6FBCC8C35E87C9578244CFE39A1C6`，库根同步。
- **母版随仓库发布**：`ppt-production/assets/masters/retro-garage-master.pptx`（= v11）；文档写明第三方环境复制到 `~/DesignAssets/masters/` 即可。
- CB750 定稿 `本田CB750经典机车介绍-8页-20261228-v263.pptx`：概念 1「四缸条」，副题「第一台“超级摩托”」（去重 1969），竖条 40/16；audit clean、aesthetic_check H=0/S=0，质检复验通过。
- `SKILL.md` 标题升 v2.6.3；合并 v2.6.2 轮一–轮四（收尾光斑删除、目录号 26pt + 目标页码、鬼影 `#805242`、尾线 / 引线删除、轮三竖向分布收口）。

## 2.6.2 / 2026-12-30

**质检必须修 1–3 返工（CB750 方向 A）：收尾光斑删除、封面年份出边加对比度、目录改版式。**

- `scripts/build_master_asset.py`：`layout_end` 删「收尾光斑」（白 alpha=4 椭圆，禁用清单③）→ 收尾版式图形 4 个、无光斑；`layout_cover_full` 年份 bleed rIns -420000 → -762000（≈33pt→60pt 右缘出边；轮二实测 60pt 切出残笔，已收到 -609600 ≈48pt，见下；验收以目视判定为准，勿照 pt 数调回）；`layout_toc` 目录号 13→26pt 粗体 + 新增右栏目标页码占位 idx 40–45（16pt，避让页脚 idx 30/31）。
- 封面鬼影 `cover_ghost` `#6B4530`→`#805242`（对亮端 2.29:1、对暗端 2.84:1，≥2.0:1 且留余量）。
- `retro-garage-master` 升 v4：`MASTER_RESULT: PASS`，归档 `_history/2026-12-30_retro-garage-master_v4.pptx`，SHA256 `BE34E7EA5F6605CFC005DCCA721C633AB2F371021CCA486787DAF198BFF60667`；库根已同步并复核哈希一致。
- `_work/creative.md`：封面规格行改 `#805242` / 2.29:1 / 出边改为目视判定（右缘 20px 内无字形残笔，末位数字整字出现在画面内或整字退出；出边须切掉完整笔画段，不得只削掉笔画边角），不再写 pt 数；P2 行改「目录号 26pt + 右栏目标页码 P3–P8」；标题行升 v2.6.2 修订（质检必须修 1–3）。
- `SKILL.md` 标题升 v2.6.2；`build_deck.py` 加 P3–P8 目录目标页码写入，输出文件名 v262。
- CB750 v262 稿：重 build/渲染/质检（已完成，8页 audit clean, H=0/S=0）
  - `build_master_asset.py` 三处改：删 `正文｜密排×6` 每列末条悬空尾线（y=366）；删 `封面｜全幅标题` 与正文版式「黄铜引线」（96×2）；`layout_cover_full` rIns -762000→-609600（≈48pt；验收口径：右缘 20px 内无字形残笔，末位数字整字出现在画面内或整字退出）。
  - retro-garage-master 升 v5：`MASTER_RESULT: PASS`，归档 `_history/2026-12-30_retro-garage-master_v5.pptx`，SHA256 `06FDD80909036283A973009666C2311CC579B40E593BFF1EC2D412E434BB5B7A`，库根同步。
  - aesthetic_check：H=0/S=0，8页结构检查通过。
  - 轮三（竖向分布收口，治「重上轻下」）：`锚点`要点2/3 下移（y=268/402，线 258/392，竖线高 328）；`密排`行起 130→190（行距 88 不变）；`留白`主句 190→206（框高 100）、支撑句 360→310；`双栏锚点`整体 +20（数字 136、说明 234、线 266、要点 278、竖线 144/308）。
  - 轮三母版：retro-garage-master 升 v6：`MASTER_RESULT: PASS`，归档 `_history/2026-12-30_retro-garage-master_v6.pptx`，SHA256 `A64716EE3491D40A61514EC24D631B7D645AA11F1CB3BF58C21799DA0C2E7B9B`，库根同步；v262 重 build/渲染：audit clean，aesthetic_check H=0/S=0。
- 轮四（封面返工，v2.6.2）：
  - 撤回出边：「年份整字出画」判定作废（用户不接受封面年份被裁）；封面年份必须整字在页内、距右/下缘 ≥40px。`build_master_asset.py` `layout_cover_full`（poster）去掉 rIns -609600，年份框 (600,300,360,150)→(570,300,360,150)。
  - 新增两个封面版式：`封面｜四缸条`（满版赛车红 `#A8321E` + 128pt 两行标题 + 4 根 40×270 竖条（间距 16pt） + 96pt 年份右对齐 900）与 `封面｜定妆照`（版式级图片底图 `hero_image` + 遮罩 0..600pt（0–53% 实、100% 透明）+ 红条 54×7.5 + 88pt 年份 + 16pt 副题）。新增 helper：`_fill_grad_alpha`、`add_layout_picture`；`shape()` 加 `gradx`；tokens 加 `hero_image`。
  - 关键实测：版式级图形永远在页面图片占位符之下（ztest 实测），所以概念 2 的照片走版式级图片，不走图片占位符。
  - retro-garage-master 升 v7→v8→v9→v10（v7 两段遮罩触发 aesthetic_check 压线/对比度 H；v8 改单条遮罩；v9 撤回出边；v10 四缸条竖条 30→40pt、间距 12→16pt）：当前 v10，`MASTER_RESULT: PASS`，`_history/2026-12-30_retro-garage-master_v10.pptx`，SHA256 `5723C1D88D1CE4245A2E96BB2A19A7DDEC387E58F546B9C7B188745AC3955231`，库根同步哈希一致。
  - 封面样张：`…-cover1.pptx`（四缸条）/ `…-cover2.pptx`（定妆照），P2–P8 像素与 v262 一致；audit clean；aesthetic_check H=0/S=0；渲染 `_work/render_cover1|cover2`。
  - 定稿（用户选概念 1 四缸条）：副题「第一台“超级摩托”」（去掉与年份重复的 1969），竖条 40/16；出稿 `本田CB750经典机车介绍-8页-20261228-v263.pptx`（8 页，audit clean，aesthetic_check H=0/S=0，渲染 `_work/render_v263`）；v263 与 cover1 逐像素比对除 P1（副题）与 P4（表格抗锯齿差异、目视一致）外 P2/P3/P5/P6/P7/P8 一致。
  - creative.md：视觉宪法修订（禁⑥字形不得出页；年份整字在页内 ≥40px；删出边表述）+ 记两个封面概念。

## 2.6.1 / 2026-12-30

**方向卡可验收化 + 海报方向返工（CB750 方向 A）。**

- `references/creative-director.md`：方向卡必带《视觉宪法》（字族与字重阶梯、色板占比 60/30/10、禁用清单：圆角 ≥4pt 卡片 / 投影 / 题材无关圆斑等）；情绪板必须可溯源（URL / 素材 id / 本机路径，或「拟用自产图，待补」）；每个方向写明落点母版，不得落不了地（B/C 改成可执行的新方向：`monochrome-archive` / `showa-poster`，见 `_work/creative.md`）。
- `kernel/qa-check.md` §9 加《视觉宪法》逐项打勾与禁用清单核对（出现禁用元素即使 H/S=0 也不合格）。
- `scripts/build_master_asset.py`：加 `T["poster"]` 分支——`_band` 只留红竖条 + 黄铜标题基线（删整宽细线）；`layout_cover_full` 去柔焦圆斑改 8% 细网格、标题 56pt、年份 96pt + 负 rIns 出边 bleed；`layout_anchor` 右侧 1 拖 2（20pt / 14pt）；`layout_dense` 行距 112→88；`_col`/`layout_two`、`layout_table` 去圆角卡片与投影（硬直角 + 0.75pt 墨线）；新增 `layout_two_anchor`（正文｜双栏锚点，两栏各 52pt 锚点数字）。
- `retro-garage-master` 升 v3（13 版式）：`MASTER_RESULT: PASS`，归档 `_history/2026-12-30_retro-garage-master_v3.pptx`，SHA256 `2C03FDFB7674BE731F601F3D3CD6FFE83B44314524CE70667C6184DB779D3256`；库根同步。
- CB750 返工稿（v261）：按方向卡返工 P1 / P3 右侧 / P4 / P5 / P6 / P7 与页眉；P2 目录、P8 收尾内容未动（页眉随母版变）。`aesthetic_check.py` H=0 / S=0；`audit()` clean；WPS 8 页逐页看过。

## 2.6.0 / 2026-12-30

**创意与去同质化：新增「创意方向」关口（创意总监），母版选择去默认化，封面同母版 2 种构图，正文新增 3 个变体版式，美化 pass 增加正向判据 P1–P4；新母版 `retro-garage-master`（12 版式）。不改 8 类硬闸门。**

### 1. 创意方向关口（创意总监）

- 在场景定义（Step 0 / Gate 0）与选母版之间新增 **Step 0.5 创意方向**：由创意总监（角色见 `references/creative-director.md`，不绑定模型；独立 Bot 或主线换角色皆可）固定交三样：**2–3 个方向卡**（气质一句话 + 每方向 2 张情绪板 + 这册三时刻）、**每个方向的封面概念**（构图草图 + 主色 + 一句主张）、**该方向正文版式变化草案**（锚点 / 密排 / 留白各怎么用）。落 `_work/creative.md`。
- 硬规则：没有方向卡不进母版选择；封面必须从方向卡里选一版出样张；每册相对上一稿至少换一个方向特征（母版 / 封面构图 / 强调色），brief 写一行「本册 vs 上一稿换了什么」；相邻页不得同一版式。
- 落点：`SKILL.md`（流程地图 Step 0.5、创意方向关口）、`references/creative-director.md`（新增）、`kernel/gate-brief.md`、`kernel/gate-sample.md`、`kernel/qa-check.md` §9、`kernel/render-qa.md` §3.2。

### 2. 母版选择去默认化

- 场景定义第 6 维、Gate 1 方向卡、`kernel/masters.md` §1 都不再有「默认 `standard-master`」：先给 **2 个候选母版**（各一句气质）+ 「新建项目专用母版」选项 + 推荐，由用户定，选定写进 `scene.md`。
- 现役四份：`standard-master`（冷白通用）、`charcoal-orange-master`（炭黑橙）、`midcentury-walnut-master`（暖胡桃）、`retro-garage-master`（暖纸 + 赛车红 + 黄铜，复古机械）。
- 落点：`SKILL.md`、`kernel/scene-derivation.md`（第 6 维 + scene.md 模板）、`kernel/masters.md`、`kernel/gate-brief.md`、`kernel/styles/_index.md`、`references/scene-derive.md`。

### 3. 封面分叉与正文版式变体

- `scripts/build_master_asset.py`：新增 4 个变体版式 + `_ensure_layouts()`（默认 11 版式不够时克隆补齐第 12 个）；`TOKENS` 加 `bg1` / `bg2` / `cover_ghost`，`_content_head` / `layout_toc` / `layout_section` 背景改读 token（默认值仍为标准母版冷白，旧调用不受影响）。
  - **封面｜全幅标题**：无图位、深色满幅、强调条 + 大号年份占位；与 `封面`（右图分栏）是同一母版两种构图。
  - **正文｜锚点大数字**：左巨型数字 + 说明，右 3 条支撑要点（细线分隔，无卡片）。
  - **正文｜密排×6**：双列 × 3 条小字号细线列表（编号块 + 底线）。
  - **正文｜留白**：主句 + 一句支撑，呼吸页。
- 新母版 `retro-garage-master`（v1）：`verify_master_inheritance.py` 四项全 PASS（含 WPS 渲染对照：改版式只影响目标页）→ `archive_master.py` 归档到 `_history/2026-12-30_retro-garage-master_v1.pptx` 并登记 INDEX → 库根副本。SHA256 `8A0B8AC59DCD6AB0FE27FA26FD8F04A2CEDC214627B0DDAC855CCA3B5CC6A9DD`。
- 旧三份母版不改视觉、仍 8 版式；变体由新母版承载（要变体走新建或补齐后再用）。

### 4. 美化 pass 正向判据 P1–P4

- `kernel/render-qa.md` 新增 §3.2：**P1 关键数字有层级**（字号或字重 + 强调色）、**P2 单页信息占幅**（内容区横向 ≥60%、纵向 ≥55%；锚点 / 留白页按主张判断）、**P3 留白有意**（不得卡片内文字只占左 40%）、**P4 变化核对**（相对上一稿换≥1 方向特征；相邻页不同版式）。
- `kernel/asset-policy.md` §6 重写为正向要求：先看 P1–P4，再信息重构 / 换版式 → 图 → 图标；停止条件含 P1–P4 打勾。
- `kernel/qa-check.md` 新增 §9 创意与节奏。

### 5. CB750 对照试跑（同题同内容，v2.5.0 旧稿 vs v2.6.0 新流程）

- 旧稿：`<用户>\Downloads\本田CB750经典机车介绍-8页-20261228.pptx`（8 页，standard-master，6 页白底卡片同一构图，P3/P7 同版式）。
- 新稿：`retro-garage-master` + 方向卡 A「复古车库 · 机械海报」（暖纸 / 墨黑 / 赛车红 / 黄铜）+ 封面用变体 `封面｜全幅标题` + 版式序列 封面｜全幅标题 → 目录 → 锚点大数字 → 表格 → 密排×6 → 双栏×4 → 留白 → 收尾（相邻页不同版式）；关键数字加粗 + 赛车红（P1）；`aesthetic_check.py` H=0 / S=0；`audit()` clean；WPS 逐页渲染 8 页看过。
- 对照产物：`<workspace>\cb750-v260\`（pptx、render PNG、creative.md、brief、ledger、delivery、对照表）。

### 6. 改动文件

- 技能：`SKILL.md`、`references/creative-director.md`（新增）、`kernel/scene-derivation.md`、`kernel/gate-brief.md`、`kernel/gate-sample.md`、`kernel/masters.md`、`kernel/render-qa.md`、`kernel/asset-policy.md`、`kernel/qa-check.md`、`kernel/styles/_index.md`、`references/scene-derive.md`、`scripts/build_master_asset.py`、`CHANGELOG.md`；
- 母版库：`DesignAssets\masters\retro-garage-master.pptx`（新增）、`_history/2026-12-30_retro-garage-master_v1.pptx`、`_history/INDEX.md`；
- 改前备份：`~/.agents/skill-backups/ppt-production-20261230-pre-v260`（v2.5.0 全量）。

## 2.5.0 / 2026-12-30

**体验层瘦身：轻量档改走「快路」、宿主适配与验证状态登记、封面 2 方案与项目专用母版常规化。不改 8 类硬闸门、不改母版与配色、不改脚本、不改风格叶子正文。**

### 1. 轻量档 · 快路

- 轻量档开工后**一屏给完**：目的预览 3 行 + 2 张封面小样 + 1 张核心内容页样张（真实素材与文案）+ ≤10 行短文字；用户一次回复同时完成文案签收、方向选择、样张签收；交付前整册贴图仍 1 次。
- 做「预览样张」不算开工做全册；同一处只重贴一次，仍不行回完整档流程。
- **文字标准不降**：数字进台账可溯源、事实核对、标题 / 上屏文案 / 讲稿去 AI 味调整照做；有文本子智能体走 `text-review`，没有则主线按 `references/text-subagent.md` 的提示词自查，并在交付说明标「未用子智能体审校/复核」。
- 两项选择权归用户（执行模型给推荐、写明代价）：**母版**（复用现役母版 / 新建或定制项目专用母版）；**配图**（不用图 / 按方案配图）。
- 落点：`SKILL.md`（签收两档、流程地图）、`kernel/gate-brief.md` §3–4、`kernel/gate-sample.md` §1、`kernel/scene-derivation.md`（第 5 维）。

### 2. 宿主适配与验证状态登记

- **对话内直出**：要用户签收的内容必须直接贴在对话里（图 + ≤10 行短文字），不让用户「打开本地文件看」；文件只留档。
- **宿主能力一行**记进 `scene.md`：能写文件 ✓/✗ · 能跑 python ✓/✗ · 渲染 WPS/Office/无 · 子智能体 有/无 · 交付 pptx/在线幻灯片。
- 无 WPS 的应用型宿主：宿主自带预览截图可作视觉证据，交付说明写「宿主预览，未经真机渲染」，不称已渲染；在线幻灯片交付写明形态差异。
- **交付说明固定第一栏「已核验 / 未核验」**：真机渲染（是 / 否 / 降级）· 结构自检 · 母版体检 · 文本 / 视觉子智能体（做了 / 未做）· 用户看图签收。
- **最低校验集**（任何宿主、单 Agent 都能做）：`audit()` + `aesthetic_check.py` + 逐页看图 + 新建母版时 `verify_master_inheritance.py`；子智能体质检是增强项。
- 落点：`SKILL.md` 新增「快路、宿主与验证（v2.5.0）」、`kernel/toolchain.md` §1 + 新增 §6、`kernel/render-qa.md` §1.2、`kernel/delivery.md` §1/§3/§4、`kernel/qa-check.md` §8、`kernel/scene-derivation.md`。

### 3. 封面与母版

- 样张（含快路首屏）**必须给 2 个封面方案**：同一母版两种构图，或「母版默认封面 + 1 个变体」；只给一种构图不得请求签收。
- **新建项目专用母版**成为常规选项（照旧 `MASTER_RESULT: PASS` → 归档）：复用现役母版（快、省）或为该题新建 / 定制（更贴题、多花时间）由用户定。
- `kernel/styles/_index.md` 表新增「落点母版」列：swiss-minimal / editorial / soft-rounded / data-journalism → `standard-master`；flat-charcoal → `charcoal-orange-master`；dark-tech / blueprint / photo-editorial / ink-wash → 需新建项目母版；并写明选风格前先看落点。
- 落点：`kernel/gate-sample.md` §1、`kernel/styles/_index.md`、`SKILL.md`、`kernel/scene-derivation.md` 第 6 维。

### 4. 验证

- 文档一致性自查：`SKILL.md` 流程地图 / 快路 / 宿主与验证 / 版本段；`gate-brief.md` §3–4；`gate-sample.md` §1–2；`render-qa.md` §1.2；`delivery.md`；`toolchain.md` §1/§6；`scene-derivation.md`；`styles/_index.md`；`qa-check.md` §8。
- 未改脚本（`scripts/` 10 个文件 = 9 个脚本 + `image_slots.example.json`，哈希不变），未改母版与母版库，未改 `kernel/styles/*.md` 9 个叶子正文。
- 纸面走查：按新流程重放 2026-12-28 本田 CB750（带技能，停在 Gate 1 文字签收）与 2026-12-29 豆包工作无技能（一轮成稿）两次记录——前者在新流程下首屏即给「目的预览 + 2 封面小样 + 1 正文样张」，不再先出文字墙。

### 5. 改动文件

- 技能：`SKILL.md`、`kernel/gate-brief.md`、`kernel/gate-sample.md`、`kernel/render-qa.md`、`kernel/delivery.md`、`kernel/toolchain.md`、`kernel/scene-derivation.md`、`kernel/qa-check.md`、`kernel/styles/_index.md`、`references/scene-derive.md`、`CHANGELOG.md`；
- 发布包：`share/ppt-production/` 同步、`share/agents/scene-derive/agent.md` 同步一句快路说明、`README.md` 同步到 v2.5.0、新增 `MANIFEST-v2.5.0.txt`（移除 v2.4.1 清单）。
- 改前备份：`~/.agents/skill-backups/ppt-production-20261230-pre-v250`（v2.4.1 全量）。

## 2.4.1 / 2026-12-28

**炭黑橙母版目录号调深一档并归档 v4（对比度达标）；文档同步；README 补「来源与背景」。不改 8 类硬闸门、不改其他强调色。**

### 1. charcoal-orange-master 升 v4

- 「目录」版式 6 个目录号占位符（idx 10–15）前景色 `#FF6A3D` → **`#F4501F`**，字号 20pt 不变。
- 色值依据（20pt 大字口径 WCAG ≥3:1，背景取目录版式渐变的两端）：

| 色值 | 色相 / 亮度 / 饱和 | 压白 `#FFFFFF` | 压版式底 `#F4F6F8` |
|---|---|---|---|
| `#FF6A3D`（v3 及以前） | 13.9° / 0.620 / 1.000 | 2.85:1 | 2.63:1 |
| `#F4501F`（v4） | 13.8° / 0.539 / 0.906 | **3.49:1** | **3.22:1** |

- 只改目录号前景色；封面强调条、标题色标、标题强调线、页脚基线仍用活力橙 `#FF6A3D`，版式名与占位符 idx 不变。
- 流程：从 `_history` 的 v3 重跑 `tools/fix_toc_orange_v241.py` → `verify_master_inheritance.py` 打印 `MASTER_RESULT: PASS` → `archive_master.py --slug charcoal-orange-master --version 4` 归档（v3 保留为历史版本）→ 更新库根与 `_history/INDEX.md`。库根文件与 `_history/2026-12-28_charcoal-orange-master_v4.pptx` SHA256 一致：`19FC96BEFD71AE00FC13151C97C8A0AE63C1CAA746A60A3145CC7B8DBBE97BDB`。

### 2. 验证

- 目录页探针稿（封面 + 目录 + 章节页 + 正文页，用 v4 母版重建）**不加** `--allow-low-contrast`：**H=0 / S=1**（唯一 S 是探针稿自己写的 14 字封面标题 96.9%），对比度命中 0 处，退出码 0。
- WPS 1920×1080 渲染目录页并实际看过：01–04 目录号清晰可读，与标题色标 / 强调线观感一致。
- 三份母版体检均 `MASTER_RESULT: PASS`；`aesthetic_check.py selftest` → `SELFTEST_RESULT: PASS`。

### 3. 文档

- `kernel/masters.md`：母版表补 v4 与目录号色值，「已知设计色」改为「v2.4.1 已解决」。
- `kernel/render-qa.md`：`--allow-low-contrast` 保留为通用开关，说明改为「现役三份母版已不需要它」。
- `README.md`：新增「来源与背景」一节，版本与清单同步到 v2.4.1。

### 4. 改动文件

- 母版库：新增 `_history/2026-12-28_charcoal-orange-master_v4.pptx`、更新 `INDEX.md` 与库根 `charcoal-orange-master.pptx`；
- 技能：`SKILL.md`（v2.4.1）、`kernel/masters.md`、`kernel/render-qa.md`、`CHANGELOG.md`；
- 共享包：`share/` 重新同步，新增 `MANIFEST-v2.4.1.txt`、移除 `MANIFEST-v2.4.0.txt`，打包 `ppt-production-v2.4.1-github.zip`（v2.4.0 的 zip 留在任务目录作历史）。

## 2.4.0 / 2026-12-27

**把《PPT 跨 Agent 成品对比分析》（2026-12-27）§8 的 13 条质量意见全部落地：8 条马上改 + 5 条观察项按低风险方式落地（文档提醒 / 安全 helper，不升硬闸门）。`aesthetic_check.py` 新增 5 类检查；三份现役母版升 v3 并归档；`deck_builder.table()` 加行高上限 helper。不改 8 类硬闸门、不改母版配色与风格身份。**

### 1. 13 条建议的落点

| # | 建议 | 落地方式 | 落点 |
|---|---|---|---|
| 1 | 文字墨迹 vs 图形边线 | 新检查：墨迹跨容器边线或距边线 <1pt 记 H；容器外 1–6pt 记 S。容器 = 版式 / 母版 / 页面上带填充或描边的矩形类几何（面积 >8000pt²、占页面 <60%、短边 ≥20pt、填充透明度 ≥50%），排除 `fig|` 前缀、椭圆光斑、细线 | `scripts/aesthetic_check.py` |
| 2 | 文本框宽度余量 | 新检查：估算宽 / 可用宽 ≥95% 记 S；≥100% 且 ≤115%（本该一行却刚好溢出）记 H | 同上 |
| 3 | 表格行高密度 | 新检查：数据行 >60pt 且单元格约 1 行记 S；>80pt 记 H（表头行不判） | 同上 |
| 4 | 跨页元素位置一致性 | 新检查：页码 / 页脚与全册多数页位置差 >20pt 记 S | 同上 |
| 5 | 对比度 | 新检查：WCAG <3:1 记 H、<4.5:1 记 S（≥18pt 或 ≥14pt 加粗按大字口径只判 <3:1）；压图 / 颜色未解析标「未判」 | 同上 |
| 6 | 修 `build_master_asset.py` 三处母版缺陷 | 表注 15pt 高 / 9pt 字 + 卡片 352pt（墨迹距卡片下沿 6.5pt）；封面标题 36pt + 520pt 框（13 字 90.0%）；收尾页页码 / 页脚与正文页对齐并补深色页脚带 | `scripts/build_master_asset.py`、`kernel/masters.md` |
| 7 | 技能文本补 H 级判据 | §3 的 H / S 表补 5 类新判据与阈值，并写明「`aesthetic_check.py` 报 0 ≠ 视觉通过」 | `kernel/render-qa.md`、`kernel/qa-check.md` |
| 8 | 封面 / 收尾页右侧空档 | 图片位被 prune 时用信息元素（年份数字 / 关键结论）填充或改版式，不留 40% 空白 | `kernel/composition.md` §5 |
| 9 | 表格行高按内容自适应（观察） | **不改默认行为**；新增安全 helper `Deck.table(..., max_row_h=44, valign="middle")`，行数少时按自然高度摆放，不把行拉满内容区 | `scripts/deck_builder.py`、`kernel/qa-check.md` |
| 10 | 图示节点编号体系（观察） | 写进写作与视觉意图：同一张图示只留一套序号，编号与阶段一一对应 | `kernel/writing-core.md`、`kernel/visual-intent.md` |
| 11 | 封面图分辨率下限（观察） | 软约束：封面图有效分辨率 ≥150 dpi，不足写进交付说明，不设硬闸门 | `kernel/render-qa.md` §5.1 |
| 12 | 样张连号（观察） | 样张眉标必须连号（01 / 02 / 03），缺号先补齐再贴图 | `kernel/gate-sample.md` |
| 13 | 估算器与 WPS 约 1% 偏差（观察） | 文档注明：估算偏保守（比 WPS 实际排版宽约 1%），宁可误报不漏报，别把误报当硬伤 | `kernel/render-qa.md` §5 |

### 2. `scripts/aesthetic_check.py`（本次主要改动）

- 新增 5 类检查（见上表 1–5），全部接入既有 `add()` / H·S 汇总 / 退出码 / `--json`；汇总行多打一行「v2.4.0 新增检查命中：压边线 N · 宽度余量 N · 表格行高 N · 跨页位置 N · 对比度 N」。
- 顺带修正的内核：`resolve_bodypr()`（内边距 / anchor 走版式继承——WPS 12.1 实测占位符 bodyPr 继承版式，版式 `lIns=0` 时页面文字贴框左缘，不吃默认 7.2pt）、`estimate_ink()`（按字体 ascent + CJK 字面 0.88 / 0.12em 估墨迹）、`para_runs()` + `_RunShim`（把 `a:fld` 页码域纳入字号 / 颜色 / 墨迹检查）、`collect_bg_layers()` / `bg_for_ink()` / `_fill_hex_any()`。
- 新增 `selftest` 子命令：现造问题样张 + 干净样张（临时目录，跑完即删），打印 `SELFTEST_RESULT: PASS`。
- 新增 `--allow-low-contrast <HEX[,HEX]>`：母版自带设计色低于 WCAG 时放行（只计数、打印放行处数，不计入 H/S）。起因：炭黑橙母版的目录号 `#FF6A3D` 20pt 压白底 = 2.85:1，按「不改配色」未调色，用这份母版做目录页时不加开关会报 4 条 H。**（历史记录：v2.4.1 已把该色值调深到 `#F4501F` 并归档 v4，现役母版不再需要这个开关；开关本身保留。）**

### 3. 母版：三份现役母版升 v3（`tools/fix_masters_v240.py`）

| 母版 | 改动 | 未改的部分与理由 |
|---|---|---|
| standard-master | 封面标题 40→36pt、框 500→520pt；表注 10pt 高 / 8pt 字 → 15pt 高 / 9pt 字，内容区卡片 364→352pt；收尾页页码 / 页脚与正文页对齐（856 / 496），收尾图与分栏线裁到 486 并补深色页脚带 | — |
| charcoal-orange-master | 封面标题 46→36pt（框已 520pt）；收尾页页码 / 页脚与正文页对齐（856 / 498），收尾图与分栏线裁到 486 并补深色页脚带 | 表注原已合规（卡片下沿 436、框 448–470、11pt） |
| midcentury-walnut-master | 封面标题 38→36pt、框 500→520pt；表注框顶 469→460、内容区卡片 364→352pt；收尾页页码 / 页脚与正文页对齐（856 / 496），收尾图与分栏线裁到 486 并补深色页脚带 | — |

三份都从 `_history` 的 v1 重新跑一遍修复脚本（可复现），`verify_master_inheritance.py` 打印 `MASTER_RESULT: PASS`（WPS 渲染对照，「改版式只影响目标页」成立）→ `archive_master.py` 归档 v3（同日 v2 保留为历史版本）→ 更新库根可用母版与 `_history/INDEX.md`。库根文件与归档副本 SHA256 一致：

| 归档文件 | SHA256 |
|---|---|
| `2026-12-27_standard-master_v3.pptx` | `8C06326773E987279F73342A51B3EAC6D1B3EFCEA7D5E887B0E4C0503EDE1839` |
| `2026-12-27_charcoal-orange-master_v3.pptx` | `3D8670B805070DB99058E17EDB4AC337393AD4D7880B5F891EBE09085E011E59` |
| `2026-12-27_midcentury-walnut-master_v3.pptx` | `01D7BF582712FC4D2350D580CA1A7D320101C4325A0FAB56C1C0DDBD100EEAFE` |

### 4. 验证

- `python scripts/aesthetic_check.py selftest` → `SELFTEST_RESULT: PASS`（问题样张命中全部 5 类；干净样张 H=0）。
- 修改前后样张（封面 13 字标题 + 表格页 + 正文页 + 收尾页，各 4 页；before = v1 母版 + v2.3.1 `deck_builder`，after = v3 母版 + v2.4.0 `deck_builder`）：

| 母版 | before | after |
|---|---|---|
| standard-master | H=6 / S=3（宽度零余量、孤字末行、表注贴边线、表格行高过大 ×4、跨页位置、表格占比） | **H=0 / S=0** |
| charcoal-orange-master | H=2 / S=5 | **H=0 / S=0** |
| midcentury-walnut-master | H=4 / S=4 | **H=0 / S=0** |

- 两份真实问题稿复核（只读）：`个人年度总结-workbuddy.pptx` H=5 / S=3（表注压边线 0.2pt、表格行高 86pt ×3、P5 页码对比度 2.41:1、跨页位置、宽度余量 ×2）；`中古风软装-5页-2026-12-27.pptx` H=5 / S=6（表注距卡片下沿 3.5pt、表格行高 80.5pt ×4、P4 白字压 #C48A5B = 2.94:1 等）——新检查能报出旧版报 0 的问题。
- 6 份样张均经 WPS 1920×1080 逐页渲染并逐页看过（封面标题不再折行、表格行高收紧、收尾页页码与正文页同位）。
- 目录页对比度探针（三份母版各建一份「封面 + 目录 + 章节页 + 正文页」）：standard H=0 / S=5（目录号 3.32:1 判 S）；midcentury H=0 / S=1；charcoal-orange 不加开关 H=4 / S=1，加 `--allow-low-contrast FF6A3D` 后 H=0 / S=1（放行 4 处）。**（历史记录：v2.4.1 修色后 charcoal-orange 不加开关即 H=0 / S=1。）**
- 三份母版 `MASTER_RESULT: PASS`；归档副本与库根文件哈希一致。

### 5. 改动文件

- 脚本：`scripts/aesthetic_check.py`（5 类检查 + selftest + 内核修正）、`scripts/build_master_asset.py`（表注 / 封面标题 / 收尾页）、`scripts/deck_builder.py`（`table()` 加 `max_row_h` / `valign`）、`scripts/archive_master.py`（默认母版库改 `~/DesignAssets/masters`，本机解析结果不变）；
- 文档：`SKILL.md`（v2.4.0）、`kernel/render-qa.md`、`kernel/qa-check.md`、`kernel/masters.md`、`kernel/composition.md`、`kernel/writing-core.md`、`kernel/visual-intent.md`、`kernel/gate-sample.md`、`CHANGELOG.md`；
- 母版库：三份现役母版升 v3，`_history` 增 3 个 v3 归档、`INDEX.md` 更新；
- 脱敏：技能文档与脚本不再写死本机个人路径，统一写 `~/DesignAssets/masters`（Windows 即 `C:\Users\<用户名>\DesignAssets\masters`），允许 `PPT_MASTER_LIBRARY` / `--library` 覆盖；本机运行行为不变。

## 2.3.1 / 2026-12-27

**母版保存升级为跨 Agent 的强制规则：唯一母版库 + `_history` 历次归档 + `INDEX.md` 清单 + 现场体检闸门脚本 `archive_master.py`；三份现役母版完成基线归档。不改母版视觉，不改 8 类硬闸门，不实施对比报告里的 8 条质量闸门建议。**

用户 2026-12-27 原话（要点）：「技能中有规定历次生成母版的保存位置吗，我希望用着技能的时候，不论什么 agent 平台，都能讲历次母版保存在指定地方，以便复用」「封面的风格都是一致，是有做硬性规定了吗？」

### 1. 唯一母版库与历次版本归档（强制，跨 Agent）

- **唯一母版库**：`~/DesignAssets/masters\`；**历次版本归档目录**：`~/DesignAssets/masters\_history\`；**索引清单**：`~/DesignAssets/masters\_history\INDEX.md`（日期、母版名 / 版本、源项目 / 来源、改动摘要、验收入口、状态、文件、SHA256）。
- **强制四步**：建 / 改母版（可在项目 `_work\master` / `ppt-master-out` 工作）→ `verify_master_inheritance.py` 打印 `MASTER_RESULT: PASS` → `scripts/archive_master.py` 现场再体检一次、PASS 后复制进 `_history\YYYY-MM-DD_<slug>_vN.pptx`（**永不覆盖**，同名同版本内容不同则拒绝并退出）并更新 `INDEX.md`（旧「当前版本」改「历史版本」、新行标「当前版本」）→ 更新库根可用母版与 `masters.md` §1 表。
- **不能只留在项目里**：即使先用 `_work\master` 工作副本，也必须归档；不允许母版唯一副本留在某个事项 artifacts、Agent 工作目录或临时目录。
- **跨平台 / 跨 Agent**：只认绝对库路径，不依赖某个 Agent 平台的 skill 相对路径或临时目录；宿主系统没有该路径（非本机 / 远程容器 / 其他 OS）时先停下向用户确认映射或设置，**不得静默写到别处**；可选环境变量 `PPT_MASTER_LIBRARY` 须用户同意后才可用，库不存在时脚本直接退出、不写入。
- 新增脚本 `scripts/archive_master.py`（本次唯一脚本改动）。

### 2. 现有三份母版基线归档（未改母版文件本身）

| 归档文件（`_history\`） | 母版 | 来源 / 摘要 | SHA256 |
|---|---|---|---|
| `2026-12-26_standard-master_v1.pptx` | standard-master v1（当前版本） | 标准母版入库 + v2.3.0 字体与标题区修复 | `0CFC9AE01DC1F7F1DA9AF6B18548E9AFA982AD5F334E7A9D87A01197BB0AA742` |
| `2026-12-26_charcoal-orange-master_v1.pptx` | charcoal-orange-master v1（当前版本） | 新母版入库 + v2.3.0 字体与标题区修复 | `68303B79F8C814EB1755C23A2E4E30B0E9E57631EBC7DBA20FADC596D73E04F4` |
| `2026-12-27_midcentury-walnut-master_v1.pptx` | midcentury-walnut-master v1（当前版本） | 中古风软装项目定制入库 | `2393AD656B13A9C9F67B7B805336FB4827916ABC936F3E0DEDFBCFC767D0BA3C` |

三份归档副本与库根现役文件逐字节一致（哈希相同）；`clinical-blue-white.pptx` / `academic-ink.pptx` 为 `MASTER_RESULT: FAIL` 的旧稿，不作母版、不归档。

### 3. 文档表述澄清

- **封面**：技能从未规定「全技能只允许一种封面」。在 `SKILL.md`、`kernel/masters.md` §1、`kernel/master-first.md` §7 写清：硬规则是「母版优先 / 版式继承」，视觉来自所选母版 + 本次场景定义（方向卡 / 配图方案）；不同母版封面本来就不同，同一母版下也可按方向卡换配图，不存在统一封面模板。
- 同步修正遗留表述：`masters.md` 「两份并存」→「三份并存」并补 `midcentury-walnut-master` 的场景选择；`master-first.md` §7「现役两份母版」→ 三份；`scene-derivation.md` 第 6 维补中古 / 暖木取 `midcentury-walnut-master`；`delivery.md` 母版交付项补归档步骤。

### 改动文件

- 技能：`SKILL.md`（v2.3.1）、`kernel/masters.md`（唯一库 + §1.1 归档规则 + 封面澄清 + 三份并存）、`kernel/master-first.md`（脚本清单、§7 三份与封面说明、§9 归档步骤、新增 §12）、`kernel/delivery.md`、`kernel/scene-derivation.md`、`CHANGELOG.md`、新增 `scripts/archive_master.py`；
- 母版库：新建 `~/DesignAssets/masters\_history\`（`INDEX.md` + 3 个基线归档文件）；**未修改** `masters\*.pptx` 任何现役文件；
- 共享包：`share/ppt-production/` 镜像与 `MANIFEST-v2.3.1.txt` 同步（同步脚本在执行记录里）。

### 验证

- 三份母版分别经 `archive_master.py` 现场体检（`verify_master_inheritance.py`，WPS 渲染对照）打印 `MASTER_RESULT: PASS` 后才归档；归档副本 SHA256 与库根现役文件逐一相等（见上表）；
- 归档脚本在临时目录测过：首次归档、同哈希幂等不重复、同名不同内容拒绝覆盖（非零退出）、新版本把旧「当前版本」改为「历史版本」、库路径不存在时直接退出不写入；
- 现役三份母版文件未改动（改动前后哈希一致）；未 push、未执行对比报告的 8 条闸门改动。

## 2.3.0 / 2026-12-26

**优先级统一为「用户当次要求 > 场景定义；场景定义不得放宽硬闸门」；签收分轻量档 / 完整档；渲染核对改为「用什么应用做就用什么核对」；两份现役母版改 Noto Sans SC + Times New Roman 并重做正文页标题区；配图改为方案阶段的可选美学项。**

用户 2026-12-26 20:53 逐条决定（原话）：

- 「这个确实冗余了，你再自检下，然后按你推荐来」（签收链瘦身）
- 「用什么应用做，就用什么核对吧」（渲染核对口径）
- 「直接可以修了，而且其实我现在觉得两个旧模板有点不好看了，我现在觉得正文页的标题区域大色块很占地方」（母版字体 + 正文页标题区）
- 「配图是为了美观，可以在制定方案时就定下，不要硬性规定，更要避免矛盾出错」（配图政策）

### 1. 优先级矛盾修平

旧版一句「硬闸门 > 场景定义 > 用户 brief」，后面又写「与用户当次要求冲突时以用户为准」，两处打架。现在统一为：

- **用户当次要求最大**：用户明确说的口径、档位、要省或要加的步骤，直接执行；
- **场景定义不得放宽任何硬闸门**，也不得替用户新增要求；
- **用户主动放宽某条闸门**时照做，并在 `scene.md` 记一行「用户放宽：<哪条闸门> · <原话> · <日期>」；用户没明说就按闸门原值；
- 场景定义与用户要求冲突时以用户为准，冲突写进 `scene.md`。

同步修掉同义矛盾：`kernel/scene-derivation.md` 头部、`references/scene-derive.md` 与 `agents/scene-derive/agent.md`（技能副本、共享包、已注册 Agent 三处一致）里「题目要求与硬闸门冲突时按硬闸门取值」的旧表述。

### 2. 签收链瘦身：轻量档 / 完整档

通读 gate-brief / gate-sample / render-qa / delivery / qa-check 后，全部用户签收点共 4 个：文案、方向、样张、交付前整册贴图。现在按档位合并：

| 档位 | 什么时候用 | 签收点 |
|---|---|---|
| 轻量档 | 自用 / 内部小范围 / 过程稿 | 文案 1 次（可并入 brief 那一轮）+ 样张与方向合并 1 次 + 交付前整册贴图 1 次 |
| 完整档 | 对外 / 正式 / 评审 / 发给外部 | 文案 + 方向 + 样张 + 交付前整册贴图 |

两档都保留「用户确实看过文案、确实看过图」这个实质；轻量档只合并重复确认，不取消任何一次看图、不跳过文案签收。拿不准取完整档。档位由 `scene.md` 第 5 维选，定义在 `kernel/gate-brief.md` §3。

### 3. 渲染核对：用什么应用做，就用什么应用核对

- 硬闸门 3、`render-qa.md` §1/§1.1、`qa-check.md` §6、`delivery.md` §3/§4、`master-first.md` §0/§6.3/§9、`toolchain.md` §3 全部改成：用 WPS 制作就只用 WPS 渲染核对，用 Office 制作才用 Office；
- 删掉「收件人用 MS Office 时交付前必须再导一遍做跨软件对照」这类强制措辞，只留一句可选提醒（收件人明确用 Office 打开时可自行加一次 `--engine office`）；
- WPS 与 Office 的渲染差异（渐变方向等）保留为**实测记录**，不是必做项。

### 4. 两份旧母版：字体 + 正文页标题区重做

对象：`~/DesignAssets/masters\standard-master.pptx` 与 `charcoal-orange-master.pptx`（在原文件上修复，未重跑 `build_master_asset.py`、未换色板、未改版式名与占位符 idx）。

- **字体**：`ppt/theme/theme1.xml` 的 `majorFont` / `minorFont` 改为 `latin = Times New Roman`、`ea = Noto Sans SC`；母版与版式里全部 run 级 `a:ea` 由微软雅黑改为 Noto Sans SC（每份 80 处），包内微软雅黑残留 0 处；
- **正文页标题区**：目录 + 正文｜要点×5 / 双栏×4 / 表格 / 图示 五个版式删掉整幅页眉色块（standard：960×92 渐变带 + 3 枚点缀圆；charcoal：960×104 渐变块 + 橙色斜切块），改成「标题色标 + 细线 + 短强调线 + 留白」，标题与眉标改深色字（standard 标题 `#0B3C6E` / 眉标 `#5B6B7B`；charcoal 标题 `#14171C` / 眉标 `#5B6472`）；
- 内容区几何、占位符 idx、页脚与页码全部不变，`deck_builder` / `figure_builder` 消费侧不受影响；
- `scripts/build_master_asset.py` 的默认版式同步改成同样的轻标题区（本次唯一的脚本逻辑改动），新母版不会再出现整幅页眉色块；
- 登记同步：`kernel/masters.md`（字体、标题区、生成方式、体检日期）、`kernel/master-first.md` §2/§6.1/§6.3/§7/§9。

### 5. 配图政策：美学项，不是硬规矩

- `kernel/asset-policy.md` 重写：是否用图、用几张、什么类型在**方案阶段**（scene + 方向卡）作为可选美学项定下，也可以定「不用图」；**去掉「必须先查现成图再自绘」的强制链条**与「确实找不到」三条判据；素材库仍可查，查不到不是阻塞；
- 新增硬要求：**AI 自绘 / 生成的图不得带文字**（不烧字 PNG），与硬闸门 6 对齐，避免「配图政策」和「原生可编辑图形」互相打架；带字的示意图用原生形状组合画；
- 用外部图时**保留**许可与署名检查、本地化入库、不伪造实拍 / 人物 / 数据；
- 同步：`SKILL.md` 硬闸门 7 改为「配图与许可」、流程地图 Gate 3.5、`kernel/image-slots.md`、`kernel/qa-check.md` §4、`kernel/toolchain.md` 出图角色、`kernel/composition.md` §4、`kernel/visual-intent.md` §5、scene-derive 提示词。

### 改动文件

- 规则：`SKILL.md`（v2.3.0）、`kernel/gate-brief.md`、`kernel/gate-sample.md`、`kernel/render-qa.md`、`kernel/delivery.md`、`kernel/qa-check.md`、`kernel/asset-policy.md`、`kernel/image-slots.md`、`kernel/master-first.md`、`kernel/masters.md`、`kernel/toolchain.md`、`kernel/scene-derivation.md`、`kernel/composition.md`、`kernel/visual-intent.md`、`references/scene-derive.md`；
- 脚本：仅 `scripts/build_master_asset.py`（默认标题区改轻标题区）；`aesthetic_check.py`、`render_pptx_wps.py`、`render_pptx.ps1`、`deck_builder.py`、`figure_builder.py`、`verify_master_inheritance.py`、`check_notes.py` 未动；
- 技能外同源文件：`~/.minimax/agents/scene-derive/agent.md` 与共享包 `share/agents/scene-derive/agent.md`（与 `references/scene-derive.md` 保持正文一致）；
- 母版：`DesignAssets\masters\standard-master.pptx`、`charcoal-orange-master.pptx`。

### 备份

事项 artifacts `238184dd-PPT-技能-v2-3-流程瘦身与母版重做\` 下：

- `ppt-production-v2.2.2-2026-12-26.zip`（技能目录 46 个文件）
- `share-v2.2.2-2026-12-26.zip`（共享包 55 个文件）
- `masters-v2.2.2-2026-12-26.zip`（两份旧母版）
- `backup-manifest-v2.2.2.txt`（逐文件 SHA256；三个 zip 的条目已逐一回验）

### 验证

- `python scripts/verify_master_inheritance.py`：修后的 standard-master、charcoal-orange-master、以及 `build_master_asset.py` 默认产出的新母版，三份都打印 `MASTER_RESULT: PASS`（四道检查全 PASS，渲染对照走 WPS）；
- 字体复核：两份母版 `theme1.xml` 的 major/minor 均为 `Times New Roman / Noto Sans SC`，包内微软雅黑 0 处；本机已安装 Noto Sans SC，WPS 渲染无回落；
- 样张：两份母版各建一份 3 页正文稿（要点×5 / 双栏×4 / 表格），用 WPS 渲染成 PNG，与改前同内容样张放在一起对照（`test/standard-new`、`test/standard-old`、`test/charcoal-new`、`test/charcoal-old`）；
- 共享包：`share/ppt-production/` 与技能目录逐文件哈希一致，`MANIFEST-v2.3.0.txt` 已生成并回验，旧 `MANIFEST-v2.2.2.txt` 已删除；
- 未 push、未 git init、未动无关文件。

## 2.2.2 / 2026-12-26

**内容性图示默认改原生形状组合；SmartArt 降为可选补充。WPS 默认宿主与渲染闸门不变。**

用户 2026-12-26 20:05 原话：「如果 smart art 调用但不能设置字体的话，不如用原生图形自己组合」。

### 原则

- **默认**：流程 / 结构 / 时间线 / 多节点关系等内容性图示用原生形状组合（`scripts/figure_builder.py` 或自写原生形状），字体、颜色、节点数、间距全可控；
- **SmartArt = 可选补充**：只在 ① 用户明确要求，或 ② 需要快速原型且该版式默认节点数刚好合适时用；
- **用 SmartArt 前**：必须先把主题字体（`majorFont` / `minorFont` 的 `latin` / `ea`）改成 **Noto Sans SC** / Times New Roman——SmartArt 文字只随主题字体，run 级声明不生效、`audit()` 也扫不到；
- **用 SmartArt 后**：交付说明写明哪一页用了哪个版式，以及版式限制（节点数为版式默认、配色走主题色板、MS Office 侧只读不可改）；
- 仍禁止烧字 PNG；图里的字必须能点开改。

理由：实测 SmartArt 的字体、配色、节点数都不受控（见 2.2.1 的实测边界），而这几项正是母版 token 与硬闸门 4（中文字体 run 级声明）要管的东西；原生形状组合没有这些限制。

### 改动文件

- `SKILL.md`：版本 v2.2.2；硬闸门 6 改为「默认用原生形状组合，SmartArt 可选补充」；宿主默认段原样保留，另加「图示默认原生形状」段；版本段更新。
- `kernel/master-first.md` §6：§6.1 由「优先用宿主的原生图形库」改为「默认：原生形状组合（首选）」，SmartArt 降为表里最后一行「可选补充，不是默认」，并补自写原生形状组合的四条口径；§6.2 由「智能图形实测边界」改为「可选补充：智能图形（SmartArt）」，加两个使用条件、用前必做、用后必写；实测边界原样保留。
- `kernel/render-qa.md` §1.1：SmartArt 条目改为「若使用」，补「用了 SmartArt 的页要额外核对主题字体」。
- `kernel/qa-check.md`：§6 把「SmartArt 文字只受主题字体控制」从 WPS 额外核对项里拆出来，改成独立的「若使用了 SmartArt」检查项；§7 两条改为「默认走原生形状组合 + 若使用则确认触发条件」。
- `kernel/delivery.md` §4：SmartArt 使用情况改为「仅在使用时写」。
- 未改：`scripts/*`（脚本逻辑全部未动）、`kernel/master-notes.md`、`kernel/toolchain.md`（WPS COM 实查表是能力参考，不是推荐）、`cases/`、`references/`、三个 `agent.md`。

### 验证

- 本次只改规则文档、未动脚本：7 个脚本 `py_compile` 全部 rc=0；`SKILL.md` 读回确认版本 v2.2.2、硬闸门 6 为「默认用原生形状组合」、宿主默认段仍写 WPS。
- 未做：未重跑渲染 / 母版体检 / SmartArt 样例（v2.2.1 已实测，本次未动脚本与调用链）。

### 备份与回滚（改动前 v2.2.1）

- 技能目录 zip：`ppt-production-v2.2.1-2026-12-26.zip`（46 个文件，161,045 字节，SHA256 `A60BC2216FED6BDA21FFA00CD9DBF3373F679DC1B03BF8AE36CDA6C32C7C7814`；zip 逐条目哈希 46/46 一致）。
- 共享包 zip：`share-v2.2.1-2026-12-26.zip`（55 个文件，193,031 字节，SHA256 `F69ABCD753FEE2A436951567BCA4F5D67C361EED0849E66DAA8AA1C1536C248E`；55/55 一致）。
- 逐文件清单：`backup-manifest-v2.2.1.txt`（11,139 字节，SHA256 `D8DD1608EFDA3BA4523B2F4F302248860323F0D758FFE51433DF6BF20B078F89`）。
- 回滚：删技能目录后解压技能 zip（arc 前缀 `ppt-production/`）；`share\` 用共享包 zip 解压覆盖。

### 遗留

- v2.2.1 的遗留全部保留（母版仍写微软雅黑、未写主题字体改写脚本、WPS 自动化有可见窗口、未在真实项目跑完整 Gate 0–5 等）。
- 技能**没有**提供「把主题字体改成 Noto Sans SC」的脚本——用 SmartArt 前需要项目侧自己改 `theme1.xml` 的 `majorFont` / `minorFont`。

---
## 2.2.1 / 2026-12-26

**宿主默认从 MS Office 改为 WPS 演示；原生图形闸门扩展到图表与智能图形（SmartArt）。**

用户 2026-12-26 原话：「office 和 wps 都有原生的图形库，智能图形这些，我希望能用自己用到这些，而且有些本地端是没有 office 的，而是用 wps」；随后补定：「我最近喜欢用 WPS」——本机默认走 WPS，MS Office 只作跨软件核对或用户指定时的备选。

### 核实到的能力（2026-12-26 实测，脚本与样例在本任务 `tests/`）

| 项 | 结论 |
|---|---|
| MS Office | 已装 `C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE`（16.0.20326.20158） |
| WPS | 用户级安装 `C:\Users\<用户名>\AppData\Local\Kingsoft\WPS Office\12.1.0.30323\office6\wpp.exe`；COM `Version` 12.0 / `Build` 12.1.0.30323；ProgID `KWPP.Application` |
| WPS MCP | 已连接（`wps_common_ping` = pong）。有 `wps_ppt_add_shape` / `add_textbox` / `add_chart` / `insert_ppt_chart` / `export_slide_as_image` / `create_flow_chart` / `create_org_chart` / `get_slide_master` / `add_master_element`；**没有 SmartArt 插入工具** |
| WPS COM 渲染 | `pres.Export(dir,"PNG",1280,720)` 与 `Slides(i).Export` 均 OK；`SaveAs(path,32)` 导出 PDF OK |
| WPS COM 母版 | `ApplyTemplate` ✅ 识别 8 个命名版式；`CustomLayouts.Add(12)` ✅ 11→12；`AddPlaceholder` 仍 E_FAIL |
| WPS SmartArt | ✅ 真 OOXML 图示（`ppt/diagrams/*` + `dgm:relIds`），134 个中文版式，可插入 / 改字 / 改名；❌ 不能加节点、不能设配色与快速样式 |
| MS Office SmartArt | ❌ `Application.SmartArtLayouts` 三种取法都报 `Object does not exist`；能打开并渲染 WPS 的 SmartArt，但改节点文字 E_FAIL |
| python-pptx 1.0.2 | ❌ 无 SmartArt 创建 / 编辑 API（SmartArt 的 `shape_type` 返回 None）；✅ 往返保存零丢件 |
| WPS 自动化窗口 | ❌ 不是无窗口：`/Automation` 拉起可见 `PP11FrameClass`（标题「WPS 演示」），`app.Visible` 不能设为 False |
| 渲染一致性 | 同一份 3 页稿两引擎各导一遍：字体一致无回落；**深色版式线性渐变两边不同**（Office 有斜向亮带，WPS 更平，差异像素 82–85%）；浅色正文页视觉一致（差异 18.7%） |
| WPS 默认主题字体 | `Arial + 微软雅黑`（`<a:fontScheme name="WPS">`）→ 用 WPS 建稿必须先改主题字体 |

### 改动文件

- 新增 `scripts/render_pptx_wps.py`：WPS 默认渲染（`/Automation` + ROT + `app.Path` 校验；导出逐页 PNG 并统一改名 `slide-01.png`；可选 `--pdf`）；`--engine office` 内部调 `render_pptx.ps1`。
- 改 `scripts/verify_master_inheritance.py`：渲染器改为 `PPT_RENDER_ENGINE`（auto / wps / office），默认先 WPS 再 office-mcp；「渲染器为正版 Office」判据改为「渲染器是声明的宿主（wps 或 office）」。
- 改 `scripts/render_pptx.ps1`：只改头部注释，标明它现在是 Office 跨软件核对路径（保持 ASCII-only）。
- 改 `SKILL.md`：版本 v2.2.1；硬闸门 3 改宿主无关（默认 WPS）；硬闸门 6 扩展到原生形状 / 图表 / 智能图形；闸门表后加「宿主默认 WPS」段；文件地图补 `render_pptx_wps.py`。
- 改 `kernel/render-qa.md`：§1 重写为宿主选择表 + §1.1 WPS 已知偏差与额外核对项 + §1.2 两个宿主都没有时怎么声明与降级。
- 改 `kernel/master-first.md`：§0 C 改 WPS 优先；§6 重写为「三条硬要求 + §6.1 原生图形库选型 + §6.2 SmartArt 实测边界 + §6.3 跨软件」；§8 实测边界表加 6 行；§11 补「WPS MCP 无 SmartArt 工具」。
- 改 `kernel/master-notes.md`：§1 加「默认链路：WPS 演示」，原 Office 链路改标题为备选；§4 补「WPS MCP 无 SmartArt 工具」；§5 补 SmartArt 互开实测。
- 改 `kernel/toolchain.md`：§3 导出 PNG 默认改 WPS；新增「wps_ppt_* 里没有的能力」与「WPS COM 实查表」；§5 三条失败回退改写。
- 改 `kernel/qa-check.md`：§6 改宿主无关并加 WPS 额外核对项与「交付说明写明渲染宿主」；§7 加 SmartArt `fig|` 命名与节点数检查项。
- 改 `kernel/delivery.md`：§3 加渲染宿主与 SmartArt 命名；§4 交付说明必须写清渲染宿主与 SmartArt 使用情况。
- 未改：`build_master_asset.py`、`deck_builder.py`、`figure_builder.py`、`aesthetic_check.py`、`check_notes.py`、`kernel/` 其余文件、`cases/`、`references/`、三个 `agent.md`（`scene-derive/agent.md` 只列闸门名「真机渲染」，无宿主措辞）。

### 验证

- `py_compile`：`render_pptx_wps.py`、`verify_master_inheritance.py` 均通过。
- `render_pptx_wps.py` 实测：WPS 引擎导出 3 页 PNG + 1 份 PDF（rc=0）；`--engine office` 导出 3 页 PNG（rc=0）。
- `verify_master_inheritance.py` 实测（默认 auto）：打印 `渲染器: wps`、`MASTER_RESULT: PASS`（母版非空 / 必备版式齐 / 页面只写内容 / 改版式只影响目标页）。
- SmartArt 样例：WPS 插入「基本流程」→ 3 节点写字 → 存盘 → `ppt/diagrams/{data1,layout1,quickStyle1,colors1,drawing1}.xml` 齐全、slide1.xml 有 `<dgm:relIds>`；python-pptx 往返后部件零丢失、WPS 重开文字不变；MS Office 打开渲染画面一致。
- 失败路径留证：`Nodes.Add()` E_FAIL；`sa.Color` / `sa.QuickStyle` 赋值 RPC_E_SERVERFAULT；手改 `data1.xml` 加节点后渲染仍是 3 个；8 个版式插入 E_FAIL。
- 未做：未在真实项目 PPT 上跑完整 Gate 0–5；未写「WPS 主题字体改写」脚本（规则已写「必须先改主题字体」，实现留给具体项目）。

### 备份与回滚（改动前 v2.2.0）

- 技能目录 zip：`ppt-production-v2.2.0-2026-12-26.zip`（45 个文件，147,794 字节，SHA256 `3051D1AEE68D61D60E2E021DB73F857B7F2BA1B88C3B730B04CF70CC92554B46`；zip 逐条目哈希 45/45 一致）。
- 共享包 zip：`share-v2.2.0-2026-12-26.zip`（54 个文件，178,830 字节，SHA256 `12A377B3DA2233721C59188D070C5185D8FA70EE4AB5E2BEB82AE1103738E101`；54/54 一致）。
- 逐文件清单：`backup-manifest-v2.2.0.txt`（10,917 字节，SHA256 `B42A3425F95347B4343ACFA86605AAA4DB28021F189C03D4F104C32F26668D2A`）。
- 三份都在本任务 artifacts 目录，未随 share 包上传。
- 回滚：删 `C:\Users\<用户名>\.agents\skills\ppt-production` 后解压技能 zip（arc 前缀 `ppt-production/`）；`share\` 用共享包 zip 解压覆盖。

### 遗留

- 现役母版的主题 / 版式仍写微软雅黑（v2.1.2 起记录，本次未重建母版）。
- SmartArt 节点数只能取版式默认值；需要任意节点数时仍要用 `figure_builder.py` 原生形状组合。
- WPS 自动化会拉起可见窗口，做不到 Office 那样完全无窗口。
- WPS MCP 的 `create_flow_chart` / `create_org_chart` 产物未逐一验证是否为可编辑原生形状（只确认不是 SmartArt）。

---
## 2.2.0 / 2026-12-26

**美学深度向 PPT Master v8.2.0 有选择借鉴：风格叶子、视觉意图、按 job 取构图、工艺量化、只读美学自检；保住 v2.1 的规则瘦身与八类硬闸门。**

### 借 / 改 / 不借（一页表）

| PPT Master 模块 | 决定 | 落点 | 理由 |
|---|---|---|---|
| 19 个风格叶子（形状与装饰 / 字体性格 / 用色纪律 / 质感 / paired rendering / 插画倾向） | **改** | `kernel/styles/` 8 个改写叶子 + 1 个本机自建 + `_index.md` | 借结构与手法，不照抄英文；只留本机用得上的 9 个；不绑 HEX；每份 ≤30 行；按需读 1–2 个 |
| 反同质化选型（跨族比较、形状语言从题材推导、1 lead + ≤1 互补、不平均成通用企业风） | **借**（重写） | `kernel/styles/_index.md` §2 | 补 v2.1「6 个一行风格、无选型纪律」的缺口 |
| 视觉意图（opening / hardest idea / resolution、first fixation 与阅读顺序、按 job 选参考媒介） | **改** | 新 `kernel/visual-intent.md` + `scene-derivation.md` 一行指针 | 8 维冻结是 v2.1 防膨胀硬约束，所以不加第 9 维，落在 Gate 1 方向卡与逐页 brief |
| 构图召回 `composition_recall.py`（19 个 job）+ 753 页构图研究库（business 540 + creative 213，约 1.2 MB） | **不借库，改借方法** | 新 `kernel/composition.md`（10 类 job → 构图 → 母版 / 原生形状实现 → 检验问） | 库与脚本依赖其 SVG 编写助手、产出 SVG 几何，与本机「母版版式 + 原生形状」不通用；导入 1.2 MB 第三方数据 + 45.8 KB 脚本违反「不复制会用不上的庞大资产」 |
| 90 种图文构图目录（P1/P2/P3 + M1–M3 + A + C） | **改** | `kernel/composition.md` §3 | 只留骨架 / 修饰 / 资产依赖 / 跨页连续四层的一句话定义，90 个 ID 在母版流程里用不上 |
| 工艺量化（行距倍率、间距起点、字号比例锚点、先量再定框、列平衡与孤字） | **借**（重写为 pptx 口径） | `kernel/typography.md` §5 | v2.1 只有字号档；换算到 pt，并写清「目标 em ÷ 字体单倍行高系数」才得到 python-pptx 倍数（Noto Sans SC ≈ 1.45） |
| 程序化审美检查（`svg_quality_checker` / `visual_review.py` / `quick-verify`） | **改** | 新 `scripts/aesthetic_check.py`（只读）+ `kernel/render-qa.md` §5 | 不搬 SVG 流水线；只做能量化的（字号、溢出、孤字、重叠、越界、极性、图片数、表格占比），其余明确写「只能人眼」 |
| 逐页 rubric H1–H9 / S1–S10 + 迭代预算（默认 1 轮、修出新硬伤回滚、软项 ≤2 修） | **借**（重写并入现有 H/S 三级） | `kernel/render-qa.md` §3、§6 | 本机已有 H/S 分级，缺执行纪律；不引入子智能体批处理，不动签核 |
| 5 个 mode 叶子、image-renderings 18 份、SVG 引擎 / flat 路线 / Quick Mode 一遍过 / 187 预设图形 | **不借** | — | 与 mode 维重复、与母版优先和签收冲突、绑定其出图流程 |
| MIT 许可与署名 | **借** | 各改写文件头 + `THIRD-PARTY-NOTICES.md` | 合规要求 |

### 改动文件

- 新增 `kernel/styles/`：`_index.md`、`swiss-minimal.md`、`editorial.md`、`soft-rounded.md`、`dark-tech.md`、`blueprint.md`、`flat-charcoal.md`（本机自建）、`data-journalism.md`、`photo-editorial.md`、`ink-wash.md`。
- 新增 `kernel/visual-intent.md`（三时刻 / 第一眼与阅读顺序 / 按 job 选媒介 / 边界）、`kernel/composition.md`（job → 构图 → 检验问 + 图文骨架分层）。
- 新增 `scripts/aesthetic_check.py`：只读扫描（字号继承链解析、文本度量、溢出 / 孤字 / 重叠 / 越界 / 极性 / 图片数 / 表格占比，复用 `deck_builder.audit()`）+ `measure` 文本测量模式。
- 新增 `THIRD-PARTY-NOTICES.md`：PPT Master v8.2.0 的来源、作者、MIT 全文、逐文件改动说明、未复制内容、运行时依赖与「本技能许可未定」。
- 改 `kernel/typography.md`：新增 §5 工艺量化（行距 / 间距 / 比例 / 先量再定框 / 孤字与断行 / 列平衡与留白 / 段间距）。
- 改 `kernel/visual-language.md`：§1 改为 9 个风格 id 的索引 + 选型指针；§4 删掉 4 类页型构图卡，改为指向 `composition.md`（避免两处权威）；权威范围行同步。
- 改 `kernel/render-qa.md`：§2 补 `aesthetic_check.py`；§3 扩 H/S 判据并加 §3.1「脚本能查 vs 只能人眼」；新增 §5 只读自检脚本用法与边界、§6 修复纪律。
- 改 `kernel/scene-derivation.md`：第 6 维写「风格 id 从 `styles/_index.md` 选」；表后加一行「视觉意图不占维度」。8 维数量与 ≤1 页约束未动。
- 改 `kernel/gate-brief.md`：Gate 1 方向卡的三个输入（视觉意图 / 风格 / 构图）；逐页 brief「任务」列可写第一眼。
- 改 `kernel/qa-check.md`：几何节加「行距间距与先量再定框」检查项。
- 改 `SKILL.md`：版本 v2.1.2 → v2.2.0；Gate 1 / Gate 4 行补指针；文件地图补 `styles/`、`visual-intent`、`composition`、`aesthetic_check.py`、`THIRD-PARTY-NOTICES.md`；版本段加来源署名。SKILL.md 6,610 字节（≤12 KB）。
- 改 `scripts/deck_builder.py`：只修 `main()`——`Deck.__new__` 不带 `style`，`audit()` 读 `self.style["font_en"]` 会抛 `AttributeError`，导致「`python deck_builder.py <pptx>` 只做页面级自检」这条用法自 v2.1 起一直是坏的；补一行 `d.style = dict(DEFAULT_STYLE)`。规则与 `audit()` 逻辑未动。
- 改 `~/.minimax/agents/visual-review/agent.md` 与 `references/visual-subagent.md`（两处同步）：候选模式写「风格用 `kernel/styles/_index.md` 的 id，1 lead + 至多 1 互补并注明职责」；质检模式加行距 / 间距、被挤出的空档与同级卡片高度不齐，并写明可用 `aesthetic_check.py` 的只读输出作线索、脚本判不了的仍要人眼看。
- 改 `~/.minimax/agents/scene-derive/agent.md` 与 `references/scene-derive.md`（两处同步）：第 6 维写「风格手法写技能 `kernel/styles/_index.md` 里的 id（可写 custom），不自造风格名」。
- `text-review/agent.md` 无美学口径，未改。

### 验证

- `scripts/aesthetic_check.py`：`py_compile` 通过；`measure` 模式跑通（24 字 / 300 pt / 17 pt → 2 行、块高 54.2 pt、建议框高 78.2 pt）。
- 最小样例（任务 `tests/`）：干净母版稿 3 页 → H 0 / S 0、退出码 0；故意违规稿 4 页 → H 7 / S 6（溢出、孤字末行、8 pt 小字、页面装饰形状、无占位符、图片 3 张超限、内容页极性混乱、表格占比 51%），退出码 1。
- 真实母版稿只读冒烟（14 页 `居家健身安排-14页-v2.pptx`）：H 1（封面标题末行只剩「地」，估算断行）、S 0；最小正文字号 13 pt；注释类小字 164 个 run（最小 10 pt）只记录不判 H；内容页极性一致。未写回任何文件。
- 母版文件未动：`DesignAssets/masters` 四份 SHA256 与改动前一致。
- 未做：未跑真实 PPT 端到端渲染；`aesthetic_check.py` 的溢出 / 孤字是估算，最终以真机渲染为准。

### 备份与回滚（改动前 v2.1.2）

- 技能目录备份 zip：本任务 artifacts `ppt-production-v2.1.2-2026-12-26.zip`（31 个文件，109,025 字节，SHA256 `7154F5B96F54E18A5D8A4C7811D18ED58BE016C038A22A696770841D23E76A46`；zip 逐条目哈希 31/31 与清单一致）。
- 共享包备份 zip：同目录 `share-v2.1.2-2026-12-26.zip`（39 个文件，134,876 字节，SHA256 `954F6D94E1EDB7C593BE72362B0A375C74FF61CA0DA0842DF85643D87777764A`；39/39 一致；内含三份 `agents/*/agent.md` 原件）。
- 逐文件清单：`backup-manifest-v2.1.2.txt`（8,079 字节，SHA256 `0E3F7843A0210319A4C54A9130C58FAA231A3216DACC16228A25BE678D3E9FBA`）。
- 回滚：删 `C:\Users\<用户名>\.agents\skills\ppt-production` 后解压 `ppt-production-v2.1.2-2026-12-26.zip`（arc 前缀 `ppt-production/`）回技能目录；`share\` 用 `share-v2.1.2-2026-12-26.zip` 解压覆盖；三份 `agent.md` 从该 zip 的 `share/agents/<name>/agent.md` 复制回 `~/.minimax/agents/<name>/agent.md`。

### 遗留

- 现役两份母版的主题 / 版式仍写微软雅黑（v2.1.2 已记录，未重建母版）。
- `aesthetic_check.py` 的孤字 / 溢出按本机字体度量估算；换字体或换机器后需重新跑 `measure` 确认行高系数。
- 风格叶子只覆盖 9 个；需要手绘 / 像素 / 波普等族时按 `styles/_index.md` §2 写 custom，不新造叶子。

---
## 2.1.2 / 2026-12-26

**默认中文字体由微软雅黑改为开源字体 Noto Sans SC（思源黑体，SIL OFL 1.1），消除商业字体版权风险。**

### 选型与本机环境

- 选定：**Noto Sans SC**（Google 发行的思源黑体，与 Adobe Source Han Sans 同一字形；SIL Open Font License 1.1；可安装嵌入 `fsType=0`）。PowerPoint / WPS 字体族名写 **`Noto Sans SC`**。
- 本机已安装，**无需下载或新装**：`C:\Windows\Fonts` 下有 Regular / Bold / Medium 静态 OTF（v2.002）与可变字体 `NotoSansSC-VF.ttf`（v2.04），HKLM / HKCU 字体注册表均已登记；另有 Noto Serif SC、Source Han Serif SC Heavy 可作开源备选。
- 未选同字形的「Source Han Sans SC / 思源黑体 CN」：本机只装了 Noto 命名版，选本机已装的族名可避免打开 PPT 时找不到字体回落。
- 官方来源（换机器安装用）：Google Fonts `https://fonts.google.com/noto/specimen/Noto+Sans+SC`；GitHub `https://github.com/notofonts/noto-cjk/releases`；许可说明 `https://openfontlicense.org/`。
- 西文默认保持 Times New Roman 未动（用户本次未要求改）。

### 改动

- 脚本默认字体 `font_cn`：`scripts/build_master_asset.py`（`TOKENS`）、`scripts/deck_builder.py`（`DEFAULT_STYLE`）、`scripts/figure_builder.py`（`TOKENS`）由 `微软雅黑` → `Noto Sans SC`；`font_en` 仍为 `Times New Roman`。`render_pptx.ps1`、`check_notes.py` 无字体默认值；`verify_master_inheritance.py` 只在注释里提到旧字体，未改逻辑；`build_master_asset.py` / `deck_builder.py` / `verify_master_inheritance.py` 里涉及微软雅黑的注释改为中性表述（历史踩坑记录保留含义）。
- `kernel/typography.md` §1：中文默认改为 **Noto Sans SC**；允许清单改为「开源默认 + 开源备选（思源黑体 / 思源宋体 / 霞鹜文楷）+ 系统自带字体仅作特定场景备选」，明确 **微软雅黑、方正、汉仪等商业字体不作默认、不主动推荐**；新增跨机分发提示（收件人未装字体时的回落与字体嵌入 / 安装说明）。
- `kernel/qa-check.md` §2、`kernel/master-first.md` §2 / §5 示例、`kernel/delivery.md` §4、`kernel/gate-brief.md` §0（旧稿遗留表述）：同步为开源默认口径，清掉把 Noto 当「旧默认」的过期表述。
- `~/.minimax/agents/text-review/agent.md` 字体规则、`~/.minimax/agents/visual-review/agent.md` 方向卡第 3 项：同步开源默认与「商业字体不作默认」；`scene-derive/agent.md` 无字体现行规则，未改。`references/` 与 `cases/` 经查无微软雅黑默认口径，未改。
- 共享包 `share/` 同步：`ppt-production/` 与技能目录逐文件一致、`agents/` 与本机 `~/.minimax/agents/` 逐文件一致；根 `README.md` 版本 / 字体依赖 / 已知限制 / 回滚说明与 `agents/README.md`、`UPLOAD-CHECKLIST.md` 同步到 v2.1.2；`MANIFEST-v2.1.1.txt` 替换为 `MANIFEST-v2.1.2.txt`（逐文件 SHA256 重算）。
- `SKILL.md` 版本号 v2.1.1 → v2.1.2。

### 母版现状（只报告，未重建、未改母版文件）

- `~/DesignAssets/masters\standard-master.pptx` 与 `charcoal-orange-master.pptx` 仍以 `微软雅黑` 为中西文主题 ea 字体：每份 80 处（theme 2 + slideMaster 2 + 8 个带设计版式 76）。`clinical-blue-white.pptx` 主题亦含 2 处（该份已判定不作母版用）；`academic-ink.pptx` 用宋体，无微软雅黑。
- 影响：用现有母版新建页面时，`Deck.write()` / `table()` 会按默认 `font_cn="Noto Sans SC"` 为每个文字 run 写 `a:ea="Noto Sans SC"`，正文 / 标题 / 表格按 Noto Sans SC 显示；但母版 / 版式里没有被页面 run 覆盖的元素（如版式默认 `defRPr`、页脚 / 页码域、空占位符）仍声明 `微软雅黑`，在未装微软雅黑的机器上会由 PowerPoint 回落。
- 彻底清除需用 `build_master_asset.py` 重新生成两份母版并重新体检（按本次任务要求未动母版文件，留待后续拍板）。

### 备份与回滚（改动前 v2.1.1）

- 技能目录备份 zip：本任务 artifacts `ppt-production-v2.1.1-2026-12-26.zip`（31 个文件，106,384 字节，SHA256 `CAB4DBC791AD8496063A151F5063405963EFC501D21674078B8FB38A82B7493A`；zip 逐条目哈希与清单 31/31 一致）。
- 共享包备份 zip：同目录 `share-v2.1.1-2026-12-26.zip`（39 个文件，131,357 字节，SHA256 `35172894B86241886D762DEED5A37ABD675CBDECC7AC89B5292B77B611582B16`；39/39 一致；内含三份 `agents/*/agent.md` 原件）。
- 逐文件清单与 zip 哈希：同目录 `backup-manifest-v2.1.1.txt`（SHA256 `97DF8612DE65F27E312296ECE260E7DB4A96F91078BCF96B03FA7E484E63AE42`，8,430 字节）。
- 回滚：删 `C:\Users\<用户名>\.agents\skills\ppt-production` 后解压 `ppt-production-v2.1.1-2026-12-26.zip`（arc 前缀 `ppt-production/`）回技能目录；`share\` 整体用 `share-v2.1.1-2026-12-26.zip` 解压覆盖；三份 `agent.md` 从该 zip 的 `share/agents/<name>/agent.md` 复制回 `~/.minimax/agents/<name>/agent.md`。
- v2.1.2 逐文件清单：同目录 `v2.1.2-manifest.txt`（技能 + 本机三份 agent + 共享包 + zip，不含 `__pycache__`）。

---

## 2.1.1 / 2026-12-26

**清理 v2.1.0 遗留的两处旧默认 + 技能自包含 scene-derive 回退提示词（为共享包做准备）。**

### 清理

- `scripts/build_master_asset.py`：`TOKENS` 默认字体 `font_cn` Noto Sans SC → **微软雅黑**，`font_en` Arial → **Times New Roman**，与 `kernel/typography.md` §1 及 `deck_builder.py` / `figure_builder.py` 默认一致；只改默认值，其它逻辑未动（AST 语法检查通过）。（注：默认中文字体已于 v2.1.2 改回开源的 Noto Sans SC，见顶部 2.1.2。）
- `~/.minimax/agents/text-review/agent.md`：去掉旧医疗默认配额（标题 ≤14 字、≤5 条 × ≤18 字、纯文字页 ≤90 字、5 分钟稿 850–950 字、「不是…而是…」≤1 次）；改为「数值读本次 `_work/scene.md`，未给取 `kernel/scene-derivation.md` §1 保守默认，讲稿按时长 × 170–190 字/分」；「重点检查」改为「通用审校检查项（不绑定行业）」；医疗 / 学术案例只在本次 `scene.md` 引用时加查。保留原角色、只读边界，frontmatter 的模型 / 工具配置未改。
- `~/.minimax/agents/visual-review/agent.md`：去掉「不伪造 AI 医院场景」「内容页 ≤1 张 / 封面收尾 ≤1 张」「图标每页 ≤4–5 个」「封面 8–15% / 收尾 20–30% 透明度」「深色页 ≤2–3 页」等旧默认；改为通用审校检查项 + 读本次 `scene.md`（未给取 `kernel/asset-policy.md` §4 等保守默认）；极性改为「内容页极性一致，翻转只给封面 / 章节 / 收尾」；字号偏小判据指向 `kernel/typography.md`；资源路径补「换机器按实际素材库根目录替换」说明。保留原角色、只读边界，frontmatter 的模型 / 工具配置未改。
- `references/text-subagent.md`、`references/visual-subagent.md`：同步上述口径（核查后两份已无写死配额；补「未给取保守默认」与通用审校检查项表述，去掉「医疗 / 学术题另查」的默认语气）。

### 共享打包（技能内变更）

- 新增 `references/scene-derive.md`：`scene-derive` 角色提示词的技能内副本（正文与 `~/.minimax/agents/scene-derive/agent.md` 一致，仅案例索引改为相对写法）+ 无该 Agent 时的两种退化用法（主线自判 / 把提示词交给通用只读子任务）。
- `SKILL.md`、`kernel/scene-derivation.md` §3、`kernel/toolchain.md` §2：补「宿主未注册 `scene-derive` 时的退化执行」；`SKILL.md` 文件地图登记 `references/scene-derive.md`；版本号 v2.1.1。
- 共享包（目录结构、根 README、`agents/`、`.gitignore`、上传清单）放在本任务 artifacts `share\`，不在技能目录内。

### 备份与回滚（改动前 v2.1.0）

- 备份 zip：`<任务 artifacts 目录>\de56dcee-PPT-技能清理与共享打包\ppt-production-v2.1.0-2026-12-26.zip`（SHA256 `741291A7C63366D84D6597A621A025BCA63E03B3787E4C6692FDF1C18EAE1CA0`，145,248 字节，33 个文件；zip 逐条目哈希与清单 33/33 一致）。
- 逐文件清单：同目录 `backup-manifest-v2.1.0.txt`（SHA256 `BA830936A4FA34C7D359D3B9C564E7FB3FBC84EB540CD434B2CEA5BD5AFF79BE`）。
- 两个审校 `agent.md` 原样副本：同目录 `agents-original\text-review.agent.md`（SHA256 `54C41948D37C47B91143578089A725733A5AD59C24DC3CBEAD41F56C513460DA`）、`agents-original\visual-review.agent.md`（SHA256 `A11D60A2DBC4C16E568A3305A5FF88B5B842A19DF96E4572EF759B34C90929CF`）。
- 回滚：删技能目录后解压 zip 回 `C:\Users\<用户名>\.agents\skills\ppt-production`；`agent.md` 用 `agents-original` 两份覆盖回 `~/.minimax/agents/<name>/agent.md`。
- v2.1.1 逐文件清单：同目录 `v2.1.1-manifest.txt`（技能文件，不含 `__pycache__`）。

---

## 2.1.0 / 2026-12-26

**结构 breaking：通用制作内核 + 每次现场生成一页场景定义；取消全部固定场景包。**

### 结构

- 目录：`kernel/`（16 个内核文件）、`cases/`（历史案例）、`references/`（只留 3 个兼容文件）、`scripts/`（7 个脚本不动）、`CHANGELOG.md`（版本史从 `SKILL.md` §12 搬出）。
- `SKILL.md` 瘦身：62 KB → 5.6 KB，只留优先级、流程地图、八类硬闸门、场景定义入口与文件地图。
- 新增 `kernel/scene-derivation.md`：8 维推导清单 + 一页 `scene.md` 格式 + 主线自判 vs `scene-derive` 派发规则 + 防膨胀硬约束。
- 新增 `cases/medical-academic.md`：v1.4.8 的医疗 / 学术默认原文搬运，头部标注「历史案例，非默认」；`cases/_index.md` 登记。
- 场景推导子智能体 `scene-derive` 注册为只读自定义智能体（`~/.minimax/agents/scene-derive/agent.md`，模型 M4）；技能里只写「调用 scene-derive（不传 model / effort）」，且只在题目大、陌生或对外时启用。

### 吸收 PPT Master v8 三项

- 阅读模式三档字号锚点 → `kernel/typography.md` §4（text / balanced / presentation，取代「标题 30–46pt、正文 12–16pt」固定值）。
- 量化色彩 / 极性底线 → `kernel/visual-language.md` §2–3（60-30-10、焦点 5–10%、对比度 4.5:1 / 3.0:1、内容页极性一致）。
- mode × visual_style 解耦、风格不绑 HEX → `kernel/visual-language.md` §1 + scene.md 第 6 / 8 维。
- 附带：逐页 rubric 硬 / 软分级 → `kernel/render-qa.md` §3。

### 减法：同一规则只留一处权威

| 规则 | 唯一权威 |
|---|---|
| 先查后画 / 素材优先级 / 「确实找不到」三条 | `kernel/asset-policy.md` |
| 不委派画图子智能体 | `kernel/asset-policy.md` §2（`toolchain.md` 角色表另有一句） |
| 图片张数 / 透明度 / 图标数 | scene.md 密度维 → `kernel/asset-policy.md` §4 |
| run 级字体声明 / 纯中文不写 `a:latin` | `kernel/typography.md` |
| 结构检查通过 ≠ 视觉通过 | `kernel/render-qa.md` §2 |
| WPS 两个坑（`set_slide_content` / `create_presentation`） | `kernel/toolchain.md` |
| 母版六件必备 / 空白判据 / 实测边界 | `kernel/master-first.md` |
| COM 启动纪律 / 手改排查法 | `kernel/master-notes.md` |
| 母版库与几何规格 | `kernel/masters.md` |

### 删除的过期 / 冲突规则

- `qa-checklist.md` 与 `visual-system.md` 里的 Noto Sans SC / Arial 字体表（1.4.1 早已改成微软雅黑 + Times New Roman，属漂移点）。
- `SKILL.md` §10「9 页 / 全页真机渲染」的 9 页残留。
- 「对比页 3+3 条、案例页每卡 ≤2 行数字 + 1 行说明」（与「常规页 ≤5 条」自相矛盾）。
- 「深色仅封面 + 数据页、最多 2–3 页」与「深色页 >3 停止批量」（改为极性一致规则）。
- `asset-policy.md` 的「当前可用（2026-12-06）」静态素材表（改查 `manifest.json` / `asset_search.py`）。
- `image-slots.md` 的「本次实测」段（非规则）。
- `master-notes.md` 里已被证伪的「母版背景层 + 页面按冻结坐标填内容」做法（0 占位符、234 个自由形状）。
- 医疗专属句「不伪造 AI 医院场景」「像学术分享还是像厂商发布会」下沉到案例；内核只留通用句「不伪造实拍 / 人物 / 数据」「像不像该场景的目标调性」。

### 配额参数化（读 scene.md，未给取保守默认）

≤5 条 / ≤18 字 / ≤90 字 / 标题 ≤14 字 / 讲稿 850–950 字 / 图片 1 张 / 透明度 8–30% / 图标 4–5 个 / 结论页 3–5 个关键数字 / 标题 30–46pt 与正文 12–16pt。

### 权威位置对照（v1.4.8 → v2.1.0）

| v1.4.8 位置 | v2.1.0 位置 |
|---|---|
| `SKILL.md` §1 体量与角色 | `SKILL.md` 流程地图 + `kernel/toolchain.md` §1 |
| `SKILL.md` §2 Gate 0–1 | `kernel/gate-brief.md` |
| `SKILL.md` §2 Gate 2 | `kernel/gate-sample.md` |
| `SKILL.md` §2 Gate 3、§7 母版优先 | `kernel/master-first.md` |
| `SKILL.md` §2 Gate 3.5、§6 检索顺序 | `kernel/asset-policy.md` |
| `SKILL.md` §2 Gate 4 | `kernel/render-qa.md` |
| `SKILL.md` §2 Gate 5、§10 交付清单 | `kernel/delivery.md` + `kernel/qa-check.md` |
| `SKILL.md` §3 角色规则 | `kernel/toolchain.md` §1–2 |
| `SKILL.md` §4 数字与证据 | `kernel/evidence-core.md`（机制）+ `cases/medical-academic.md` §1（医疗取值） |
| `SKILL.md` §5 文案硬约束 | `kernel/writing-core.md` + `kernel/typography.md` + `cases/medical-academic.md` §2 |
| `SKILL.md` §6 视觉系统 | `kernel/visual-language.md` + `kernel/masters.md` |
| `SKILL.md` §8 工具链纪律 | `kernel/toolchain.md` |
| `SKILL.md` §8 COM 启动纪律 | `kernel/master-notes.md` |
| `SKILL.md` §8 文献检索通道、科研工作流 | `cases/medical-academic.md` §3–4 |
| `SKILL.md` §9 失败与回退 | `kernel/toolchain.md` §5 |
| `SKILL.md` §11 参考文件 | `SKILL.md` 文件地图 |
| `SKILL.md` §12 版本 | `CHANGELOG.md`（本文件） |
| `references/brief-template.md` | `kernel/gate-brief.md` §4（已删除原文件） |
| `references/qa-checklist.md` | `kernel/qa-check.md`（已删除原文件） |
| `references/visual-system.md` | `kernel/visual-language.md`（已删除原文件） |
| `references/asset-policy.md` | `kernel/asset-policy.md`（已删除原文件） |
| `references/image-slots.md` | `kernel/image-slots.md`（已删除原文件） |
| `references/master-first.md` | `kernel/master-first.md`（已删除原文件） |
| `references/master-notes.md` | `kernel/master-notes.md`（已删除原文件） |
| `references/first-of-kind.md` | `kernel/gate-sample.md`（保留同名指针文件） |
| `references/visual-subagent.md`、`references/text-subagent.md` | 保留为回退提示词（角色规则以各自 `agent.md` 为准；已删重复配额） |

### 回滚

- 备份 zip：`<任务 artifacts 目录>\480b2a69-ppt-production-v2-1-迁移\ppt-production-v1.4.8-2026-12-26.zip`（SHA256 `13AC74F0903CE6C3AED4B2C82A763679B948D39C1B117D63A50E8EAF2B6FBC9F`，126,429 字节，21 个文件）。
- 逐文件 SHA256 清单：同目录 `backup-manifest-v1.4.8.txt`；原目录整体哈希（清单文本的 SHA256）`8E71CF5542CEDE14E265A6168F4ADC8D35504D47B084187DC1B9B45D451F470D`。
- 回滚方式：删除 `C:\Users\<用户名>\.agents\skills\ppt-production` 后，把 zip 解压回同一路径（备份已逐文件校验一致）。
- v1.4.8 基线：`SKILL.md` SHA256 `C117177D76CD786349B2CEED03107ABE5E734B68348941B62CA048ED59DAF151`。

### 本次未改动（遗留）

- `scripts/` 7 个脚本不动：`build_master_asset.py` 的默认 token 仍是 Noto Sans SC / Arial（只在新建母版时回落；已有两份母版不受影响）。是否统一到微软雅黑 / Times New Roman 需单独拍板。
- `text-review` / `visual-review` 两个智能体的 `agent.md` 未动：它们仍带 v1.4.8 的医疗默认配额（≤14 字、≤5 条、850–950 字、深色页 2–3 页、封面 8–15% 透明度、不伪造 AI 医院场景）。非医疗题派它们时，需在提示里附本次 `scene.md` 的取值；是否更新 agent.md 需单独拍板。
- 素材库 `~/DesignAssets` 与 `masters/` 两份母版不动。

> 注：前两条遗留（`build_master_asset.py` 默认字体、两个审校 agent.md 的旧医疗配额）已在 **2.1.1** 清理，见上。

---

## v1.4.8 及以前（原文搬运自 `SKILL.md` §12）

- 1.4.8 / 2026-12-16
- **新母版入库（炭黑橙黄主题）**：`charcoal-orange-master.pptx`（源 `fc818bcd-健身安排-PPT-重做\deck\master-v2\master_only.pptx`，SHA256 `74D64D38…C6B58`，逐字节一致）新增入 `~/DesignAssets/masters\`，不覆盖、不改名 `standard-master.pptx`；§10 交付清单与 §11 参考文件登记文件名、路径、风格配色与适用场景（力量感、活泼主题），并写明 standard-master 仍保留、两者并存。体检 `MASTER_RESULT: PASS`（四项全 PASS，含真实 Office 渲染对照：改「正文｜要点×5」的要点位只影响目标页，其余 7 页逐字节不变）。
- **11 个版式口径**：8 个带设计版式（封面 / 目录 / 章节页 / 正文｜要点×5 / 正文｜双栏×4 / 正文｜表格 / 正文｜图示 / 收尾）+ 3 个空的「（备用）1/2/3」，体检按既有口径跳过「（备用）」；母版本体浅灰渐变、主题字体 Times New Roman / 微软雅黑。
- 1.4.7 / 2026-12-16
- **标准母版入库**：唯一通过本技能自检的母版已从会话工作区复制进素材库 `~/DesignAssets/masters\standard-master.pptx`（SHA256 `8BE42CA3…54F49`，与源逐字节一致），§10 交付清单与 §11 参考文件指向它。实测四项全 PASS，含真实 Office 渲染对照（改「正文｜要点×5」的要点位只影响目标页，其余 7 页逐字节不变）。
- **「（备用）」版式口径**：该母版带 3 个空「（备用）1/2/3」版式（0 图形 0 占位符）。体检器 `check_master()` 与 `make_proof()` 显式跳过 `（备用）` 前缀版式，机器判据不点名、不进样张，因此入库时原样保留，未改动任何字体/配色/版式设计。人工判据（§7「逐个版式看有没有背景图形」）仍会看到 3 张空白页；要彻底干净只能删版式，且必须同时删母版 XML 里的 `<p:sldLayoutId>` 引用，否则文件损坏（见 §7 实测边界）。
- **素材库原有两份不达标**：`clinical-blue-white.pptx` / `academic-ink.pptx` 实测 `MASTER_RESULT: FAIL`（无渐变、投影、立体、页码域，版式名是项目专用的，缺封面/目录/章节页/正文/收尾标准套件），不作标准母版使用。
- 1.4.6 / 2026-12-12
- **本技能不再委派画图子智能体**：素材库与现成外部图都确认无命中时，由**主线直接**用 `image-generation:image-generation` 技能生成图片（标“示意图”）。`asset-drawer`（画图）Agent 与其文件保留在系统里、未删除，只是不再被本技能调用。
- **检索规矩保留并写细**：Gate 3.5、§6 检索顺序、`references/asset-policy.md`、`references/image-slots.md` 统一为「先查素材库（必须换同义词再试）→ 现成外部图 → 才由主线生成」，并在 §6 补「确实找不到」的三条判定标准。
- **视觉角色规则收口**：`~/.minimax/agents/visual-review/agent.md` 为唯一权威来源；`references/visual-subagent.md` 顶部标注为回退副本并写明「改角色规则必须两处同步」；`references/asset-policy.md` 顶部补同一指向。
- 1.4.5 / 2026-12-09
- **字体框口径写死**：下拉框只报 `a:latin` 那一路，规则要求西文=TNR，所以中文段被选中必然显示 Times New Roman，每册如此，不是遗留问题、不修；要看中文字体开「字体」对话框。
- **手改会破坏西文槽**：用顶部字体框改中文会把该 run 的 `a:latin` 一并改成中文字体（实测一页里 3 个 run 中招、3 个 run 被抹成无字体声明），已写明正确姿势是 `Ctrl+T` 只改「中文字体」。
- **加了「是否被手改」的排查法**：比对 `last_modified_by`/`revision`，再把同一脚本重建稿放到 `_work/chk/` 逐 run 比对，差异即手改范围；被手改过就重出，不叠改。
- 1.4.4 / 2026-12-09
- **纯中文 run 不再写 `a:latin`**：1.4.3 为了让字体框显示微软雅黑，把纯中文段的 `a:latin` 也写成微软雅黑，结果「在这一段里补英文/数字」会被锁成中文字体。用户当场驳回：「文字本来就是穿插，如果加上了数字和英文就不能改字体也不合理」。改为中文段只写 `a:ea`，西文继承主题的 Times New Roman；`audit()` 反向新增「`a:latin` 是中文就打回」与「纯西文 run 必须声明 latin」两条，防止再回退。验收：343 个 run，缺 ea=0、中文段带 latin=0、西文段 latin 全对；渲染与 1.4.3 逐页一致；`MASTER_RESULT: PASS`。
- **教训写成规则**：显示（字体框报什么名）永远让位于可编辑性。
- 1.4.3 / 2026-12-09
- **run 级字体必须显式写**：`Deck.write()` 与 `Deck.table()` 现在给每段文字显式写 `a:latin`/`a:ea`，并按脚本把一行切成纯中文 / 纯西文两种 run。修的是「选中中文，字体框显示 Times New Roman」：全册 120 个中文 run 曾有 75 个 `rPr` 为空，全靠主题继承。`figure_builder._txbody` 同样切分。验收：493 个 run 全带字体，0 个不符；`AUDIT slides=17 clean=True`；`MASTER_RESULT: PASS`。
- **`audit()` 增 `no_font` 判据**：有文字但缺 `a:latin`/`a:ea` 的 run（含表格单元格）直接判不干净，防止这条规则被重新写坏。
- **项目脚本不再写死技能绝对路径**：新增 `skill_scripts()` 自动探测（环境变量 → 向上查找 → 常见技能根目录 → 已可 import），失败时打印全部尝试路径。
- 1.4.2 / 2026-12-09
- **内容性图形改为原生可编辑**：新增 `scripts/figure_builder.py`（custGeom 多边形 + 圆角矩形 + 连接线 + 箭头 + 可编辑文本框，设计画布按内容真实边界等比缩放进版式「图示位」）。四张烧字 PNG（漏斗/三关/阶梯/时间轴）全部重画为原生形状，页面 `shape_type==13` 数量归零，图里每个字都能在 PowerPoint 里直接改。验收：P9/P11/P14/P16 原生形状 28/33/18/27 个、`latin=Times New Roman`、`ea=微软雅黑`。
- **空占位符收尾**：新增 `Deck.prune()`，保存前删掉「无文字、无图片、非页码域」的占位符。之前 `clear()` 只清文字，编辑视图里留下「单击此处添加文本」的空框（页眉眉标、页脚各一个）。`audit()` 增 `blank_placeholders` 判据。
- **`audit()` 认原生图形**：非占位符形状原名一律算「页面装饰」，会把示意图全部打回。改为放行 `fig|` 前缀，装饰与内容的边界按「谁画的」而不是「是不是形状」来判。
- **图片占位符会裁切**：`insert_picture()` 按「填满」裁切，等比图插进不同长宽比的框会切掉一块。这条同时解释了旧 PNG 为什么看起来「刚好」——它是被裁过的。
- 1.4.1 / 2026-12-09
- **字体默认值 bug 修复**：`build_master_asset.py` 的 `_txbody`/`shape`/`placeholder` 曾把 `cn="Noto Sans SC", en="Arial"` 写进函数签名，import 时求值，所以 `tokens.json` 的 `font_cn`/`font_en` 从未生效（渲染图里 Anesthesiology 是无衬线体，就是这条的症状）。改为 `cn=None, en=None`，函数体内解析 `TOKENS["font_cn"]`/`TOKENS["font_en"]`；`build()` 把项目 token 回写进模块级 `TOKENS`；项目符号字体也跟随西文字体，不再写死 Arial。验收：版式 XML 里 `latin="Times New Roman"`、`ea="微软雅黑"`。
- **体检脚本不再覆盖母版**：`verify_master_inheritance.py` 第 0 步原本无条件用默认 token 重建 `master_only.pptx`，跑一次体检就把项目定制字体换回 Noto Sans SC + Arial，且四项结论仍全 PASS。改为「已有母版就复用」，第二个参数可传 `tokens.json` 强制重建。
- **页面脚本不再覆盖继承格式**：删掉 `build_deck.py` 里 5 处 `write(..., size=…, color=…)`（页脚/表注/图注/收尾页脚）。页面写字号颜色等于绕开母版，改一次版式要回头改所有页；版式 `lstStyle` 已定义同样的值。
- **字体规范纠正**：`SKILL.md` 原写「中文 Noto Sans SC / 数字英文 Arial」，与项目要求冲突，改为「中文只用宋体/黑体/微软雅黑/等线，西文一律 Times New Roman」。
- **母版本体不再白底**：`build()` 给 `slide_masters[0]` 设浅色渐变（`FFFFFF → EAF1F8`），8 个版式各自的背景覆盖它，页面渲染不受影响；`verify_master_inheritance.py` 新增「母版本体」检查（`p:bg` 不得是 `bgRef`、并打印主题字体对），空白母版判据由两层变三层。
- 新增截断措辞：版式名里的 `×N` 只对**版式级图形承载的槽位**（要点×5 的序号块）要求填满；走文字级 `a:buChar` 的圆点（双栏×4）可以留空，不多画孤点。
- 1.4.0 / 2026-12-09
- **母版"有没有东西"成为独立闸门**。用户打开上一版稿子的母版视图全是空白：脚本确实先建了母版，但母版里只有纯色底 + 空占位符，视觉全在页面脚本里逐页画。新增 6 件必备（背景/结构图形/美术效果/文本框与文字格式/预留插入位/目录版式）、空白母版三条判据、以及每个版式的机器阈值。
- `scripts/build_master_asset.py` 重写：设计令牌 + 8 个带设计的版式（封面/目录/章节页/正文｜要点×5/正文｜双栏×4/正文｜表格/正文｜图示/收尾），每个版式含渐变背景、结构图形、投影或立体、带 `lstStyle` 的占位符、图片位与具名内容区、页码域。
- 新增 `scripts/deck_builder.py`（消费侧）：`add_slide()` 不克隆页码位，`Deck.slide()` 按 idx 去重补回并删掉自带的 `<a:xfrm>`；`Deck.frame()` 从版式取「内容区」；`Deck.table()` 按权重把列宽压进框内；`Deck.audit()` 断言页面装饰形状为 0。
- `scripts/verify_master_inheritance.py` 重写为母版体检器：逐版式统计 版式级图形/占位符/投影/立体/渐变/页码域，直接点名"空白母版"的版式；并修正上一版引用了已不存在版式名（`正文｜标题+要点`）导致脚本失效的问题。
- 新增实测边界：`prst="oval"` 不合法（→`ellipse`，否则 PowerPoint 打不开）、版式图形永远在页面形状之下（整幅插图会盖掉遮罩与强调条）、列表圆点必须是文字格式而不是版式图形（否则空槽位出孤点）、表格列宽必须由版式内容区反推。
- 1.3.0 / 2026-12-08
- **母版优先取代旧「母版限制」**：旧结论「母版背景层 + 内容层、内容按冻结坐标填入」经实测会产出 0 占位符、234 个自由形状的死稿（改一处视觉要重跑整册、新增页无版式可沿用、PowerPoint 原生母版能力全部落空）。改为 A+C 组合：python-pptx 产出 0 页母版资产 → 真实 Office COM `ApplyTemplate` 验证 → 按版式 `add_slide` 只写文字生成页面。
- 新增母版化硬检查（占位符数 > 0、`has_own_xfrm=false`、改版式后重渲染做像素对照）与实测边界（`.potx` 打不开、`drop_rel` 要连删 `<p:sldLayoutId>`、`defRPr` 子元素顺序）；Gate 3 与交付清单同步加检查项。
- 1.2.0 / 2026-12-07
- **构建链路换到真实 MS Office**：本机 `PowerPoint.Application` ProgID 被 WPS 在 HKCU 层覆盖（39 条 CLSID 覆盖），`win32.Dispatch` / `New-Object -ComObject` 实际拉起 wpp.exe 并弹窗。整册构建与逐页导出改走「`/Automation` 启动真实 POWERPNT.EXE + Running Object Table 附加」，全程无窗口、无 WPS 进程、无需人工干预。
- `scripts/render_pptx.ps1` 重写为真实 Office 版：实测导出 9 张 PNG，与既有渲染逐张 SHA256 一致。
- 新增「COM 启动纪律」小节：单实例残留要清、ROT 死 moniker 要用方法往返验活、实例归属决定能不能 Quit。
- 新增 `office-mcp`（静默 Office 工具链，已注册）：文件级读写走 python-pptx / python-docx / openpyxl，COM 只用于导出。
- 1.1.9 / 2026-12-07
- deepseek-search 通道**实测打通**：根因是配置字段名写成驼峰 `apiKey`，而 server.mjs 只认 snake_case 的 `api_key`；改字段名后 search / fetch 立即可用，且**无需重启 MCode**（配置每次调用重读）。
- 通道表把 deepseek 从「待配置」改为「已配置可用」，并从降级链末位移为**并行补充通道**（服务端出口，可绕开本机 cookie 墙与 `ebi.ac.uk` TLS 故障）；新增 key 接线写法与字段名坑。
- 补充实测字段清单：`deepseek_fetch` 直读 PubMed 文章页可得 PMID / PMCID / DOI / 文献类型 / 参考文献 / Similar articles，**MeSH 词表块不出现**；据此改写通道表里的能力边界，不写未经验证的否定表述。
- 1.1.8 / 2026-12-07
- 新增「科研工作流」三段式规范（取—核—写 + 留痕），并把通道表补全为 5 条：新增**内置浏览器读 PubMed 页**（可拿 MeSH/文献类型/参考文献，且能绕开本机 cookie 墙，须等 reCAPTCHA 自动跳转约 5 秒）；Europe PMC 降级为「仅备源」（浏览器同样报 `ERR_SSL_PROTOCOL_ERROR`）；deepseek 标注为待配 key。
- 1.1.7 / 2026-12-07
- 新增「文献检索通道」：PubMed 网页版在本机不可用（cookie 墙），默认改走 NCBI E-utilities；Europe PMC 因代理偶发 SSL 失败需重试；Zotero 连接器（已连接）作为个人库补充通道。
- 1.1.6 / 2026-12-07
- 补齐三处「用户签收」缺口：① Gate 1 出口拆成文案签收 + 方向签收，「已选方向」不等于「文案已签收」；② Gate 2 样张必须以图片附件贴进对话，深色/特殊配色版式全进样张并给连续序列图；③ Gate 4 增加整册渲染图的用户视觉签收，未签收不得进入 Gate 5。
  同步更新：`references/qa-checklist.md` §6/§8、`references/first-of-kind.md` 批量前停止条件
- 1.1.5 / 2026-12-07
- 修正素材优先级：原先「自绘」排在「官方源/开放图库」之前。现改为 approved 素材 → 现成外部图（官方源/开放图库，先本地化并经 `asset_ingest.py` 入库）→ 图标 → 才自绘 → 最后 AI 生成图（标“示意图”）。
  同步更新：`references/asset-policy.md`（使用顺序 + 美化顺序 + 硬规则补入库要求）、`references/visual-subagent.md`（候选模式补检索前置）、`画图` Agent 的硬性边界/工作流/输入契约/检索命令/自检清单（先检索素材库，命中即停，不画）、`视觉` Agent 候选模式（自绘不得列为首选）。MCode 与 Qoder 两套 Agent 同步。
- 1.1.4 / 2026-12-07
- MCode 移植：三个自定义 Agent 以 `text-review` / `visual-review` / `asset-drawer` 注册到 `~/.minimax/agents/`；第 3 节补 MCode 委派方式（`task` + `agent_name`），第 8 节改写为按平台选工具（MCode 用已注册的 `wps-office` MCP，无 Office MCP）。提示词正文与 references 内容未改，仅更新平台指向。
- 1.1.3 / 2026-12-06
- 新增 `画图` Agent：动作/示意图资产子智能体，只写 `assets/generated/`，不改 pptx；主线保留视觉决策与 `put_image` 写入。
- 1.1.2 / 2026-12-06
- 合并 `视觉方向` + `素材质检` 为 `视觉` Agent（候选/质检两模式）；原两个移至 `~/.qoder-cn/agents/_legacy/` 备份；大 deck 可拆回。
- 1.1.1 / 2026-12-06
- 新增 Qoder 自定义 Agent 落地：`文本审校`、`视觉方向`、`素材质检`；保留 reference 提示词作为未加载时的回退。
- 1.1.0 / 2026-12-06
- 新增：Gate 1 视觉子智能体候选、WPS MCP 母版探测、图片槽半自动填充、版式首件检查。
- 1.0.0 / 2026-12-06
- 基于“AI 在中国医院的应用”9 页医疗分享实测：文本子智能体、3 页样张、母版限制、轻度美化、逐页渲染。

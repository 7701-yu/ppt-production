---
name: ppt-production
description: 中文 PPT 全流程生产：现场生成场景定义、需求共探、文案确认、样张与方向确认、母版优先（先出母版资产，再按版式生成页面）、轻度美化、真机渲染复核。用户说“做 PPT/演示文稿/汇报/答辩/课件”时使用。🚫 不用于纯 Word/Excel、单页海报、无关排版咨询。
---

# PPT 生产 v2.6.7

把中文演示文稿当成有闸门的交付物：先冻结内容，再冻结视觉，最后才批量生成。**通用制作内核 + 每次现场生成一页场景定义**；没有固定场景包、没有场景目录、没有下拉选项。

## 优先级（唯一权威）

**用户当次要求 > 本次场景定义（`<项目>\_work\scene.md`）。** 内核硬闸门（八类，下表）**不被场景定义放宽**。

- **用户当次要求最大**：用户明确说的口径、档位、要省或要加的步骤，直接执行；不劝、不替用户加码。
- **场景定义只能调**内容口径、信息密度、证据核对、签收档位、视觉方向；它**不得放宽任何硬闸门**，也不得替用户新增要求。
- **用户主动放宽某条闸门**（例：「这次不用体检了」「不用贴图」）：照做，并在 `scene.md` 记一行「用户放宽：<哪条闸门> · <原话> · <日期>」。用户没有明说时，一律按闸门原值执行。
- 场景定义与用户当次要求冲突时，以用户为准，冲突写进 `scene.md` 一行。

## 流程地图

| 步 | 做什么 | 权威文件 |
|---|---|---|
| 开工 | 先看输入材料，自行判断起点与可省步骤；会改变交付方向时说一句 | `kernel/gate-brief.md` §0 |
| Step 0 | 现场写一页场景定义（8 维，含签收档位与配图方案），随 brief 第 1 页给用户 | `kernel/scene-derivation.md` |
| Step 0.5 | **创意方向（创意总监）**：2–3 个方向卡（气质一句话 + 每方向 2 张情绪板）→ 每方向封面概念（构图 + 主色 + 一句主张）→ 正文版式变化草案；**没有方向卡不进母版选择** | `references/creative-director.md` |
| Gate 0 | 需求共探六问（含阅读模式），给推荐默认 | `kernel/gate-brief.md` §2 |
| Gate 1 | brief + 逐页 5 行 + 讲稿 + 数字冻结表 + 方向卡（三时刻 / 风格 id / 按 job 取构图）+ 配图方案（可选美学项）；签收按档位 | `kernel/gate-brief.md` §3–4、`kernel/visual-intent.md`、`kernel/styles/_index.md`、`kernel/composition.md` |
| Gate 2 | 3 页样张（或 1 页改后对照）+ 首件 + 贴图签收；轻量档在这一步一并确认方向（快路见下） | `kernel/gate-sample.md` |
| Gate 3 | 母版资产 → 按版式逐页只写文字；母版非空与继承体检 | `kernel/master-first.md`、`kernel/masters.md` |
| Gate 3.5 | 按方案配图（可以一张不用）→ 美化 1–2 轮 | `kernel/asset-policy.md`、`kernel/image-slots.md` |
| Gate 4 | 只读自检 `scripts/aesthetic_check.py` 给线索（v2.4.0 起含 5 类新检查：文字压容器边线 / 单行文本宽度余量 / 表格行高密度 / 跨页元素位置 / 对比度）→ 用制作它的应用逐页渲染 → H/S 分级修硬伤 → 贴图签收 | `kernel/render-qa.md`、`kernel/master-notes.md` |
| Gate 5 | 交付 pptx + brief + 台账 + 预览 + 交付说明 | `kernel/delivery.md`、`kernel/qa-check.md` |

**轻量档走「快路」**（v2.5.0）：Gate 1 与 Gate 2 合并成一屏——目的预览 3 行 + 2 张封面小样 + 1 张核心内容页样张（真实素材与文案）+ ≤10 行短文字，用户一次回复即完成文案签收、方向选择、样张签收（细则见 `kernel/gate-brief.md` §3）。

**体量与角色**：≤12 页且 <4 小时 → 主线单线（最多 0–1 个只读研究 + 交付前 1 次只读质检）；13–20 页或 4–8 小时 → 1 个研究 + 1 次质检；≥15 页、≥40 条来源、有评分表或需两套视觉 → 完整角色，但视觉决策与 pptx 写入始终在主线。子任务门槛：≥20 分钟、可切分、产物是文件、不需主线上下文；**同一时间只有一个写者**。角色与委派见 `kernel/toolchain.md`。

## 八类硬闸门（不可动；场景定义不得放宽，用户主动放宽时记一行）

| # | 闸门 | 最小要求 | 权威文件 |
|---|---|---|---|
| 1 | 数字与证据台账 | 上屏数字都进台账、可溯源；未进台账不上屏；不编造 | `kernel/evidence-core.md` |
| 2 | 母版继承与非空体检 | 0 页母版资产 → `add_slide(版式)` 只写文字；六件必备；新建 / 更换母版时 `verify_master_inheritance.py` 打印 `MASTER_RESULT: PASS` | `kernel/master-first.md` |
| 3 | 真机渲染 | **用什么应用做，就用什么应用核对**：用制作它的那个应用逐页导出 PNG 并逐页看（默认 WPS 演示；用 Office 制作就用 Office 核对）；结构检查通过 ≠ 视觉通过；跨软件对照是可选项，不是流程步骤 | `kernel/render-qa.md`、`kernel/master-notes.md` |
| 4 | 中文字体 run 级声明 | 每 run 写 `a:ea`；纯中文 run 不写 `a:latin`；西文 Times New Roman；`audit().no_font` 为空 | `kernel/typography.md` |
| 5 | 用户签收 | 用户确实看过文案与图：文案签收 1 次；方向与样张按档位（完整档分开、轻量档合并 1 次）；交付前整册贴图签收 1 次；贴图进对话才算看过 | `kernel/gate-brief.md` §3、`kernel/gate-sample.md`、`kernel/render-qa.md` |
| 6 | 原生可编辑图形 | 内容性图示**默认用原生形状组合**（字体 / 颜色 / 节点数 / 间距全可控），数据用原生图表；SmartArt 是可选补充（仅用户明确要求、或快速原型且版式默认节点数刚好合适）；图里的字能点开改；不烧字 PNG | `kernel/master-first.md` |
| 7 | 配图与许可 | 是否用图、用几张、什么类型，在方案阶段（scene + 方向卡）作为**可选美学项**定下；不强制先查后画；用外部图必须核许可与署名；AI 自绘图**不得带文字**（不烧字 PNG） | `kernel/asset-policy.md` |
| 8 | 单写者 + 母版优先 | 同一时间一个 pptx 写者；不逐页临时新造版式 | `kernel/master-first.md`、`kernel/toolchain.md` |

**签收两档**（按 `scene.md` 第 5 维选档；细则见 `kernel/gate-brief.md` §3）：

- **轻量档 · 快路**（自用 / 内部小范围 / 过程稿）：开工后**一屏给完**——目的预览 3 行 + 2 张封面小样 + 1 张核心内容页样张（真实素材与文案）+ ≤10 行短文字（核心句、页数、推荐方向、要确认的 3 件事）；用户一次回复即完成文案签收、方向选择、样张签收；交付前整册贴图 1 次。**文字标准不降**：准确性核对（数字进台账、事实可溯源）与去 AI 味调整照做；有文本子智能体走 `text-review`，没有就主线按 `references/text-subagent.md` 自查并在交付说明标「未用子智能体审校/复核」。
- **完整档**（对外 / 正式 / 评审 / 发给外部）：文案 1 次 + 方向 1 次 + 样张 1 次 + 交付前整册贴图 1 次。
- 两档都保留「用户确实看过图 / 文案」这个实质；轻量档只合并重复确认，不降低文字与证据标准。拿不准取完整档。
- **两项选择权归用户**（执行模型给判断与推荐，写进 `scene.md`）：① 母版——复用现役母版，或为该题新建 / 定制项目母版；② 配图——不用图，或按方案配图。

### 创意方向关口（v2.6.0，硬规则；不新增硬闸门）

1. **方向卡先行**：每册先由创意总监（角色见 `references/creative-director.md`；独立 Bot 或同一模型换角色都行，**不绑定特定模型**，谁的模型更适合想方向就用谁）给 2–3 个方向卡：每张一句话气质 + 2 张情绪板参考图 + 这册的三时刻。**没有方向卡，不得进入母版选择。**
2. **母版不设默认**（v2.6.0）：从方向卡落到母版时给 2 个候选（每份现役母版写气质与适合什么题，另加「新建项目专用母版」选项）+ 推荐，**不再默认 `standard-master`**；选定写进 `scene.md` 第 6 维。
3. **封面从方向卡里选**：样张 / 快路首屏的 2 个封面方案必须来自方向卡里的封面概念（构图草图 + 主色 + 一句主张）；同一母版至少要有 2 种构图的封面版式（现役例：`封面` 右图分栏 / `封面｜四缸条` 满版红条 / `封面｜定妆照` 满幅照片）。**任何字形 / 数字不得出边裁切**——年份与大标题必须整字在页内、距页缘 ≥40px（仅装饰色块可出血）；`封面｜全幅标题` 是旧封面（已判「普通」、v2.6.3 从母版移除，不作示例）。
4. **每册至少换一个方向特征**：与上一份稿相比，母版、封面构图、强调色三者至少换一个；`_work/brief.md` 写一行「本册 vs 上一稿换了什么」；没换不得进 Gate 2。
5. **正文按信息角色换版式**：同册相邻页不得用同一版式；要点类页在 `正文｜要点×5` / `正文｜锚点大数字` / `正文｜密排×6` / `正文｜留白` 里按信息角色挑（或改用双栏 / 表格 / 图示）。
6. **图形语义（v2.6.4）**：封面 / 版式里的图形必须能在本题材里说出指什么（「图形主语」，`creative-director.md` §3②）；主题专属图形不跨题材复用（`封面｜四缸条` = CB750 四气筒，只用于机车 / 发动机 / 机械类题）；**禁用清单不因「母版自带」豁免**；派生母版先删无关主题版式（图形和名一起删）；方向卡推荐须写气质匹配度，只因没有其他现成母版而推荐的标「现实妥协」并同时给出须新建的方向。

**母版选择去默认化（v2.6.0）**：现役母版不是默认值——场景定义第 6 维与 Gate 1 必须给 2 个候选母版（各写一句气质 + 适合什么题，并附「新建项目专用母版」选项）与推荐，不再默认 `standard-master`。现役四份：`standard-master`（冷白通用）、`charcoal-orange-master`（炭黑橙；力量 / 活泼）、`midcentury-walnut-master`（暖胡桃；中古家居）、`retro-garage-master`（暖纸 + 赛车红 + 黄铜；复古机械，14 版式 = 8 基础 + 4 变体 + 2 封面概念 `封面｜四缸条` / `封面｜定妆照`）。见 `kernel/masters.md` §1。

**宿主：用什么应用做，就用什么应用核对**（2026-12-26 定）：默认用 WPS 演示创建 / 编辑 / 导出渲染（`scripts/render_pptx_wps.py`），核对也只用 WPS；只有用 MS Office 制作的稿子才用 Office 核对。跨软件对照是**可选项**（例：收件人明确用 Office 打开时，自行加一次 `--engine office`），不是固定步骤。细则见 `kernel/render-qa.md` §1、`kernel/master-first.md` §6、`kernel/toolchain.md` §3。

**图示默认原生形状**（2026-12-26 定）：流程 / 结构 / 时间线 / 多节点关系等内容性图示，默认用原生形状组合（`figure_builder.py` 或自写原生形状）。SmartArt 是**可选补充**：只在用户明确要求、或需要快速原型且版式默认节点数刚好合适时用；用前先把主题字体改成 Noto Sans SC（SmartArt 文字只随主题字体，不受 run 级控制），并在交付说明写明用了 SmartArt 及版式限制。

**配图是美学项**（2026-12-26 定）：配图为了美观，是否用图、用几张、什么类型在方案阶段定；不设「必须先查现成图再自绘」的硬链条。用外部图仍要核许可与署名；AI 自绘图不带文字，避免撞硬闸门 6。细则见 `kernel/asset-policy.md`。

**母版唯一库与版本归档（强制，跨 Agent；2026-12-27 v2.3.1 定，v2.4.0 补路径写法与母版 v3）**：唯一母版库 `~/DesignAssets/masters`（当前用户主目录下的 `DesignAssets\masters`，Windows 即 `C:\Users\<用户名>\DesignAssets\masters`；确需改道时用环境变量 `PPT_MASTER_LIBRARY`，须用户同意），历次版本归档目录 `~/DesignAssets/masters/_history`，索引清单 `_history/INDEX.md`。**每次新建或修改母版 → `verify_master_inheritance.py` 打印 `MASTER_RESULT: PASS` → 必须运行 `scripts/archive_master.py`（或等价手工步骤）先把该版本复制进 `_history\YYYY-MM-DD_<slug>_vN.pptx` 永不覆盖并登记 INDEX，再更新库根可用母版文件与 `kernel/masters.md` §1 表**。即使项目里先用 `_work\master` / `ppt-master-out` 工作副本，也必须完成归档，不能把母版只留在某个项目、某个 Agent 的工作目录或临时目录。路径只认上述绝对库路径，不依赖某个 Agent 平台的 skill 相对路径；宿主系统没有该路径（非本机 / 远程容器 / 其他 OS）时**先停下向用户确认映射或设置，不得静默写到别处**（环境变量 `PPT_MASTER_LIBRARY` 仅在用户同意后可用）。细则见 `kernel/masters.md` §1.1、`kernel/master-first.md` §12。v2.4.0 起三份现役母版为 **v3**（封面标题 36pt / 520pt 框、13 字留 10% 余量；表注 15pt 高 / 9pt 字；收尾页页码与正文页对齐），charcoal-orange 于 v2.4.1 升 **v4**（目录号 `#FF6A3D` → `#F4501F`，20pt 大字 WCAG ≥3:1）；现役 `retro-garage-master` 为 **v12**（2026-12-30，14 版式，含封面概念 `封面｜四缸条` / `封面｜定妆照`，**这两个封面是机车 / 四气筒专属图形，不跨题材复用**——见 `masters.md` §1.2）；**仓库随包发布四份母版** `assets/masters/`：`retro-garage-master.pptx`（v12，复古机车）+ `standard-master.pptx`（通用冷白）+ `charcoal-orange-master.pptx`（炭黑橙，力量 / 活动向）+ `midcentury-walnut-master.pptx`（暖胡桃，中古家居）——第三方环境先把这些文件复制到 `~/DesignAssets/masters/`，再按库根路径使用。容量与几何见 `kernel/masters.md` §1。

**封面没有全技能唯一模板**：硬规则是「母版优先 / 版式继承」，视觉来自**所选母版 + 本次场景定义（方向卡 / 配图方案）**；不同母版（或同一母版配不同方向）封面可以不同，不要求所有稿子套同一张封面图。

## 快路、宿主与验证（v2.5.0）

- **快路 = 轻量档的默认走法**：一屏预览 → 用户一次回复 → 样张即冻结。先出 ≤2 页「预览样张」不算开工做全册；用户要改就改一轮后重贴。文字准确性与去 AI 味调整两档相同，不因轻档省略（细则见 `kernel/gate-brief.md` §3）。
- **目的预览**：开工第一屏给 3 行——给谁看 / 看完要记住的一句话 / 怎么用；它不是新维度、不单独签收，写在 `scene.md` 顶部与 brief 顶部。
- **对话内直出**：要用户签收的内容一律直接贴在对话里（图 + ≤10 行短文字），永远不让用户打开本地文件看；`scene.md` / brief / 台账 / 交付说明仍落盘留档，签收不依赖它们。
- **宿主能力先记一行**：开工在 `scene.md` 记「宿主：能写本地文件 ✓/✗ · 能跑 python ✓/✗ · 渲染 WPS/Office/无 · 子智能体 有/无 · 交付形态 pptx/在线幻灯片」。宿主不支持的能力写明，不冒充做过（记法与降级见 `kernel/toolchain.md` §6）。
- **验证状态登记**：交付说明固定写「已核验 / 未核验」栏——真机渲染（是 / 否 / 降级）、结构自检、母版体检、子智能体质检（做了 / 未做）、用户看图。没有 WPS 时可用宿主自带预览截图作视觉证据，但必须写「宿主预览，未经真机渲染」。**最低校验集**（任何宿主、单 Agent 都能做）：`audit()` + `aesthetic_check.py` + 逐页看图 + 新建母版时的 `verify_master_inheritance.py`；文本 / 视觉子智能体是增强项，宿主没有时主线按 `references/` 提示词自查并标注「未用子智能体审校/复核」。
- **封面与母版**：样张 / 快路首屏必须给 **2 个封面方案**（同一母版的两种构图，或母版默认封面 + 1 个变体）；没有合适母版时可以**新建项目专用母版**（照旧 `MASTER_RESULT: PASS` 后归档）——「复用现役母版（快、省）」或「为该题新建 / 定制母版（更贴题，多花时间）」，执行模型给推荐，**选哪个由用户定**。可编辑性是硬约束：文字是文本、图示是原生形状、不烧字成图；美观在此约束内做到最好。

## 场景定义（Step 0）

读题目与材料，对 8 维各写一行取值：受众 / 场合、内容口径、信息密度、证据与核对、审稿与签收（含档位）、视觉方向与母版、阅读模式、mode；没把握取保守默认，不确定项 ≤3。随 brief 第 1 页给用户，不单独签收。

默认**主线自判**；**题目大、陌生或对外时**派只读子智能体 `scene-derive`：`task(agent_name='scene-derive', prompt=题目 + 材料清单 + 案例索引 + 用户口径提示)`，**不传 model / effort**（模型固定在它自己的配置里），每任务最多 1 次，输出 ≤1 页草案，由主线落盘。**宿主未注册 `scene-derive` 时**：主线按同口径自判，或把 `references/scene-derive.md` 的提示词交给通用只读子任务执行——单拷本技能目录即可用。详见 `kernel/scene-derivation.md`。

## 文件地图

- `kernel/`（18 个 + `styles/`）：scene-derivation、gate-brief、gate-sample、master-first、masters、typography、visual-language、visual-intent、composition、asset-policy、image-slots、render-qa、qa-check、delivery、writing-core、evidence-core、toolchain、master-notes；`styles/` = `_index.md` + 9 个风格叶子（按需读 1–2 个，不整目录加载）
- `cases/`：`_index.md`、`medical-academic.md`（历史案例，非默认；参考 ≠ 套用）
- `references/`：`scene-derive.md`、`text-subagent.md`、`visual-subagent.md`、`creative-director.md`（创意总监：方向卡 / 封面概念 / 版式变化草案的输入输出与硬规则，v2.6.0）、`first-of-kind.md`（指针）
- `scripts/`：`build_master_asset.py`、`deck_builder.py`、`figure_builder.py`、`verify_master_inheritance.py`、`archive_master.py`（母版版本归档进 `_history` + 登记 INDEX + 现场体检闸门）、`aesthetic_check.py`（只读美学自检 + 文本测量 + `selftest` 自测）、`render_pptx_wps.py`（**默认渲染**，WPS；`--engine office` 内部调 `render_pptx.ps1`）、`render_pptx.ps1`（真实 MS Office 导出；用 Office 制作、或需要跨软件对照时用）、`check_notes.py`、`image_slots.example.json`、`make_master_previews.py`（版式样张：每版式 1 页 → WPS 渲染 → 拼图 `contact-sheet.png`）
- `assets/masters/`：随包发布的四份母版（`retro-garage-master` v12 / `standard-master` / `charcoal-orange-master` / `midcentury-walnut-master`）——第三方环境复制到 `~/DesignAssets/masters/` 使用；`assets/masters/previews/<母版名>/` 是各母版的**版式样张**（`contact-sheet.png` 拼图 + `<母版名>-layouts.pptx` 样张册）——母版是 0 页模板，打开看不到页面，看样张就知道目录 / 章节页 / 收尾 / 各正文变体长什么样；`assets/masters/palettes/` 是四份**气质文件**（`standard.json` / `charcoal-orange.json` / `midcentury-walnut.json` / `retro-garage.json`，v2.6.7）：色值 + 标题标记 / 页眉带 / 封面构图名 / 标题与数字字族四组开关，`build_master_asset.py --palette <名称>` 按它切配色重建（见 `kernel/masters.md` §1.3）
- `THIRD-PARTY-NOTICES.md`：改写自 PPT Master v8.2.0（MIT，Hugo He）的文件清单、改动说明与许可全文
- `CHANGELOG.md`：版本史、v1.4.8 → v2.1.0 权威位置对照、回滚说明

## 版本

v2.6.7 / 2026-12-30 —— 母版气质文件：新增 `assets/masters/palettes/` 四份 json（`standard` / `charcoal-orange` / `midcentury-walnut` / `retro-garage`），每份含色值 `colors`（18 token 键）与四组开关——`title_marker.enabled` 标题标记（有/无）、`header_band.enabled` 页眉带（有/无）、`cover_composition` 封面构图名（`封面` / `封面｜四缸条` / `封面｜定妆照`）、`type_families` 标题与数字字族；`scripts/build_master_asset.py` 加 `--palette <名称>` 读取气质文件切配色与开关（`--list-palettes` 列出；优先级 `tokens.json` > `--palette` > 默认 `TOKENS`）；四份现役母版 pptx 未改动（哈希不变）；`kernel/masters.md` 新增 §1.3。详见 `CHANGELOG.md`。

v2.6.6 / 2026-12-30 —— 母版版式样张随仓库发布：新增 `scripts/make_master_previews.py`（按每个带设计版式各建 1 页、填示例文字、WPS 渲染、拼成 `contact-sheet.png`）；`assets/masters/previews/<母版名>/` 为四份随包母版各出一份样张（`contact-sheet.png` + `<母版名>-layouts.pptx`），README 与 `SKILL.md` 文件地图链到它。解决「母版是 0 页模板，单独打开看不到目录 / 章节页 / 收尾」的误解。不改版式几何与规则。详见 `CHANGELOG.md`。

v2.6.5 / 2026-12-30 —— 归档脚本修复与「出观感」正向要求：`scripts/archive_master.py` 归档后**自己把该版本同步到母版库根 `<library>/<slug>.pptx` 并复验库根 SHA256 一致**（`RESULT_JSON` 增 `root` / `root_sha256` / `root_synced`；旧版只写 `_history`、`copied:true` 易被误读为库根已同步）；`build_master_asset.py` 海报方向页眉**只留竖条一个标记**（删「标题基线」细线，标题不双标记）、`正文｜密排×6` 行距 88→68 并垂直居中（单行短语走 64–72 紧凑档，或每条补 12–14pt 说明句）；`render-qa.md` §3.2 新增 **P5 中段换底**（每 3 页至少 1 页换底）；`creative-director.md` §3② 与 `qa-check.md` §9 加「封面大年份只出现一次，副题含年份须删」；`qa-check.md` §9 加「版式名与视觉密度一致」「中段换底」「标题不双标记」；`retro-garage-master` v12、`quartz-lab-master` v4 按新规则重建并归档。详见 `CHANGELOG.md`。

v2.6.4 / 2026-12-30 —— 版式语义与随包母版补全（豆包第三方试跑暴露的语义盲区）：`masters.md` 新增 §1.2「图形语义与派生母版规则」（`封面｜四缸条` = 四气筒，仅机车 / 发动机 / 机械类题；`封面｜定妆照` 同理；派生母版必删无关主题版式，图形与版式名一起删）；`creative-director.md` §3② 加「图形主语」硬约束、§3① 禁用清单⑦「主题专属图形跨题材复用」、§4-8「推荐理由必须写气质匹配度（仅因没有其他母版 → 标现实妥协并给新建方向）」、情绪板链接须可长期溯源（不吃临时 CDN）；`creative-director.md` 与 `qa-check.md` §9 写明「禁用清单不因母版自带豁免」；`qa-check.md` §9 加「题目与母版图形不矛盾」「派生母版清理」「推荐栏写气质匹配度」；`evidence-core.md` 加「多口径数字并列须注明厂方标称 / 测试条件」；仓库 `assets/masters/` 补 `standard-master` / `charcoal-orange-master` / `midcentury-walnut-master` 三份旧母版（共四份随包），README 列出每份气质与适用题材，方向卡有可落地备选。本机 `quartz-lab-master` 删 `封面｜四缸条` / `封面｜定妆照` 升 v3。详见 `CHANGELOG.md`。

v2.6.3 / 2026-12-30 —— 封面返工口径收口：**撤回「出边」**（字形 / 数字不得出边裁切，封面年份整字在页内、距右 / 下缘 ≥40px，仅装饰色块可出血）写入 `creative-director.md` 《视觉宪法》禁用清单⑥ 与封面概念硬约束、`SKILL.md`、`gate-brief.md`、`gate-sample.md`；竖向留白口径改为「下留白大于上留白，且下/上 1.15–1.6」（`masters.md` §2）；新增两个封面版式 `封面｜四缸条` / `封面｜定妆照`，并从现役版式移除 `封面｜全幅标题`（判普通、不再作示例），`retro-garage-master` 升 v11（14 版式）；现役母版随仓库发布（`ppt-production/assets/masters/retro-garage-master.pptx`）；新增「不普通自检」一行。合并了 v2.6.2 轮一–轮四（收尾光斑删除、目录号 26pt + 目标页码、鬼影 `#805242`、尾线 / 引线删除、轮三竖向分布收口）。详见 `CHANGELOG.md`。

v2.6.1 / 2026-12-30 —— 方向卡可验收化：`references/creative-director.md` 要求每张方向卡带《视觉宪法》（字族 / 字重阶梯、色板占比 60/30/10、禁用清单：圆角 ≥4pt 卡片 / 投影 / 无关渐变圆斑）、情绪板可溯源、每个方向都写明落点母版（不许落不了地）；`qa-check.md` §9 加《视觉宪法》逐项打勾与禁用清单核对；`build_master_asset.py` 加 `poster` token 分支（海报方向版式：页眉只留红竖条 + 标题基线、封面细网格与出边年份、无卡片墨线表格 / 双栏、锚点 1 拖 2、新增「正文｜双栏锚点」）；`retro-garage-master` 升 v3（13 版式）。

v2.6.0 / 2026-12-30 —— 创意与去同质化：新增「创意方向」关口（`references/creative-director.md`：方向卡 → 封面概念 → 正文版式变化草案；没有方向卡不进母版选择；每册相对上一稿至少换一个方向特征）；母版选择去默认化（给 2 个候选 + 新建选项）；封面同母版 2 种构图（新增「封面｜全幅标题」）；正文新增 3 个变体版式（「正文｜锚点大数字」「正文｜密排×6」「正文｜留白」）并规定同册相邻页不同版式；美化 pass 增加正向判据 P1–P4（关键数字层级强调、单页信息占幅、留白有意、对照上一稿换没换）；新母版 `retro-garage-master`（12 版式）。详见 `CHANGELOG.md`。

v2.5.0 / 2026-12-30 —— 体验层瘦身（不改 8 类硬闸门、不改脚本）：轻量档改走「快路」（目的预览 + 2 张封面小样 + 1 张核心内容页样张一屏直出，一次回复完成文案 / 方向 / 样张签收，文字准确性与去 AI 调整不降）；新增「宿主适配」（对话内直出、宿主能力登记、无 WPS 时的降级与最低校验集）；交付说明新增「已核验 / 未核验」登记；样张强制 2 个封面方案、新建项目专用母版成为常规选项（成本选择权归用户）；`kernel/styles/_index.md` 补「落点母版」列。详见 `CHANGELOG.md`。

v2.4.1 / 2026-12-28 —— 炭黑橙母版目录号调深一档（`#FF6A3D` → `#F4501F`，20pt 压白 2.85:1 → 3.49:1、压版式底 2.63:1 → 3.22:1）并归档 v4；`masters.md` 的「已知设计色」改为已解决，`--allow-low-contrast` 保留为通用开关但现役母版不再需要；README 补「来源与背景」。不改 8 类硬闸门、不改其他强调色。详见 `CHANGELOG.md`。

v2.4.0 / 2026-12-27 —— 把《PPT 跨 Agent 成品对比分析》§8 的 13 条质量意见全部落地：`aesthetic_check.py` 新增 5 类检查（文字压容器边线 / 单行文本宽度余量 / 表格行高密度 / 跨页元素位置 / 对比度）并加 `selftest`；`build_master_asset.py` 修三处母版缺陷；三份现役母版升 v3 并归档；`deck_builder.table()` 加行高上限 helper；`render-qa.md` / `qa-check.md` 补 H/S 判据并写明「报 0 ≠ 视觉通过」；5 条观察项按低风险方式落地（文档提醒 + 安全 helper，不升硬闸门）。不改 8 类硬闸门、不改母版配色与风格身份。详见 `CHANGELOG.md`。

v2.3.1 / 2026-12-27 —— 母版唯一库与历次版本强制归档：`~/DesignAssets/masters\_history\` + `INDEX.md`，新增 `scripts/archive_master.py`；三份现役母版完成基线归档；写明跨 Agent 路径规则（缺路径先问用户，不静默改道）与「封面不是全技能唯一模板」的澄清。不改母版视觉、不改硬闸门。详见 `CHANGELOG.md`。

v2.3.0 / 2026-12-26 —— 详见 `CHANGELOG.md`。优先级统一为「用户当次要求 > 场景定义；场景定义不得放宽硬闸门」；签收分轻量档 / 完整档；渲染核对改为「用什么应用做就用什么核对」（跨软件对照降为可选）；两份现役母版主题字体改 Noto Sans SC + Times New Roman、正文页标题区去大色块；配图改为方案阶段的可选美学项（不强制先查后画，AI 自绘图不带文字）。美学模块（`kernel/styles/`、`kernel/visual-intent.md`、`kernel/composition.md`、`kernel/typography.md` §5、`kernel/render-qa.md` §3/§5/§6）改写自 PPT Master v8.2.0（MIT，Hugo He），署名与改动见 `THIRD-PARTY-NOTICES.md`。

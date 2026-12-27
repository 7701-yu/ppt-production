---
name: ppt-production
description: 中文 PPT 全流程生产：现场生成场景定义、需求共探、文案确认、样张与方向确认、母版优先（先出母版资产，再按版式生成页面）、轻度美化、真机渲染复核。用户说“做 PPT/演示文稿/汇报/答辩/课件”时使用。🚫 不用于纯 Word/Excel、单页海报、无关排版咨询。
---

# PPT 生产 v2.4.1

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
| Gate 0 | 需求共探六问（含阅读模式），给推荐默认 | `kernel/gate-brief.md` §2 |
| Gate 1 | brief + 逐页 5 行 + 讲稿 + 数字冻结表 + 方向卡（三时刻 / 风格 id / 按 job 取构图）+ 配图方案（可选美学项）；签收按档位 | `kernel/gate-brief.md` §3–4、`kernel/visual-intent.md`、`kernel/styles/_index.md`、`kernel/composition.md` |
| Gate 2 | 3 页样张（或 1 页改后对照）+ 首件 + 贴图签收；轻量档在这一步一并确认方向 | `kernel/gate-sample.md` |
| Gate 3 | 母版资产 → 按版式逐页只写文字；母版非空与继承体检 | `kernel/master-first.md`、`kernel/masters.md` |
| Gate 3.5 | 按方案配图（可以一张不用）→ 美化 1–2 轮 | `kernel/asset-policy.md`、`kernel/image-slots.md` |
| Gate 4 | 只读自检 `scripts/aesthetic_check.py` 给线索（v2.4.0 起含 5 类新检查：文字压容器边线 / 单行文本宽度余量 / 表格行高密度 / 跨页元素位置 / 对比度）→ 用制作它的应用逐页渲染 → H/S 分级修硬伤 → 贴图签收 | `kernel/render-qa.md`、`kernel/master-notes.md` |
| Gate 5 | 交付 pptx + brief + 台账 + 预览 + 交付说明 | `kernel/delivery.md`、`kernel/qa-check.md` |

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

- **轻量档**（自用 / 内部小范围 / 过程稿）：文案签收 1 次（可并入 brief 那一轮）+ 样张与方向合并 1 次（给样张时一并确认方向）+ 交付前整册贴图 1 次。
- **完整档**（对外 / 正式 / 评审 / 发给外部）：文案 1 次 + 方向 1 次 + 样张 1 次 + 交付前整册贴图 1 次。
- 两档都保留「用户确实看过图 / 文案」这个实质；轻量档只合并重复确认，不取消任何一次看图。拿不准取完整档。

**宿主：用什么应用做，就用什么应用核对**（2026-12-26 定）：默认用 WPS 演示创建 / 编辑 / 导出渲染（`scripts/render_pptx_wps.py`），核对也只用 WPS；只有用 MS Office 制作的稿子才用 Office 核对。跨软件对照是**可选项**（例：收件人明确用 Office 打开时，自行加一次 `--engine office`），不是固定步骤。细则见 `kernel/render-qa.md` §1、`kernel/master-first.md` §6、`kernel/toolchain.md` §3。

**图示默认原生形状**（2026-12-26 定）：流程 / 结构 / 时间线 / 多节点关系等内容性图示，默认用原生形状组合（`figure_builder.py` 或自写原生形状）。SmartArt 是**可选补充**：只在用户明确要求、或需要快速原型且版式默认节点数刚好合适时用；用前先把主题字体改成 Noto Sans SC（SmartArt 文字只随主题字体，不受 run 级控制），并在交付说明写明用了 SmartArt 及版式限制。

**配图是美学项**（2026-12-26 定）：配图为了美观，是否用图、用几张、什么类型在方案阶段定；不设「必须先查现成图再自绘」的硬链条。用外部图仍要核许可与署名；AI 自绘图不带文字，避免撞硬闸门 6。细则见 `kernel/asset-policy.md`。

**母版唯一库与版本归档（强制，跨 Agent；2026-12-27 v2.3.1 定，v2.4.0 补路径写法与母版 v3）**：唯一母版库 `~/DesignAssets/masters`（当前用户主目录下的 `DesignAssets\masters`，Windows 即 `C:\Users\<用户名>\DesignAssets\masters`；确需改道时用环境变量 `PPT_MASTER_LIBRARY`，须用户同意），历次版本归档目录 `~/DesignAssets/masters/_history`，索引清单 `_history/INDEX.md`。**每次新建或修改母版 → `verify_master_inheritance.py` 打印 `MASTER_RESULT: PASS` → 必须运行 `scripts/archive_master.py`（或等价手工步骤）先把该版本复制进 `_history\YYYY-MM-DD_<slug>_vN.pptx` 永不覆盖并登记 INDEX，再更新库根可用母版文件与 `kernel/masters.md` §1 表**。即使项目里先用 `_work\master` / `ppt-master-out` 工作副本，也必须完成归档，不能把母版只留在某个项目、某个 Agent 的工作目录或临时目录。路径只认上述绝对库路径，不依赖某个 Agent 平台的 skill 相对路径；宿主系统没有该路径（非本机 / 远程容器 / 其他 OS）时**先停下向用户确认映射或设置，不得静默写到别处**（环境变量 `PPT_MASTER_LIBRARY` 仅在用户同意后可用）。细则见 `kernel/masters.md` §1.1、`kernel/master-first.md` §12。v2.4.0 起三份现役母版为 **v3**（封面标题 36pt / 520pt 框、13 字留 10% 余量；表注 15pt 高 / 9pt 字；收尾页页码与正文页对齐），charcoal-orange 于 v2.4.1 升 **v4**（目录号 `#FF6A3D` → `#F4501F`，20pt 大字 WCAG ≥3:1）；容量与几何见 `kernel/masters.md` §1。

**封面没有全技能唯一模板**：硬规则是「母版优先 / 版式继承」，视觉来自**所选母版 + 本次场景定义（方向卡 / 配图方案）**；不同母版（或同一母版配不同方向）封面可以不同，不要求所有稿子套同一张封面图。

## 场景定义（Step 0）

读题目与材料，对 8 维各写一行取值：受众 / 场合、内容口径、信息密度、证据与核对、审稿与签收（含档位）、视觉方向与母版、阅读模式、mode；没把握取保守默认，不确定项 ≤3。随 brief 第 1 页给用户，不单独签收。

默认**主线自判**；**题目大、陌生或对外时**派只读子智能体 `scene-derive`：`task(agent_name='scene-derive', prompt=题目 + 材料清单 + 案例索引 + 用户口径提示)`，**不传 model / effort**（模型固定在它自己的配置里），每任务最多 1 次，输出 ≤1 页草案，由主线落盘。**宿主未注册 `scene-derive` 时**：主线按同口径自判，或把 `references/scene-derive.md` 的提示词交给通用只读子任务执行——单拷本技能目录即可用。详见 `kernel/scene-derivation.md`。

## 文件地图

- `kernel/`（18 个 + `styles/`）：scene-derivation、gate-brief、gate-sample、master-first、masters、typography、visual-language、visual-intent、composition、asset-policy、image-slots、render-qa、qa-check、delivery、writing-core、evidence-core、toolchain、master-notes；`styles/` = `_index.md` + 9 个风格叶子（按需读 1–2 个，不整目录加载）
- `cases/`：`_index.md`、`medical-academic.md`（历史案例，非默认；参考 ≠ 套用）
- `references/`：`scene-derive.md`、`text-subagent.md`、`visual-subagent.md`（三份回退提示词：宿主没注册对应 Agent 时直接用；注册版角色规则以 agent.md 为准）、`first-of-kind.md`（指针）
- `scripts/`：`build_master_asset.py`、`deck_builder.py`、`figure_builder.py`、`verify_master_inheritance.py`、`archive_master.py`（母版版本归档进 `_history` + 登记 INDEX + 现场体检闸门）、`aesthetic_check.py`（只读美学自检 + 文本测量 + `selftest` 自测）、`render_pptx_wps.py`（**默认渲染**，WPS；`--engine office` 内部调 `render_pptx.ps1`）、`render_pptx.ps1`（真实 MS Office 导出；用 Office 制作、或需要跨软件对照时用）、`check_notes.py`、`image_slots.example.json`
- `THIRD-PARTY-NOTICES.md`：改写自 PPT Master v8.2.0（MIT，Hugo He）的文件清单、改动说明与许可全文
- `CHANGELOG.md`：版本史、v1.4.8 → v2.1.0 权威位置对照、回滚说明

## 版本

v2.4.1 / 2026-12-28 —— 炭黑橙母版目录号调深一档（`#FF6A3D` → `#F4501F`，20pt 压白 2.85:1 → 3.49:1、压版式底 2.63:1 → 3.22:1）并归档 v4；`masters.md` 的「已知设计色」改为已解决，`--allow-low-contrast` 保留为通用开关但现役母版不再需要；README 补「来源与背景」。不改 8 类硬闸门、不改其他强调色。详见 `CHANGELOG.md`。

v2.4.0 / 2026-12-27 —— 把《PPT 跨 Agent 成品对比分析》§8 的 13 条质量意见全部落地：`aesthetic_check.py` 新增 5 类检查（文字压容器边线 / 单行文本宽度余量 / 表格行高密度 / 跨页元素位置 / 对比度）并加 `selftest`；`build_master_asset.py` 修三处母版缺陷；三份现役母版升 v3 并归档；`deck_builder.table()` 加行高上限 helper；`render-qa.md` / `qa-check.md` 补 H/S 判据并写明「报 0 ≠ 视觉通过」；5 条观察项按低风险方式落地（文档提醒 + 安全 helper，不升硬闸门）。不改 8 类硬闸门、不改母版配色与风格身份。详见 `CHANGELOG.md`。

v2.3.1 / 2026-12-27 —— 母版唯一库与历次版本强制归档：`~/DesignAssets/masters\_history\` + `INDEX.md`，新增 `scripts/archive_master.py`；三份现役母版完成基线归档；写明跨 Agent 路径规则（缺路径先问用户，不静默改道）与「封面不是全技能唯一模板」的澄清。不改母版视觉、不改硬闸门。详见 `CHANGELOG.md`。

v2.3.0 / 2026-12-26 —— 详见 `CHANGELOG.md`。优先级统一为「用户当次要求 > 场景定义；场景定义不得放宽硬闸门」；签收分轻量档 / 完整档；渲染核对改为「用什么应用做就用什么核对」（跨软件对照降为可选）；两份现役母版主题字体改 Noto Sans SC + Times New Roman、正文页标题区去大色块；配图改为方案阶段的可选美学项（不强制先查后画，AI 自绘图不带文字）。美学模块（`kernel/styles/`、`kernel/visual-intent.md`、`kernel/composition.md`、`kernel/typography.md` §5、`kernel/render-qa.md` §3/§5/§6）改写自 PPT Master v8.2.0（MIT，Hugo He），署名与改动见 `THIRD-PARTY-NOTICES.md`。

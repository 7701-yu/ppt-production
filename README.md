# ppt-production · 中文 PPT 全流程生产技能（v2.6.7）

一套面向中文演示文稿的 Agent 技能包：把 PPT 当成「有闸门的交付物」——先冻结内容，再冻结视觉，最后才批量生成；母版优先（先有母版资产，页面只写文字），宿主逐页渲染复核（默认 WPS 演示）。

包内另附 3 个可选协作子智能体（`agents/`）：`scene-derive`（只读场景推导）、`text-review`（只读文本审校）、`visual-review`（只读视觉审稿）。**技能本体已自包含**：即使宿主不支持自定义子智能体，只拷 `ppt-production/` 目录也能跑（见 §4）。

- 版本：v2.6.7（2026-12-30）
- 技能根：`ppt-production/`（可直接放进 `~/.agents/skills/`）
- 校验清单：`MANIFEST-v2.6.7.txt`（逐文件 SHA256 + 字节数）
- 许可证：`LICENSE`（MIT，版权人 `ppt-production contributors`）
- 第三方署名：`THIRD-PARTY-NOTICES.md`（改写自 PPT Master v8.2.0 的文件清单与 MIT 全文）

## 0. 来源与背景

- **从实际做 PPT 的经验里总结出来的**：技能里的规则不是凭空设计的，而是来自作者本机真实制作与逐页复盘——自用汇报 / 总结类中文 PPT，以及 2026-12-27 把本技能成品与其他 Agent 的同类成品做的一次横向对照（《PPT 跨 Agent 成品对比分析》）。踩到的坑（封面标题零余量、表注压卡片边线、表格行高被拉满、收尾页页码错位、对比度不足）被逐条变成可检查的判据与母版几何。
- **以本地母版库 + 本地办公软件为基础**：母版是唯一真源（默认 `~/DesignAssets/masters`，每版归档进 `_history`），页面只写文字，位置与格式从版式继承；制作与核对用本机办公软件——**WPS 演示优先**（创建 / 编辑 / 导出渲染），同时兼顾 MS Office 的原生图形与版式能力（内容性图示默认用原生形状组合，SmartArt 作可选补充）。
- **借鉴了公开的技能与方法**：美学模块（风格叶子、视觉意图、构图、字体度量、渲染复核 rubric）改写自开源项目 **PPT Master v8.2.0**（MIT，Hugo He），逐文件改动说明与许可全文见 `THIRD-PARTY-NOTICES.md`；除此之外没有搬运其他项目的脚本、模板、图标或素材。
- **由 AI 协助完成**：规则整理、脚本编写、样张验证与文档撰写都在 AI 编程助手的协助下完成，作者负责定方向、拍板与验收。

## 1. 这是什么

**适用题材**：通用中文 PPT——汇报 / 答辩 / 述职 / 课件 / 项目与产品介绍 / 复盘总结等；不绑定医疗或学术场景（`cases/medical-academic.md` 只是历史案例参考）。

- **通用制作内核 + 每次现场生成一页场景定义**：没有固定场景包 / 模板下拉；开工时按题目材料对 8 个维度（受众 / 内容口径 / 信息密度 / 证据与核对 / 审稿与签收 / 视觉方向与母版 / 阅读模式 / mode）现场写出 `<项目>\_work\scene.md`。
- **优先级**：用户当次要求 > 场景定义；场景定义**不得放宽**八类硬闸门（数字与证据台账、母版继承与非空体检、真机渲染、中文字体 run 级声明、用户签收、原生可编辑图形、配图与许可、单写者 + 母版优先），用户主动放宽某条时记一行。
- **签收两档**：轻量档（自用 / 内部）＝文案 1 次 + 样张与方向合并 1 次 + 交付前整册贴图 1 次；完整档（对外 / 正式）＝文案 + 方向 + 样张 + 交付前整册贴图。
- **渲染核对**：用什么应用做就用什么应用核对（默认 WPS；跨软件对照是可选项）。
- **只读自检（v2.4.0 起）**：`scripts/aesthetic_check.py` 在原有几何 / 溢出 / 字号检查之外新增 5 类检查——文字墨迹压容器边线、单行文本宽度余量、表格行高密度、跨页元素位置一致性、WCAG 对比度；`selftest` 子命令可自测。**报 0 ≠ 视觉通过**，真机渲染与贴图签收仍是硬闸门。
- **配图**：是否用图、用几张在方案阶段作为可选美学项定下，不强制先查后画；AI 自绘图不带文字。
- **流程**：Step 0 场景定义 → Step 0.5 创意方向（方向卡 / 封面概念 / 版式变化草案，没有方向卡不进母版选择）→ Gate 0 需求共探 → Gate 1 brief / 文案签收 → Gate 2 样张（轻量档一并确认方向）→ Gate 3 母版加页 → Gate 3.5 按方案配图 / 美化 → Gate 4 真机渲染复核 → Gate 5 交付。
- 历史案例 `cases/medical-academic.md` 只是参考，不是默认；非医疗题不读不套用。

**不适合**：纯 Word / Excel、单页海报、无关排版咨询。

## 2. 目录结构

```text
ppt-production/                 技能本体（v2.6.7，单拷这个目录即可用）
├─ SKILL.md                    入口：优先级 / 流程地图 / 八类硬闸门 / 创意方向关口 / 文件地图
├─ LICENSE                     MIT 全文
├─ CHANGELOG.md                版本史 + 回滚说明
├─ THIRD-PARTY-NOTICES.md      第三方来源、逐文件改动说明与 MIT 全文
├─ assets/masters/            四份母版：retro-garage-master（v12 复古机车，14 版式）/ standard-master（通用冷白）/ charcoal-orange-master（炭黑橙）/ midcentury-walnut-master（暖胡桃）
├─ assets/masters/previews/    四份母版的版式样张（每份 contact-sheet.png 拼图 + <母版名>-layouts.pptx 样张册）
├─ assets/masters/palettes/    四份母版气质文件（standard / charcoal-orange / midcentury-walnut / retro-garage 各一份 json：色值 + 标题标记 / 页眉带 / 封面构图名 / 标题与数字字族）
├─ kernel/                     18 个内核规则文件 + styles/（_index.md + 9 个风格叶子）
├─ cases/                      _index.md、medical-academic.md（历史案例，非默认）
├─ references/                 creative-director.md（创意总监）、scene-derive.md、text-subagent.md、visual-subagent.md、first-of-kind.md
└─ scripts/                    母版构建 / 版式消费 / 原生图示 / 体检 / 归档 / 只读美学自检 / WPS 渲染 / Office 渲染 / 讲稿字数
agents/                        可选增强：3 个子智能体的 agent.md（MCode 格式）
├─ README.md
├─ scene-derive/agent.md
├─ text-review/agent.md
└─ visual-review/agent.md
```

## 3. 安装

### 3.1 MiniMax Code（MCode，本机推荐）

Windows 路径示例（`<用户>` 换成你的 Windows 用户名；`~` = `C:\Users\<用户>`）：

| 内容 | 放哪 | 示例 |
|---|---|---|
| 技能本体 | `~/.agents/skills/ppt-production/` | `C:\Users\<用户>\.agents\skills\ppt-production\` |
| 子智能体（可选）`scene-derive` | `~/.minimax/agents/scene-derive/agent.md` | `C:\Users\<用户>\.minimax\agents\scene-derive\agent.md` |
| 子智能体（可选）`text-review` | `~/.minimax/agents/text-review/agent.md` | `C:\Users\<用户>\.minimax\agents\text-review\agent.md` |
| 子智能体（可选）`visual-review` | `~/.minimax/agents/visual-review/agent.md` | `C:\Users\<用户>\.minimax\agents\visual-review\agent.md` |

PowerShell 示例（在本仓库根目录执行）：

```powershell
$skills = "$HOME\.agents\skills"
New-Item -ItemType Directory -Force -Path $skills | Out-Null
Copy-Item -Recurse -Force .\ppt-production "$skills\ppt-production"

# 可选：注册 3 个子智能体（只拷 agent.md，不要拷 .agent-instance-id 等本机运行文件）
foreach ($n in 'scene-derive','text-review','visual-review') {
  New-Item -ItemType Directory -Force -Path "$HOME\.minimax\agents\$n" | Out-Null
  Copy-Item -Force ".\agents\$n\agent.md" "$HOME\.minimax\agents\$n\agent.md"
}
```

- 新注册的子智能体需**新开会话**才会出现在 Agent 列表。
- MCode 下用 `task(agent_name='scene-derive' / 'text-review' / 'visual-review', prompt=...)` 委派；**不要传 model / effort**（模型与档位写在各自 `agent.md` 的 frontmatter 里）。

### 3.2 其它 Agent 宿主（Qoder / Claude Code / Codex 等）

1. 只拷 `ppt-production/` 到宿主的 skill 目录（或把 `SKILL.md` + `kernel/` 作为上下文入口加载）。**没有自定义子智能体也能工作**：`references/` 里有三份回退提示词；没有 `scene-derive` 时主线按 `kernel/scene-derivation.md` §1 自判。
2. `agents/` 里的 `agent.md` 是 MCode 格式（frontmatter 含 `x-mavis`、`model: minimax/MiniMax-M4`、`tools` 列表等）；其它宿主**只取 `---` 之后的正文提示词**，按自己的子智能体格式包装并只给只读工具。
3. **母版从仓库取**：仓库随包发布四份母版 `ppt-production/assets/masters/`，第三方环境先把它们复制到 `~/DesignAssets/masters/`，再按 `kernel/masters.md` 的库根路径使用（不复制就卡在「选母版」一步）。四份的气质与适用题材：
   - `retro-garage-master.pptx`（v12，14 版式）复古机车车库（暖纸 + 赛车红 + 黄铜）——年代 / 机械 / 工业 / 老物件的复古叙事题；**注意 `封面｜四缸条`（四气筒）与 `封面｜定妆照`（机车照）是机车专属图形，不跨题材复用**（`masters.md` §1.2）。
   - `standard-master.pptx` 通用冷白，无题材专属图形——通用题（候选之一，不默认）。
   - `charcoal-orange-master.pptx` 炭黑 + 活力橙，力量 / 活动向——运动、活动、年轻向汇报。
   - `midcentury-walnut-master.pptx` 暖胡桃中古家居——家居、生活方式、暖木调。
   题目不匹配任何一份时新建项目专用母版（派生母版必删与本题材无关的主题版式，图形与版式名一起删）。
   每份母版配**版式样张**——母版是 0 页模板（只带版式），单独打开看不到任何页面；看样张就知道目录 / 章节页 / 收尾 / 正文各变体长什么样：`ppt-production/assets/masters/previews/<母版名>/contact-sheet.png`（拼图，带版式名）与 `<母版名>-layouts.pptx`（样张册，每版式 1 页）。示例文字只示版式结构、不是内容。
   每份母版另配一份**气质文件**（`ppt-production/assets/masters/palettes/<名称>.json`）：色值 `colors`（18 个标准 token 键；charcoal-orange 另带附加点缀键 `yellow` = `#FFC53D`）+ 四组开关——`title_marker.enabled` 标题标记（有/无）、`header_band.enabled` 页眉带（有/无）、`cover_composition` 封面构图名（`封面` / `封面｜四缸条` / `封面｜定妆照`）、`type_families` 标题与数字字族。用 `python scripts/build_master_asset.py <输出目录> --palette <名称>` 即可按该气质重建配色（`--list-palettes` 列出四份；优先级 `tokens.json` > `--palette` > 内置默认）。现役四份母版 pptx 不因气质文件改动（`kernel/masters.md` §1.3）。
4. 素材库与唯一母版库默认在 `~/DesignAssets`（母版库 `~/DesignAssets/masters`，可用环境变量 `PPT_MASTER_LIBRARY` 或 `archive_master.py --library` 改道）；office-mcp 回退路径默认 `~/.minimax/mcp/office-mcp/server.py`（环境变量 `OFFICE_MCP_SERVER` 可覆盖）。换成你的目录即可，详见 §5。

## 4. 子智能体怎么配合

主线（主会话）始终保留：场景判断、视觉决策、母版、pptx 写入、最终验收；**同一时间只有一个 pptx 写者**。

| 角色 | 是否必须 | 作用 | 何时派 | 回退（没注册时） |
|---|---|---|---|---|
| 主线 | 必须 | 全流程执行、落盘 `scene.md`、写 pptx、交付 | 始终 | — |
| `scene-derive` | 可选增强 | 只读读题目与材料，输出 8 维场景定义草案（≤1 页） | 只在大题（≥15 页 / 多份长材料 / 正式评审 / 对外）、陌生题或分歧大时；每任务最多 1 次 | 主线自判；或 `references/scene-derive.md` 交通用只读子任务 |
| `text-review` | 可选增强 | 只读语言审校：去 AI 味，改标题 / 上屏文案 / 讲稿；不改事实数字、不写文件 | 本次 `scene.md` 要求文本审校时（默认要） | `references/text-subagent.md` 作 `general-purpose` 提示词 |
| `visual-review` | 可选增强 | 只读视觉审稿：候选模式给 2–3 个方向卡；质检模式查素材许可 / 空区 / 图文碰撞 / 极性 / 字号 | Gate 1 候选、Gate 2 样张复核、Gate 3.5 美化检查 | `references/visual-subagent.md` 作 `general-purpose` 提示词 |

- 三个角色都是**只读**：不写文件、不写 pptx、不落盘 `scene.md`；输出由主线复核后采用并落盘。
- 自绘图片不委派子智能体：方案阶段定了要配图后，由主线直接用 `image-generation:image-generation` 技能生成并标「示意图」、**不带文字**；素材库与外部图是可选来源，不强制先查后画。
- **「上传 GitHub 时子智能体要不要一起写进去？」结论**：要写进仓库，但分两层——
  1. **提示词层（必须，已内置在 `ppt-production/references/`）**：`scene-derive.md`、`text-subagent.md`、`visual-subagent.md`。任何宿主只拷 `ppt-production/` 就能按提示词退化执行；
  2. **注册层（可选增强，`agents/`）**：MCode 可直接拷贝的 `agent.md`（含只读工具、模型 / effort 配置）。其它宿主只取正文提示词。不上传 `.agent-instance-id` 等本机运行态文件。
- 各 Agent 的职责边界、配置摘要、换机器注意点见 `agents/README.md`。

## 5. 依赖与本机专有项（换 Agent / 换机器要换什么）

| 依赖 | 用在哪 | 本机情况 | 换其它 Agent / 机器怎么办 |
|---|---|---|---|
| 自定义子智能体机制（`task` + `agent_name`） | `scene-derive` / `text-review` / `visual-review` | MCode `~/.minimax/agents/` | 用宿主的子任务 / agent 工具；没机制就按 `references/` 三份回退提示词直接做，或不派 |
| WPS MCP（`wps-office`）或 `office-mcp` | 页面生成、母版元素、讲稿备注（调用链见 `kernel/toolchain.md` §3） | MCode 本机已注册 | 换宿主自己的 Office / PPTX 工具，或直接用 `scripts/deck_builder.py`（python-pptx）建页；要替换 `kernel/toolchain.md` 里的工具名与调用 |
| **WPS 演示（默认宿主）** | Gate 4 真机渲染 `scripts/render_pptx_wps.py`；SmartArt 生成与改字；`verify_master_inheritance.py` 的渲染对照 | Windows + 本机已装 WPS 12.1.0.30323（用户级 `%LOCALAPPDATA%\Kingsoft\WPS Office\...\office6\wpp.exe`）；脚本按注册表 App Paths 自动找 `wpp.exe`，可用 `WPS_EXE` 覆盖 | 换机器先装 WPS；无 WPS 时用 `--engine office` 或换等效导出方案，并在交付说明写明渲染宿主与限制，不能假装通过 |
| Microsoft Office（PowerPoint，**可选**） | 跨软件兼容核对：`render_pptx_wps.py --engine office`（内部调 `render_pptx.ps1`） | 本机已装 Office16（16.0.20326.20158） | **没有 MS Office 也能跑完整流程**；`render_pptx.ps1 -OfficeExe "<你的 POWERPNT.EXE>"` 可指定路径。注意本机 Office 的 SmartArt 引擎不可用（`Application.SmartArtLayouts` 报 `Object does not exist`），SmartArt 只能用 WPS 生成 |
| office-mcp `server.py`（可选） | `verify_master_inheritance.py` 在 WPS 不可用时的渲染回退 | 默认 `~/.minimax/mcp/office-mcp/server.py`（环境变量 `OFFICE_MCP_SERVER` 可覆盖） | 可选：默认走 WPS（`PPT_RENDER_ENGINE=auto`），office-mcp 只是回退；两者都没有时脚本只跑 XML 检查并提示 |
| `image-generation:image-generation` 技能 | 找不到现成素材时主线自绘示意图 / 图标 | MCode 技能 | 换宿主自带的文生图 / 绘图工具；规则只要求主线直接生成并标「示意图」，不委派画图子智能体 |
| 素材库 `~/DesignAssets` | 母版 `masters/`、模板 `templates/catalog.json`、素材 `manifest.json`、检索 / 入库脚本 | 作者本机私有素材库，**未打进本包**；**四份母版（`retro-garage-master` v12 / `standard-master` / `charcoal-orange-master` / `midcentury-walnut-master`）例外，随包在 `ppt-production/assets/masters/`** | 建自己的素材库（或直接用默认路径 `~/DesignAssets`）；母版库可用 `PPT_MASTER_LIBRARY` / `--library` 改道；可用 `scripts/build_master_asset.py` 生成 `<素材库>\masters\standard-master.pptx` 作起点（默认母版名保留，或在 `kernel/masters.md` 登记你的母版） |
| Python 3 + `python-pptx` | `scripts/*.py` | 本机 Python 3.12 + python-pptx 1.0.2 | `pip install python-pptx`；其余依赖见各脚本 import |
| Pillow | `scripts/aesthetic_check.py` 的字体度量（找不到字体时自动退化为估算） | 本机 Pillow 13.0.0 | `pip install pillow`；不装也能跑，只是文本测量退化为「全角 1.0em / 半角 0.5em」估算 |
| Windows PowerShell 5.1 | `scripts/render_pptx.ps1` | Windows | Linux / macOS 改用等效的 PowerPoint / LibreOffice 导出脚本 |
| 字体：**Noto Sans SC**（思源黑体，SIL OFL 1.1 开源）/ Times New Roman | `kernel/typography.md` 硬约束、脚本默认字体 `font_cn` / `font_en` | 本机 `C:\Windows\Fonts` 已装 Noto Sans SC（Regular / Bold / Medium，v2.002）；Windows 并不自带 | 换机器先装 Noto Sans SC（Google Fonts `fonts.google.com/noto/specimen/Noto+Sans+SC` 或 `github.com/notofonts/noto-cjk/releases`，免费 OFL）；或在项目 `tokens.json` 改用对方已有字体（开源备选 思源宋体 / 霞鹜文楷，系统自带 宋体 / 黑体 / 等线作备选），西文按机构规范。**微软雅黑等商业字体不作默认** |
| 本机路径 | `kernel/masters.md`、`kernel/asset-policy.md`、`agents/*/agent.md`（素材库与技能扫描路径）、`scripts/verify_master_inheritance.py`、`scripts/render_pptx.ps1` | v2.4.0 已脱敏：统一写 `~/DesignAssets`、`~/.agents/skills`、`~/.minimax/...`（Windows 即 `C:\Users\<用户名>\...`），不再出现作者用户名 | 按上表替换；不影响技能规则逻辑 |

> `cases/medical-academic.md` 里提到的素材文件名 / 许可只是历史案例记录，素材本体不在本包。

## 6. 快速上手

对 Agent 说一句，例如：

> 「用 ppt-production 技能，把这份材料做成一份 12 页的汇报 PPT，投屏汇报。」

Agent 会按 `SKILL.md` 的流程地图走：

1. 看材料判断起点 → 写一页 `_work\scene.md`（8 维，随 brief 第 1 页给你）；
2. Gate 0 需求共探六问 → Gate 1 brief + 逐页 5 行 + 讲稿 + 数字冻结表 + 方向卡 + 配图方案（签收按档位：完整档文案与方向分开，轻量档文案一次、方向并入样张）；
3. Gate 2 3 页样张（贴图给你看）→ 你签收（轻量档同一次确认方向）；
4. Gate 3 打开母版 → 按版式逐页只写文字 → 母版继承 / 非空体检；
5. Gate 3.5 按方案配图（可以一张不用）→ 美化 1–2 轮；
6. Gate 4 宿主逐页渲染 PNG（默认 WPS）→ 修 H/S 硬伤 → 贴图签收；
7. Gate 5 交付 pptx + brief + 台账 + 预览 + 交付说明。

最小依赖提示：只想先跑通流程，至少准备 Python + python-pptx 和一份母版资产（`kernel/masters.md` 默认名 `standard-master.pptx`）；真机渲染闸门需要 Windows + **WPS 演示**（默认）或 Microsoft Office（可选，`--engine office`）。完整规则见 `ppt-production/SKILL.md` 与 `ppt-production/kernel/`。

## 7. 版本、备份与回滚

- 当前：`ppt-production` **v2.6.7**（2026-12-30）。版本史与权威位置对照见 `ppt-production/CHANGELOG.md`。
- 变更前备份（v2.3.1 改动前）：技能目录 zip `ppt-production-v2.3.0-2026-12-27.zip`（v2.3.0 全量，171,004 字节，存于任务 artifacts `fe5b4041-PPT-技能母版归档规则\`，未随包上传）；v2.3.0 及更早的备份记录见 `CHANGELOG.md` 对应条目。
- 一致性：`MANIFEST-v2.6.7.txt` 记录本包每个文件的 SHA256 与字节数；`ppt-production/` 与作者本机 `~/.agents/skills/ppt-production`（v2.6.7，含 `LICENSE`、`scripts/make_master_previews.py` 与 `assets/masters/palettes/` 四份气质文件，排除 `__pycache__`）+ `assets/masters/` 四份母版与 `previews/` 样张逐文件哈希一致；`agents/*/agent.md` 的提示词正文与本机注册版一致，但**路径写法已脱敏**（`~/DesignAssets`、`~/.agents/skills/...`），因此与 `~/.minimax/agents/<name>/agent.md` 不是逐字节相同。
- 升级：覆盖 `ppt-production/` 前先备份旧版；改 `kernel/` / `cases/` 规则时同步更新 `CHANGELOG.md` 并重新生成清单。

## 8. 已知限制

- 语言 / 字体：为中文 PPT 设计，中文默认 **Noto Sans SC**（思源黑体，SIL OFL 1.1 开源；开源备选 思源黑体 / 思源宋体 / 霞鹜文楷，系统自带 宋体 / 黑体 / 等线可作备选；**微软雅黑等商业字体不作默认**），西文 Times New Roman；英文 / 多语种演示需自行调整 `kernel/typography.md`。收件人机器未装 Noto Sans SC 时请附安装说明或嵌入字体。
- 母版唯一库与版本归档（v2.3.1 定，v2.4.0 改路径写法）：技能强制把每次新建 / 修改的母版在 `MASTER_RESULT: PASS` 后归档到唯一母版库 `~/DesignAssets/masters/_history`（`scripts/archive_master.py`，永不覆盖并登记 `_history/INDEX.md`），跨 Agent 平台通用；库路径可用 `PPT_MASTER_LIBRARY` / `--library` 改道，宿主没有该库时先向用户确认映射，不静默改道。
- 母版几何（v2.4.0 / v2.4.1，历史；现役 retro-garage 见上）：三份现役母版升 v3——封面标题 36pt / 520pt 框（≤13 个全角字留 ≥10% 余量）、表注 15pt 高 / 9pt 字、收尾页页码与正文页对齐；charcoal-orange 另升 v4，把目录号从 `#FF6A3D` 调深到 `#F4501F`（20pt 大字 WCAG 3.49:1）。母版本体不在包内，新用户用 `scripts/build_master_asset.py` 生成即得到同样几何。
- 只读自检（v2.4.0）：`aesthetic_check.py` 新增 5 类检查与 `selftest`；文本宽度与墨迹是**估算值**，比 WPS 实际排版宽约 1%（宁可误报不漏报），报 0 不等于视觉通过。
- 母版字体与标题区：v2.3.0 已把本机两份现役母版（standard-master / charcoal-orange-master）的主题与全部 run 级中文字体改成 **Noto Sans SC**（西文 Times New Roman，包内微软雅黑 0 处），并把目录与四个正文版式的标题区从整幅大色块改成「标题色标 + 细线 + 短强调线 + 留白」；`scripts/build_master_asset.py` 的默认版式同步改成同样的轻标题区。母版本体不在包内，新用户用 `build_master_asset.py` 生成即可。
- 母版资产：**v2.6.4 起四份母版随包发布**（`ppt-production/assets/masters/`：`retro-garage-master` v12（v2.6.5 页眉单标记 + 密排紧凑）/ `standard-master` / `charcoal-orange-master` / `midcentury-walnut-master`，第三方环境复制到 `~/DesignAssets/masters/` 即用；`retro-garage-master` 14 版式，含两个封面概念 `封面｜四缸条` / `封面｜定妆照`——机车专属图形，不跨题材复用；旧版 `封面｜全幅标题` 已移除）。四份母版各配一份**气质文件**（`ppt-production/assets/masters/palettes/*.json`，v2.6.7：色值 + 标题标记 / 页眉带 / 封面构图名 / 标题与数字字族四组开关），`scripts/build_master_asset.py --palette <名称>` 按它切配色重建；其余母版与素材库不在包内：默认母版名 `standard-master` / `charcoal-orange-master` 及素材库检索脚本属于作者本机 `DesignAssets`；新用户需自备或用 `scripts/build_master_asset.py` 生成。
- 真机渲染默认依赖 Windows + **WPS 演示**（`scripts/render_pptx_wps.py`）；**用什么应用做就用什么应用核对**，MS Office 只在用 Office 制作或需要跨软件对照时用（`--engine office`，可选项）。WPS 自动化**不是无窗口的**：`/Automation` 会拉起一个可见的「WPS 演示」窗口，`app.Visible` 不能设为 False。两个宿主都没有时无法满足 Gate 4 硬闸门，只能降级并在交付说明写明。
- **内容性图示默认用原生形状组合**（`scripts/figure_builder.py` 或自写原生形状，字体 / 颜色 / 节点数 / 间距全可控）。**SmartArt（智能图形）只是可选补充**：只在用户明确要求、或快速原型且版式默认节点数刚好合适时用；用前必须先把主题字体改成 Noto Sans SC（SmartArt 文字只随主题字体，run 级声明不生效），并在交付说明写明用了哪个版式及版式限制。实测限制：WPS COM 可插入 134 个中文版式并改节点文字，但**不能加节点**、**不能设配色与快速样式**；本机 MS Office 的 SmartArt 引擎不可用（能打开并渲染，改文字 E_FAIL）；python-pptx 无 SmartArt API（往返保存零丢件）。
- WPS 渲染与 Office 的已知差异：深色版式的线性渐变背景两边渲染不同（Office 有斜向亮带，WPS 更平）；字体一致无回落。WPS 新建稿的主题字体默认是 **Arial + 微软雅黑**，必须先改成项目字体。
- WPS MCP / office-mcp 工具名与调用链是作者本机实测（2026-12）；换机器或 WPS 版本可能不同，需按 `kernel/toolchain.md` 重新探测。
- `agents/*/agent.md` 含 MCode 专有 frontmatter（`x-mavis`、`model: minimax/MiniMax-M4`、`tools`、`mcpServers`）与作者本机路径（素材库、技能扫描路径）；其它宿主只取正文提示词并自行替换配置。
- `references/scene-derive.md` 与 `agents/scene-derive/agent.md` 提示词正文一致（仅案例索引路径写法不同）；改动时两处一起改。
- `kernel/scene-derivation.md` §2 的 `scene.md` 示例仍沿用「院内评审」样例（示例，非默认；可先按 §1 表自写）。
- 只有一个历史案例卡（`cases/medical-academic.md`）；没有固定场景包，场景判断每次现场做。
- 本包 v2.2.0 做了：`scripts/aesthetic_check.py` 语法检查 + 两个最小样例（干净母版稿 H0/S0、故意违规稿 H7/S6）+ 一份真实 14 页母版稿只读冒烟（H1/S0）；`deck_builder.py` 的 `main()` 自检入口修复。未执行真实 PPT 端到端渲染回归；`aesthetic_check.py` 的溢出 / 孤字是估算，最终以真机渲染为准。
- 未随包提供任何素材文件、母版 `.pptx`、备份 zip 或本机运行态文件（`.agent-instance-id` 等）。

## 9. 许可与来源

- 本技能（`ppt-production/` 全部规则文本、脚本与案例）由作者自建：规则来自作者实际做 PPT 的经验与复盘，在 AI 编程助手协助下多轮实测打磨而成（来源与背景见 §0）。
- **v2.2.0 起含改写自第三方开源项目的内容**：PPT Master v8.2.0（https://github.com/hugohe3/ppt-master ，作者 Hugo He，MIT License，Copyright (c) 2025-2026 Hugo He）。改写范围、逐文件改动说明、未复制内容与 MIT 全文见 `THIRD-PARTY-NOTICES.md`（技能目录内另有一份，单拷 `ppt-production/` 也自带）。
- 此前版本（≤v2.1.2）只参考过 PPT Master 的三项做法（阅读模式三档字号锚点、量化色彩 / 极性底线、mode × visual_style 解耦），未复制其代码或文字；包内出现的 `ppt-master-out` 只是工作目录名。
- 未复制 PPT Master 的任何脚本、模板、图标、SVG 引擎与 753 页构图研究库；`scripts/aesthetic_check.py` 为本技能独立编写（依赖 python-pptx 与 Pillow，均未打包）。
- `cases/medical-academic.md` 中出现的图片文件名与 CC BY 等许可字样是作者本机素材库的历史记录，素材本体不在包内。
- **本包以 MIT License 发布**（根目录 `LICENSE`，版权人 `ppt-production contributors`；技能目录内另带一份，单拷 `ppt-production/` 也自带）。包内改写自 PPT Master v8.2.0 的部分按其原始 MIT 许可（Copyright (c) 2025-2026 Hugo He）继续适用，署名与全文见 `THIRD-PARTY-NOTICES.md`。
- `scripts/` 使用 python-pptx 等第三方库（按其自身许可使用，本包未打包这些库）。

## 10. English quickstart

`ppt-production` is a Chinese-first, end-to-end PPT production skill (v2.4.1). It combines a generic production kernel with an on-the-fly one-page scene definition (`_work/scene.md`), eight non-negotiable gates (evidence ledger, master inheritance, host rendering, run-level CJK font declaration, user sign-off, native editable graphics — native shape compositions by default, charts for data, SmartArt only as an optional extra — imagery decided at plan time + licensing, single writer + master-first), and optional read-only sub-agents (`scene-derive`, `text-review`, `visual-review`). The user's explicit request always outranks the scene definition, which may never relax a gate; sign-off comes in a light tier (internal use) and a full tier (external / formal); rendering is checked with the same app that produced the deck.

- Install: copy `ppt-production/` into your agent's skills directory (MCode: `~/.agents/skills/ppt-production`); optionally copy `agents/<name>/agent.md` into `~/.minimax/agents/<name>/agent.md`.
- Without custom agents: use the fallback prompts in `ppt-production/references/` (`scene-derive.md`, `text-subagent.md`, `visual-subagent.md`), or let the main line self-judge.
- Dependencies: python-pptx, **WPS Office as the default render host (`scripts/render_pptx_wps.py`)** with Microsoft Office optional and only for cross-software checks (`--engine office`), a WPS/MCode MCP or your own PPTX tooling, the `image-generation` skill for self-drawn diagrams, a local asset library (`~/DesignAssets` by default, not bundled; the master library can be redirected with `PPT_MASTER_LIBRARY`), and the open-source CJK font **Noto Sans SC** (SIL OFL 1.1) used by default for Chinese — install it on the rendering machine or change `font_cn` in `tokens.json` (Microsoft YaHei and other commercial fonts are not default).
- License: MIT (`LICENSE`, copyright `ppt-production contributors`); parts of the aesthetics modules are adapted from PPT Master v8.2.0 (MIT, Hugo He) — see `THIRD-PARTY-NOTICES.md`.

上传 GitHub 的步骤与复核命令见 `UPLOAD-CHECKLIST.md`。

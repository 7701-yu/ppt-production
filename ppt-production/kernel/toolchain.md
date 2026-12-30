# 角色、Agent 与工具链

权威范围：角色边界、Agent 注册与委派、平台工具、WPS 坑、通用纪律、失败与回退。

## 1. 角色

| 角色 | 做什么 | 不做什么 |
|---|---|---|
| 主线 | 场景判断、视觉决策、母版、pptx 写入、最终验收 | 不把视觉决策外包 |
| 文本子智能体 `text-review` | 去 AI 味、标题 / 上屏文案 / 讲稿改写、改动表、需核清单 | 不改事实 / 数字 / 来源，不写文件 |
| 视觉子智能体 `visual-review` | 候选模式：Gate 1 给 2–3 个方向卡；质检模式：查素材许可、空区、图文碰撞、图库感 | 不写 pptx，不做最终拍板；两模式不混用 |
| 场景推导子智能体 `scene-derive` | 开工时判断「这次按什么口径做」，出 8 维取值草案 | 只读、不落盘、不审稿、不看渲染图；每任务最多 1 次 |
| 研究子智能体 | 找来源、补事实、列证据等级 | 不写 pptx |
| 出图 | 无独立子智能体：方案阶段定了要配图后，由**主线直接**用 `image-generation:image-generation` 技能生成（标「示意图」、不带文字）；素材库与外部图是可选来源，不强制先查后画 | 不委派画图子智能体；不改 pptx / 文案 / 版式 |

- **不设独立「美化决策智能体」**：小体量 PPT 两个决策者会造成风格漂移；美化由主线做，视觉只读。
- 默认合并「方向候选 + 素材质检」为一个视觉 Agent，用两种互斥模式；大 deck（≥15 页或需两套视觉）再拆回两个只读角色。
- 主线始终保留：场景判断、视觉决策、pptx 写入、最终验收。
- **子智能体是增强项，不是必需项（v2.5.0）**：宿主没有子智能体时，主线按 `references/text-subagent.md`、`references/visual-subagent.md`、`references/scene-derive.md` 的提示词自查，并在交付说明标「未用子智能体审校/复核」。单 Agent 的最低校验集见 §6。

## 2. Agent 注册与委派

| 角色 | MCode（`~/.minimax/agents/`） | Qoder（`~/.qoder-cn/agents/`） |
|---|---|---|
| 文本审校 | `text-review`（显示名 文本审校） | `文本审校.md` |
| 视觉 | `visual-review`（显示名 视觉） | `视觉.md` |
| 场景推导 | `scene-derive`（显示名 场景推导） | 未注册 → 主线自判或 `references/scene-derive.md` 交通用只读子任务 |

- 角色规则以各自 `agent.md` 为唯一权威；`references/text-subagent.md`、`references/visual-subagent.md` 只是会话未加载该 Agent 时的回退提示词。
- MCode：用 `task` 工具委派，`agent_name` 传稳定名；**不传 model / effort**（模型与档位写在 Agent 自己的配置里）。视觉要在提示里写明模式（候选 / 质检）；场景推导的派发规则见 `scene-derivation.md` §3。
- Qoder：用 Agent 工具按名称委派。
- 两边都未加载时，退回 `general-purpose` + 对应 reference 提示词。
- 新注册的 Agent 需要新会话才会出现在列表里。
- `asset-drawer`（画图）仍在系统 Agent 列表中、文件保留未删除，但**本技能不再委派它**。

## 3. 平台工具

| 能力 | MCode（本机） | Qoder |
|---|---|---|
| 页面生成 | `office-mcp`（已注册，静默文件级写入）或 `wps-office` MCP 的 `wps_ppt_*` 工具 | Office MCP：`begin_deck`、`put_page`、`check_deck`、`put_image`、`save_document` |
| 母版元素 | `wps_ppt_get_slide_master`、`wps_ppt_add_master_element`、`wps_ppt_set_master_background` | 同左 |
| 导出 PNG | **默认** `scripts/render_pptx_wps.py`（WPS 演示，`/Automation` + ROT）；`--engine office` 走 `render_pptx.ps1`（真实 MS Office；用 Office 制作的稿子用它核对，跨软件对照是可选项） | 同左 |
| 讲稿备注 | `wps_ppt_set_slide_notes` / `wps_ppt_add_speaker_notes` | Office MCP 同类工具 |

MCode 上已注册 `office-mcp`（stdio，7 个工具）：文件级读写走 python-pptx / python-docx / openpyxl，天然不启动应用、无窗口；COM 只用于导出与 SmartArt，按 `render_pptx_wps.py` 的引擎选择走 WPS（默认）或真实 MS Office。改动 `server.py` 后需重载该服务才生效。

### wps_ppt_* 实测可用调用链

| 用途 | 工具 | 实测 |
|---|---|---|
| **定位文稿（必做第一步）** | `wps_ppt_open_presentation`（传 filePath） | OK，确定性最好；打开后所有操作都命中该文稿 |
| 查看已开文稿 | `wps_ppt_get_open_presentations` | OK |
| 建页 | `wps_ppt_add_slide`（带 title / content） | OK，正文直接走 content 参数 |
| 改标题 | `wps_ppt_set_slide_title` | OK |
| 设版式 | `wps_ppt_set_slide_layout` | OK |
| 加形状 | `wps_ppt_add_shape` | OK |
| 加文本框 | `wps_ppt_add_textbox` + `wps_ppt_set_textbox_text` | OK |
| 复制页 | `wps_ppt_copy_slide` | OK，页数随之 +1 |
| 读页信息 | `wps_ppt_get_slide_info` | OK，列出元素与文本 |
| 写讲稿备注 | `wps_ppt_set_slide_notes` | OK |
| 存盘 | `wps_common_save_as`（filePath + format） | OK |
| 导出 PNG | `wps_ppt_export_slide_as_image` | OK，1280×720 实测正常 |
| 关闭 | `wps_ppt_close_presentation` | OK |
| 读母版 | `wps_ppt_get_slide_master` | OK |

### wps_ppt_* 里没有的能力（实查，2026-12-26）

- **没有 SmartArt / 智能图形插入工具**。`wps_ppt_create_flow_chart`、`wps_ppt_create_org_chart` 是用形状拼的，产物不是 `ppt/diagrams/*` 图示部件；SmartArt 走 WPS COM 脚本（`master-first.md` §6.2）。
- 没有占位符创建工具（旧结论不变）。

### WPS COM 实查表（`render_pptx_wps.py` 与 `master-first.md` §6.2 用）

| 用途 | 调用 | 实测 |
|---|---|---|
| 附加实例 | `Popen([wpp.exe, "/Automation"])` + `GetActiveObject("KWPP.Application")`，校验 `app.Path` 含 kingsoft/wps | OK |
| 打开文稿 | `Presentations.Open(src, True, False, False)` | OK |
| 导出逐页 PNG | `pres.Export(dir, "PNG", 1280, 720)` 或 `Slides(i).Export(path, "PNG", 1280, 720)` | OK，文件名 `幻灯片N.PNG` |
| 导出 PDF | `pres.SaveAs(path, 32)` | OK |
| 建页 / 加形状 / 加文本框 | `Slides.Add(i, 12)`、`Shapes.AddShape`、`Shapes.AddTextbox` | OK |
| 母版 | `ApplyTemplate(母版.pptx)`、`CustomLayouts.Add(12)` | OK（`AddPlaceholder` 仍 E_FAIL） |
| SmartArt 插入 | `app.SmartArtLayouts(i)` + `Shapes.AddSmartArt(layout, l, t, w, h)` | OK，134 个中文版式 |
| SmartArt 改字 | `SmartArt.AllNodes(i).TextFrame2.TextRange.Text` | OK |
| SmartArt 改名 | `shp.Name = "fig|…"` | OK（`audit()` 放行 `fig|` 前缀） |
| SmartArt 加节点 | `Nodes.Add()` / `AllNodes.Add()` / `Nodes(1).AddNode()` | ❌ E_FAIL / RPC_E_SERVERFAULT |
| SmartArt 配色 / 快速样式 | `sa.Color` / `sa.QuickStyle` 赋值 | ❌ RPC_E_SERVERFAULT（集合可读：38 色 / 5 样式） |
| 窗口 | `app.Visible` 读 / 设为 False | 读 True；设 False ❌ E_FAIL → 自动化期间有可见 WPS 窗口 |

**两个 WPS 坑（各只写这一处）**：

- `wps_ppt_set_slide_content` 会失败（`Content placeholder not found`）：新建的页面没有 content 占位符。正文请用 `wps_ppt_add_slide` 的 `content` 参数，或 `wps_ppt_add_textbox` 单独加文本框。
- 不要用 `wps_ppt_create_presentation` 建新稿：它返回「新建演示文稿失败: undefined」，但实际已建好一个 0 页空文稿（成功判定要求响应同时含 `success` 与 `data`，而底层 COM 桥只返回 `success`）；而且本机 WPS 常驻多个演示文稿，新建后当前活动文稿会漂移，后续操作可能打到别的稿上。首选 `wps_ppt_open_presentation` 打开目标文件取得确定性目标；确需新建时，先 `wps_ppt_get_open_presentations` 看清楚，再用 `wps_ppt_set_active_target`（name 传完整文件名）锁定目标。

批量写用 `wps_ppt_copy_slide` 复制原型页，避免逐页临时新造版式。

## 4. 通用纪律

- WPS MCP 先在副本上探测：读母版 → 加页脚 → 加 2 页 → 导出验证继承；不直接切成品（步骤见 `master-notes.md`）。
- 同一文件不并行写；写入与质检分离；文件保存成功后才算交付。
- 外部重开后先 `read_context` / `read_slide`；先确认 `slideIndex`；px × 9525 复核。
- 生成后先结构检查再渲染：MCode 用 `wps_ppt_get_slide_count` + `wps_ppt_get_slide_info`（或 `deck_builder.py` 的 `audit()`），Qoder 用 `check_deck`。
- 同一时间只有一个 pptx 写者。

## 5. 失败与回退

- 页面生成失败：改用 python-pptx 文件级写入（`deck_builder.py`）或 WPS MCP；仍失败再用真实 MS Office（`/Automation` + ROT）。
- 附加真实 Office 超时：先清掉**无可见窗口**的 POWERPNT 残留（判据见 `master-notes.md`），再重试；或直接改用默认的 WPS 引擎。
- 导出时出现 WPS 窗口属正常（WPS `/Automation` 会拉起可见窗口）；但如果**没有**显式启动 wpp.exe 就冒出 WPS，说明走了被劫持的 `PowerPoint.Application` ProgID，改用 `scripts/render_pptx_wps.py`。
- COM 自定义版式失败：退回「版式原型页 + 复制页」，并在交付说明写明。
- WPS MCP 可用时：先在副本上探测母版元素 / 布局继承；未验证前不切整册。
- 渲染发现断行 / 遮挡：只修具体页；修完重新渲染该页。
- 用户未回答选项：按推荐默认执行，并在 brief 标注「按推荐默认」。

## 6. 宿主适配与最低校验集（v2.5.0）

不同客户端能力不一样；开工在 `scene.md` 记一行，只做得到的事，做不到的如实写。

| 能力 | 记法 | 做不到时怎么办 |
|---|---|---|
| 写本地文件 | ✓ / ✗ | 不能写时把 scene / brief / 台账直接内联在对话里，仍可继续 |
| 跑 python（audit / aesthetic_check） | ✓ / ✗ | 不能跑时逐页人工核占位符 / 字体 / 形状并逐页看图；交付说明写「未跑结构自检」 |
| 真机渲染 WPS / Office / 无 | WPS / Office / 无 | 无 → `render-qa.md` §1.2：可用宿主自带预览截图作视觉证据，交付说明写「宿主预览，未经真机渲染」，不称已渲染 |
| 子智能体 | 有 / 无 | 无 → 主线按 `references/*.md` 提示词自查；交付说明标「未用子智能体审校/复核」 |
| 交付形态 | pptx / 在线幻灯片 | 在线幻灯片：交付说明写形态、能否导出 pptx / 二次编辑 |

- **对话内直出**：要用户签收的东西一律直接贴在对话里（图 + ≤10 行短文字），永远不让用户「打开本地文件看」；文件只是留档。
- **最低校验集**（任何宿主、单 Agent 都能做，不属于增强项）：1）`deck_builder.py` 的 `audit()`（无 python 时手工核占位符 / 字体 / 形状）；2）`aesthetic_check.py` 只读自检（能跑就跑）；3）逐页看图（宿主预览或真机 PNG）；4）新建 / 更换母版时 `verify_master_inheritance.py` 打印 `MASTER_RESULT: PASS`。多智能体质检、文本 / 视觉子智能体只读复核是增强项。
- 模型能力提高不取消验证：验证解决的是「看不见的问题」（溢出、继承、对比度、真机画面）与自报盲区；脚本能自动化的就自动化，不能自动化的写清楚「未验证」。

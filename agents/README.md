# agents/ —— 3 个可选协作子智能体（MCode 格式）

本目录是 `ppt-production` 技能的可选增强。**技能本体已自包含**：不安装这里的任何 Agent，只拷 `ppt-production/` 也能工作——`ppt-production/references/` 里有三份等价回退提示词，且宿主没有 `scene-derive` 时主线按 `kernel/scene-derivation.md` §1 自判。

## 三个 Agent 一览

| 目录 | 显示名 | 作用 | 是否必须 | 触发时机 | 回退提示词（技能内） |
|---|---|---|---|---|---|
| `scene-derive/` | 场景推导 | 只读：读题目与材料，对 8 维给出本次场景定义草案（≤1 页），不落盘、不审稿、不看渲染图 | 可选 | 仅题目大（≥15 页 / 多份长材料 / 正式评审 / 对外）、陌生题或分歧大时；每任务最多 1 次 | `ppt-production/references/scene-derive.md` |
| `text-review/` | 文本审校 | 只读：去 AI 味，改标题 / 上屏文案 / 讲稿，输出对照表与需核清单；不改事实数字，不写文件 | 可选 | 本次 `scene.md` 要求文本审校时（默认要） | `ppt-production/references/text-subagent.md` |
| `visual-review/` | 视觉 | 只读：候选模式给 2–3 个方向卡；质检模式查素材许可 / 空区 / 图文碰撞 / 极性 / 字号 | 可选 | Gate 1 候选、Gate 2 样张复核、Gate 3.5 美化检查 | `ppt-production/references/visual-subagent.md` |

主线（主会话）负责：场景判断、视觉决策、母版、pptx 写入、最终验收；同一时间只有一个写者。

## 各 Agent 配置摘要（frontmatter）

| Agent | 工具 | MCP | 模型 / 档位 | 上下文 | 说明 |
|---|---|---|---|---|---|
| scene-derive | read, grep, glob, bash（只读解析） | [] | minimax/MiniMax-M4, effort high | 1,000,000 | 只在开工时判断「这次按什么口径做」 |
| text-review | read, grep, glob, web_fetch | [] | minimax/MiniMax-M4, effort medium | 1,000,000 | 角色规则以 `text-review/agent.md` 为准 |
| visual-review | read, bash, grep, glob, web_fetch | [] | minimax/MiniMax-M4, effort medium | 400,000 | 两模式互斥；角色规则以 `visual-review/agent.md` 为准 |

- 这些 frontmatter 字段（`x-mavis`、`model`、`effort`、`tools`、`mcpServers`）是 **MiniMax Code 专有**；换宿主只取 `---` 之后的正文提示词，按宿主格式包装子智能体，并只给只读工具。
- 主线派发时**不传 model / effort**（模型固定在 Agent 自己的配置里）；每角色按技能规则控制调用次数。
- 只读边界：不创建 / 修改 / 删除文件、不写 pptx；`scene-derive` 不写 `_work/scene.md`（主线落盘）；`text-review` 不改事实数字；`visual-review` 不做最终拍板。

## 安装（MCode / Windows 示例）

```powershell
foreach ($n in 'scene-derive','text-review','visual-review') {
  New-Item -ItemType Directory -Force -Path "$HOME\.minimax\agents\$n" | Out-Null
  Copy-Item -Force ".\agents\$n\agent.md" "$HOME\.minimax\agents\$n\agent.md"
}
```

- 只拷 `agent.md`，**不要**拷本机运行态文件（如 `.agent-instance-id`）。
- 新注册的 Agent 需新开会话才会出现在列表里。
- 本机 `~/.minimax/agents/` 下三个 `agent.md` 与本仓库 `agents/` 逐文件一致（见根 `MANIFEST-v2.2.0.txt`）。

## 换机器 / 换宿主要改什么

- `visual-review/agent.md`「资源」：素材库根目录 `~/DesignAssets` → 你的素材库路径（`templates/catalog.json`、`manifest.json`、`scripts/template_search.py`、`scripts/asset_search.py`）。
- `text-review/agent.md`「技能调用规则」：扫描路径 `~/.minimax/skills\*\SKILL.md` 与特殊场景表是作者本机清单，按你的技能目录与可用技能增删。
- `scene-derive/agent.md`：案例索引路径写的是本机技能目录 `~/.agents/skills/ppt-production\cases\_index.md`；换位置时同步改（技能内 `references/scene-derive.md` 已用相对写法 `cases/_index.md`）。
- `model` / `effort`：本机用强模型 M4（场景推导 high；两个审校 medium）；按你的套餐与宿主可用模型调整，技能侧不需要改。

## 与 references 回退提示词的关系

- `scene-derive` 的提示词副本在 `ppt-production/references/scene-derive.md`（正文与 `agents/scene-derive/agent.md` 一致，仅案例索引写成相对路径）；无该 Agent 时主线二选一：① 主线自判；② 把该提示词交给通用只读子任务。
- `text-review` / `visual-review` 的权威角色规则以各自 `agent.md` 为准，`references/text-subagent.md` / `references/visual-subagent.md` 是未加载对应 Agent 时的 `general-purpose` 回退提示词；改角色规则请两处一起改。
- 提示词口径（v2.1.1 起）：数值配额读本次 `_work/scene.md`，未给取 `kernel/scene-derivation.md` §1 保守默认；审校内容为通用检查项，不绑定医疗 / 学术场景（`cases/medical-academic.md` 只在本次引用时参考）。
- 美学口径（v2.2.0 起）：`visual-review` 候选模式写 `kernel/styles/_index.md` 里的风格 id（1 个 lead + 至多 1 个互补，各注明职责）；质检模式可用 `scripts/aesthetic_check.py check <pptx>` 的只读输出作线索，脚本判不了的仍要人眼看；`scene-derive` 第 6 维写风格 id，不自造风格名。

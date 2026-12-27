# 案例：medical-academic

> **历史案例**（来自 v1.4.8 的医疗 / 学术默认，2026-12-26 起不再是默认）；参考条件：题目涉及医学 / 临床 / 学术会议 / 评审 / 综述时可参考；引用时按本次题目取舍，不照搬。

- 日期 / 来源：2026-12-26 · 由 v1.4.8 技能原文搬运（正文不改写）
- 状态：active（历史案例，非默认）
- 用法：场景推导判断题目是医疗 / 学术时读本文件，把取值翻译成 8 维（示例见 §8）；**非医疗题不读、不套用**；不再有「场景包: medical-academic」这种注入格式。
- 边界：本案例只给内容口径与数值，**不得放宽** `SKILL.md` 的八类硬闸门。

## 1. 数字与证据（原 SKILL §4）

- 证据分 A/B：A=政策原文 / 医院官网 / 官方媒体；A-=官方发布经媒体转述；B=行业统计 / 二手报道。
- 文献检索通道与降级顺序见 §3；三段式「取—核—写」科研流程见 §4。台账须记录 PMID + 抓取日期 + 实际使用的通道。
- 结论页只保留 3–5 个关键数字，每个至少双源；其余单源 + 标等级。
- 页面脚注写来源与截止日期；附录列来源、口径、访问日期。
- 不编造数字、不把目标写成承诺、不把「计划」写成「已完成」。
- 讲稿承载解释，页面只留结论与数字。

## 2. 文案配额与风格（原 SKILL §5）

- 常规页正文 ≤5 条，每条 ≤18 字；纯文字页 ≤90 字（标题 / 页脚 / 来源不计）。
- 标题 ≤14 字。
- 讲稿 850–950 字（5 分钟口径）。
- 标题具体、像人说话；避免强制对仗、口号化、空洞拔高、冒号副标题套路、过度确定。
- 「不是…而是…」全文最多 1 次；避免「赋能 / 闭环 / 抓手 / 范式 / 跃迁 / 主战场 / 赛道」等咨询黑话。

已删除的冲突条目（v2.1 起不作参考）：对比页 3+3 条、案例页每卡 ≤2 行数字 + 1 行说明——与「常规页 ≤5 条」自相矛盾。

字体规则属于内核（中西文分开、西文 Times New Roman、run 级声明），不在本案例，见 `kernel/typography.md`。

## 3. 文献检索通道（本机实测 2026-12-07）

| 通道 | 端点 | 实测结论 | 用途 |
|---|---|---|---|
| **NCBI E-utilities（PubMed 官方 API）** | `esearch.fcgi?db=pubmed&retmode=json&term=…` → `efetch.fcgi?db=pubmed&rettype=abstract&retmode=text&id=…` | 稳定 200，可取全库计数与摘要原文（DOI / PMC / 期刊结构化元数据齐全） | **默认通道** |
| Europe PMC REST | `ebi.ac.uk/europepmc/webservices/rest/search?format=json&resultType=core` | 本机 TLS 链路不稳：urllib 抛 `DECRYPTION_FAILED_OR_BAD_RECORD_MAC`，浏览器报 `ERR_SSL_PROTOCOL_ERROR`（同源故障） | **仅备源，必须重试 2–3 次**；不得作默认通道 |
| PubMed 网页版（直连 HTTP） | `pubmed.ncbi.nlm.nih.gov/<pmid>` | **禁用**：HTTP 203 + `cookies-required` 跳转页 | 无 |
| **PubMed 网页版（内置浏览器）** | `mcp_browser` 打开 `pubmed.ncbi.nlm.nih.gov/<pmid>` | **可用**：首屏是 reCAPTCHA「正在检查浏览器」，约 5 秒后自动跳转，之后可读标题、摘要、MeSH、Publication types | 补 E-utilities 拿不到的信息：MeSH、文献类型、参考文献列表、Similar articles、全文入口 |
| **deepseek-search（服务端出口，已配置 key）** | `deepseek_search` / `deepseek_fetch` | **可用**：search 返回排序结果 + 摘要 + 发布日期 + 站点；fetch 抓 NMPA 公告全文成功，绕开本机 cookie 墙与到 `ebi.ac.uk` 的 TLS 故障 | 网页 / 政策 / 中文站点全文抓取。可直读 PubMed 文章页（PMID / PMCID / DOI、文献类型、参考文献、Similar articles），但抽取为扁平 Markdown，**MeSH 词表块不出现**，也不能替代 E-utilities 做计数与去重 |
| Zotero 连接器（已连接） | `mcode-tools connector call connector__zotero__search_items / get_item` | 可用：返回个人库条目的题录 + 摘要 + PMID / DOI + 用户 remark | 个人收藏库补充，只读 |

- 文献检索**一律走 API，不走 PubMed 网页版**：先 esearch 取 PMID 列表，再 efetch 取摘要原文；PMID 与抓取时间都要留档。
- 通道降级顺序：E-utilities（默认）→ 浏览器读 PubMed 页 → Zotero 个人库 → Europe PMC（重试后）；**deepseek 是并行补充通道，不是降级末位**。降级事实写进台账，不得无声替换。
- **deepseek key 接线**：MCP server 读 `~/.config/agents/deepseek.json`，**只认 snake_case 的 `api_key`**（或 `api_key_env` 指名的环境变量）；写成驼峰 `apiKey` 会被静默忽略并报 `No DeepSeek API key is configured`。优先级：环境变量 `DEEPSEEK_API_KEY` > `api_key_env` > `api_key`。配置文件每次调用重新读取，改完立即生效。

## 4. 科研工作流（本机定版 2026-12-07）

三段式：**取证据 → 核证据 → 写证据**，全部只用本地已验证通道。

**一、取（通道优先级）**

1. **PubMed E-utilities（默认）**：`esearch.fcgi` 取 PMID 列表 → `efetch.fcgi` 取摘要 / XML。持续使用必须带 `tool=` 与 `email=`（NCBI polite pool）；分页用 `retstart` / `retmax`，PubMed 单次上限 10,000 条；无 key 时共享限速 3 req/s。
2. **PubMed 网页（内置浏览器通道）**：用 `mcp_browser` 打开文章页，**必须等 reCAPTCHA 自动跳转（约 5 秒）后再读**——只等 2 秒只会拿到「正在检查浏览器」页。用于补 MeSH、Publication types、参考文献列表、Similar articles。
3. **Zotero 个人库**（只读）：`mcode-tools connector call connector__zotero__search_items --args-file <file>`、`get_item`。**用户自己写的 remark / TLDR 要优先读**。
4. **Europe PMC**：仅备源且必须重试。
5. **deepseek-search（并行补充通道）**：服务端出口。读单篇文章页无需等 reCAPTCHA；抓政策与中文站点是绕开本机 cookie 墙的首选；但没有 esearch 的可分页 PMID 列表，**做文献检索仍以 E-utilities 为准**，deepseek 负责定位 PMID / DOI 与原文入口。

**二、核（检索 ≠ 验证）**

- 每条引用核对到原文：标题、PMID / DOI 一致才算核过。`literature-review` 的 `verify_citations.py` 可校验 DOI 注册与 Crossref 元数据，但脚本自述**注册 ≠ 支持论断**，仍需人工确认论断是否被原文支持。
- 区分**记录 / 报告 / 研究**三个计数口径：去重只消除记录重复，同一研究的多篇报告要按研究 ID 归并，不能重复计样本。
- 临床主题用 PICO 立题（人群 / 干预 / 对照 / 结局）；纳入排除标准先写死再筛；筛选要留排除理由。
- 单源主证在页脚标「单源主证」；结论页数字每个至少双源。

**三、写**

- 事实 / 推断 / 预测 / 建议分开写，措辞强度按证据强度校准；资料不足就收窄结论或标注「待核」，不编数字、日期、机制与专家引语。
- 先给中心判断再展开；一页一个结论，页面只留结论与数字，解释留给讲稿。
- 引用格式可用 `systematic-literature-review` 的模板（APA / IEEE / BibTeX）。

**四、留痕（可复现）**

- 每条证据记录：PMID 或 DOI + 标题 + 抓取日期 + 使用的通道 + 等级（A / A- / B）。
- 题录与摘要原文落 `research/abstracts.json`，台账落 `research/sources.md`；检索式与检索日期一并留存。
- 本地已验证的探针脚本：`research/scripts/probe_lit_channels.py`（通道对照）、`probe_eutils_coverage.py`（检索覆盖面计数）、`zotero_summary.py`（Zotero 命中统计）。

## 5. QA 里的医疗专属句

- 不伪造 AI 医院场景、实拍、专家照片。
- 样张口径：像学术分享，还是像器械厂商发布会？
- 结论页 3–5 个关键数字，均有双源。
- 附录来源、口径、访问日期齐全。
- 没有 AI / 医院 / 病理 / 卒中的实拍图时，不要用不相关图硬凑。

## 6. 素材与数值（历史快照 2026-12-06）

| 素材 | 类型 | 许可 | 适合 |
|---|---|---|---|
| `or_room_horizontal.jpg` | 空手术室横图 | CC BY-SA 2.0（改编） | 封面全幅低透明度、收尾纹理 |
| `or_room_vertical_cover.jpg` | 空手术室竖图 | CC BY-SA 2.0（改编） | 封面右侧竖条、收尾深色块 |
| `servier_stethoscope.png` | 听诊器切图 | CC BY 4.0 | 临床 / 监护页点缀 |
| `servier_ecg_machine.png` | 心电图机切图 | CC BY 4.0 | 生命体征 / 监护页 |
| `servier_hospital_bed.png` | 空病床切图 | CC BY 4.0 | 病房 / 围术期页 |
| `medical_icons_three.svg` / `icon_vital_ecg.png` | 医学图标 | project-generated | 少量线性图标 |

- 上表是**历史快照**，可能已过期；现用一律查 `~/DesignAssets\manifest.json` 与 `asset_search.py --status approved`。
- 透明度示例值：封面 8–15%、内容页 15–25%、收尾 20–30%；图标每页 ≤4–5 个；内容页 ≤1 张图。

## 7. 临床蓝白（医疗默认色板）

| 角色 | 色值 |
|---|---|
| 主色 | `#0B3C6E` |
| 辅色 | `#1F6FB2` |
| 强调 | `#2A9D8F` |
| 高亮 | `#E9A23B`（少量） |
| 背景 | `#FFFFFF` |
| 卡片 | `#F2F6FA` |
| 正文 | `#17202A` |
| 弱化 | `#5B6B7B` |
| 边框 | `#D7E2EC` |

适合：论文答辩、科室汇报、评审型演示。避免：整册深色、强艺术风格。

## 8. 翻译成 8 维（示例）

| 维 | 取值 |
|---|---|
| 受众 / 场合 | 学术评审 / 科室汇报 / 答辩，投屏 |
| 内容口径 | 结论先行、正式；术语首现给全称；禁咨询黑话 |
| 信息密度 | 每页 ≤5 条 × ≤18 字；纯文字页 ≤90 字；标题 ≤14 字；图 ≤1 张 / 内容页；讲稿 850–950 字 |
| 证据与核对 | 关键数字 ≥2 源；A / A- / B 分级；PMID / DOI + 抓取日期；页脚来源 + 截止日期 |
| 审稿与签收 | 文本审校 要；双签收；样张 3 页 + 整册贴图 |
| 视觉方向与母版 | 稳妥、浅底；临床蓝白；`standard-master` |
| 阅读模式 | balanced（投屏答辩可上调到 presentation） |
| mode | pyramid |

## 9. 不适用

- 非医疗题不读本文件。
- 引用时按本次题目取舍：例如院内小范围汇报可放宽双源与双签收，科普可放宽条目数——由场景推导判断并写进 `scene.md`，不是照搬。

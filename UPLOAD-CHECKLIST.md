# 发布清单（v2.6.4 起为发布记录；v2.4.1 时的首发表为历史）

## 当前状态：v2.6.5 已推送（2026-12-30）

- 仓库：`https://github.com/7701-yu/ppt-production`（公开），默认分支 `main`。
- 本次提交（v2.6.5）：
  - `scripts/archive_master.py`：归档后脚本自己把该版本同步到母版库根 `<library>/<slug>.pptx` 并复验库根 SHA256 与归档副本一致（`RESULT_JSON` 增 `root` / `root_sha256` / `root_synced`）；修复旧版「输出 copied:true 但库根未同步」。
  - `scripts/build_master_asset.py`：海报方向页眉只留竖条一个标记（删「标题基线」细线，标题不双标记）；`正文｜密排×6` 行距 88→68、块垂直居中。
  - `kernel/render-qa.md` §3.2 新增 P5「中段换底」；`references/creative-director.md` §3② 加「大年份只出现一次」；`kernel/qa-check.md` §9 加「封面大年份只出现一次」「版式名与视觉密度一致」「中段换底（P5）」「标题不双标记」；`kernel/masters.md` 记 v2.6.5 构建规则与 retro-garage v12。
  - `ppt-production/assets/masters/retro-garage-master.pptx` 更新为 v12（SHA256 `72938421BF23E580877CCDAD28536A9837A4BB322DB4A99C933E98C81173009F`）；另三份不变（`standard-master` `8C063267…`、`charcoal-orange-master` `19FC96BE…`、`midcentury-walnut-master` `01D7BF58…`）。
  - 根目录 README / MANIFEST-v2.6.5 / UPLOAD-CHECKLIST 同步；`agents/` 保持 v2.4.1 的可选子智能体；`.gitattributes` 保持 LF 检出。
- 标签：`v2.6.5`。
- 校验：`MANIFEST-v2.6.5.txt`（逐文件 SHA256 + 字节数，不含自身与 .git）。

```powershell
$rows = Get-Content .\MANIFEST-v2.6.5.txt
$bad = 0
foreach ($r in $rows) {
  $p,$h,$s = $r -split "`t"
  $actual = (Get-FileHash -Algorithm SHA256 -LiteralPath $p).Hash.ToUpper()
  if ($actual -ne $h) { $bad++; Write-Output "MISMATCH $p" }
}
"checked=$($rows.Count) bad=$bad"
```

## 历史

- v2.6.4：图形语义表、禁用清单不因母版自带豁免、四份母版随包（standard / charcoal-orange / midcentury-walnut + retro-garage v11）。
- v2.6.3：撤回「出边」、封面年份整字在页内 ≥40px、竖向留白 1.15–1.6、新增 / 移除封面版式、`retro-garage-master` v11（14 版式）、母版首次随包。
- v2.4.1：首次发布包（技能 18 kernel + 3 子智能体）；当时不含任何母版 `.pptx`。

## 脱敏与不上传

- 技能文档与脚本无作者用户名、无本机绝对路径（统一写 `~/DesignAssets`、`C:\Users\<用户名>\...`）；无 API Key / 密码 / Cookie / 患者数据。
- 不上传：`~/.minimax/agents/<name>/.agent-instance-id` 等本机运行态、`scripts/__pycache__/`、`*.pyc`、任务 artifacts 里的备份 zip、`_work/`、回归样例、测试 deck、素材库大图；母版只上传 `ppt-production/assets/masters/` 里登记的四份。

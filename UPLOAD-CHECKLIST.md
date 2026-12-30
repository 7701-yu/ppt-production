# 发布清单（v2.6.4 起为发布记录；v2.4.1 时的首发表为历史）

## 当前状态：v2.6.4 已推送（2026-12-30）

- 仓库：`https://github.com/7701-yu/ppt-production`（公开），默认分支 `main`。
- 本次提交（v2.6.4）：
  - 语义防线：`kernel/masters.md` 新增 §1.2 图形语义表与派生母版规则（`封面｜四缸条` = CB750 四气筒，仅机车 / 发动机 / 机械类题；派生母版必删无关主题版式，图形与版式名一起删）；`references/creative-director.md` §3② 图形主语、§3① 禁用清单⑦、§4-8 推荐栏写气质匹配度（现实妥协）、情绪板链接可长期溯源；`creative-director.md` 与 `kernel/qa-check.md` §9 写明「禁用清单不因母版自带豁免」；`qa-check.md` §9 加「题目与母版图形不矛盾」「派生母版清理」等；`kernel/evidence-core.md` 加多口径数字须注明厂方标称 / 测试条件。
  - **母版四份随包**（`ppt-production/assets/masters/`）：`retro-garage-master.pptx`（v11，SHA256 `CEA0F4F0…A1C6`）、`standard-master.pptx`（`8C063267…`）、`charcoal-orange-master.pptx`（`19FC96BE…`）、`midcentury-walnut-master.pptx`（`01D7BF58…`）；README 列出每份气质与适用题材。
  - 根目录 README / MANIFEST-v2.6.4 / UPLOAD-CHECKLIST 同步；`agents/` 保持 v2.4.1 的可选子智能体；`.gitattributes` 保持 LF 检出。
- 标签：`v2.6.4`。
- 校验：`MANIFEST-v2.6.4.txt`（逐文件 SHA256 + 字节数，不含自身与 .git）。

```powershell
$rows = Get-Content .\MANIFEST-v2.6.4.txt
$bad = 0
foreach ($r in $rows) {
  $p,$h,$s = $r -split "`t"
  $actual = (Get-FileHash -Algorithm SHA256 -LiteralPath $p).Hash.ToUpper()
  if ($actual -ne $h) { $bad++; Write-Output "MISMATCH $p" }
}
"checked=$($rows.Count) bad=$bad"
```

## 历史

- v2.6.3：撤回「出边」、封面年份整字在页内 ≥40px、竖向留白 1.15–1.6、新增 / 移除封面版式、`retro-garage-master` v11（14 版式）、母版首次随包（仅 `retro-garage-master`）。
- v2.4.1：首次发布包（技能 18 kernel + 3 子智能体）；当时不含任何母版 `.pptx`。

## 脱敏与不上传

- 技能文档与脚本无作者用户名、无本机绝对路径（统一写 `~/DesignAssets`、`C:\Users\<用户名>\...`）；无 API Key / 密码 / Cookie / 患者数据。
- 不上传：`~/.minimax/agents/<name>/.agent-instance-id` 等本机运行态、`scripts/__pycache__/`、`*.pyc`、任务 artifacts 里的备份 zip、`_work/`、回归样例、测试 deck、素材库大图；母版只上传 `ppt-production/assets/masters/` 里登记的四份。

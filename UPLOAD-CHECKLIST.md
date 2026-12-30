# 发布清单（v2.6.4 起为发布记录；v2.4.1 时的首发表为历史）

## 当前状态：v2.6.6 已推送（2026-12-30）

- 仓库：`https://github.com/7701-yu/ppt-production`（公开），默认分支 `main`。
- 本次提交（v2.6.6）：新增 `scripts/make_master_previews.py`（版式样张生成：每版式 1 页 → WPS 渲染 → 拼图）；`ppt-production/assets/masters/previews/<母版名>/` 为四份随包母版各配一份版式样张（`contact-sheet.png` + `<母版名>-layouts.pptx`）；README / `SKILL.md` / `kernel/masters.md` 说明「母版是 0 页模板（只带版式），单独打开看不到任何页面，看样张即可看到目录 / 章节页 / 收尾 / 正文各变体」。不改版式几何与规则。
- 历史：v2.6.5（归档脚本库根同步自检、页眉单标记、密排×6 行距 68、P5 中段换底、封面年份只一次、retro-garage v12）；v2.6.4（图形语义表、四份母版随包）；v2.6.3（撤回出边、留白 1.15–1.6、新封面版式）；v2.4.1（首发表）。
- 标签：`v2.6.6`。
- 校验：`MANIFEST-v2.6.6.txt`（逐文件 SHA256 + 字节数，不含自身与 .git）。

```powershell
$rows = Get-Content .\MANIFEST-v2.6.6.txt
$bad = 0
foreach ($r in $rows) {
  $p,$h,$s = $r -split "`t"
  $actual = (Get-FileHash -Algorithm SHA256 -LiteralPath $p).Hash.ToUpper()
  if ($actual -ne $h) { $bad++; Write-Output "MISMATCH $p" }
}
"checked=$($rows.Count) bad=$bad"
```

## 脱敏与不上传

- 技能文档与脚本无作者用户名、无本机绝对路径（统一写 `~/DesignAssets`、`C:\Users\<用户名>\...`）；无 API Key / 密码 / Cookie / 患者数据。
- 不上传：`~/.minimax/agents/<name>/.agent-instance-id` 等本机运行态、`scripts/__pycache__/`、`*.pyc`、任务 artifacts 里的备份 zip、`_work/`、回归样例、测试 deck、素材库大图；母版与样张只上传 `ppt-production/assets/masters/` 里登记的四份及其 `previews/`。

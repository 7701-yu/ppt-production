# 发布清单（v2.6.3 起为发布记录；v2.4.1 时的首发表为历史）

## 当前状态：v2.6.3 已推送（2026-12-30）

- 仓库：`https://github.com/7701-yu/ppt-production`（公开），默认分支 `main`。
- 本次提交：`ppt-production/` 全量同步到技能 v2.6.3（撤回「出边」、封面年份整字在页内 ≥40px、竖向留白 1.15–1.6、新增/移除封面版式、`retro-garage-master` v11 14 版式、CHANGELOG v2.6.3）；新增 `ppt-production/assets/masters/retro-garage-master.pptx`（现役母版 v11，SHA256 `CEA0F4F0789E2DEA9B314F02A56D4C3A99B6FBCC8C35E87C9578244CFE39A1C6`）；根目录 README / MANIFEST-v2.6.3 / UPLOAD-CHECKLIST 同步；`agents/` 保持 v2.4.1 的可选子智能体。
- 标签：`v2.6.3`。
- 校验：`MANIFEST-v2.6.3.txt`（逐文件 SHA256 + 字节数，本清单不含自身）。复核脚本：

```powershell
$rows = Get-Content .\MANIFEST-v2.6.3.txt
$bad = 0
foreach ($r in $rows) {
  $p,$h,$s = $r -split "`t"
  $actual = (Get-FileHash -Algorithm SHA256 -LiteralPath $p).Hash.ToUpper()
  if ($actual -ne $h) { $bad++; Write-Output "MISMATCH $p" }
}
"checked=$($rows.Count) bad=$bad"
```

## 与 v2.4.1 首发清单的差异说明

- **母版现在随仓库发布**：`ppt-production/assets/masters/retro-garage-master.pptx`。这是为了让第三方环境（例如豆包）不依赖作者本机 `~/DesignAssets/masters` 也能走到「母版 → 版式 → 写文字」；其它母版与素材库仍不在仓库内。
- 脱敏复核（v2.6.3）：技能文档与脚本无作者用户名、无本机绝对路径（统一写 `~/DesignAssets`、`C:\Users\<用户名>\...`）；无 API Key / 密码 / Cookie / 患者数据；`__pycache__`、`_work/`、`*.zip`、`*.log` 已在 `.gitignore` 排除。

## 不要上传的东西

- `~/.minimax/agents/<name>/.agent-instance-id` 等本机运行态文件
- `scripts/__pycache__/`、`*.pyc`
- 任务 artifacts 里的备份 zip、`agents-original/`、`_work/`、回归样例、测试 deck
- 素材库 `~/DesignAssets`（现役 `retro-garage-master.pptx` 已按决定随包放入 `ppt-production/assets/masters/`）
- 任何密钥 / Cookie / 患者数据 / 院内未公开材料

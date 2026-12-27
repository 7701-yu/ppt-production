# 上传到 GitHub 操作清单（本轮未执行）

> 本轮只整理 `share/` 目录并打出 `ppt-production-v2.4.1-github.zip`（v2.4.0 的 zip 留在任务目录作历史），**没有** `git init`、没有建远程仓库、没有 push、没有改 GitHub 账号设置。以下步骤由用户确认后再执行。

## 0. 上传前拍板

- [ ] **许可证**：已随包附 `LICENSE`（MIT，版权人 `ppt-production contributors`）。若要换署名或换许可（Apache-2.0 / CC BY 4.0 / 保留所有权利），需同时改 `LICENSE`、`README.md` §9、`THIRD-PARTY-NOTICES.md` §3。包内含改写自 PPT Master v8.2.0（MIT，Hugo He）的内容，`THIRD-PARTY-NOTICES.md` **必须**随包一起上传。
- [ ] **仓库可见性**：公开 / 私有。
- [ ] **脱敏审计（v2.4.1 已复核）**：包内已无作者用户名、无本机绝对路径、无旧盘符与桌面路径（逐项 grep 均为 0 处）；素材库 / 母版库统一写 `~/DesignAssets`，母版库可用环境变量 `PPT_MASTER_LIBRARY` 或 `archive_master.py --library` 改道，本机默认解析结果不变。
- [ ] **敏感信息核查**：包内无患者数据、无 API Key / 密码 / 验证码 / Cookie、无 `.agent-instance-id`、无 `__pycache__`、无素材库大文件、无备份 zip、无母版 `.pptx`。
- [ ] **子智能体**：`agents/` 是否随仓库一起上传？建议一起上传（可选增强；技能本体自包含）。若不带 `agents/`，删除该目录后重新生成 `MANIFEST-v2.4.1.txt`。

## 1. 本地初始化并提交（在 share/ 目录）

```powershell
cd "<share 目录路径>"
git init
git branch -M main
git status --short          # 确认 .gitignore 生效：不出现 __pycache__、*.pyc、_work/、*.zip
git add .
git commit -m "ppt-production skill v2.4.1: v2.4.0 quality gates (5 new read-only aesthetic checks + selftest, master geometry fixes, deck_builder table row-height helper, MIT LICENSE) + charcoal-orange TOC number darkened to #F4501F (WCAG large-text >=3:1, master v4)"
git tag v2.4.1
```

`.gitignore` 已排除 `__pycache__/`、`*.py[cod]`、`_work/`、`*.zip`、`*.log`、`.env*`、`.agent-instance-id`、系统 / 编辑器文件等。

## 2. 在 GitHub 建空仓库

- 网页 New repository：填仓库名（如 `ppt-production-skill`）、可见性；**不要**勾选 "Add a README" / ".gitignore" / "license"（避免首次 push 冲突；若勾了先 `git pull --rebase origin main`）。
- 或 `gh repo create <user>/<repo> --private --source . --remote origin --push`（需 `gh` 已登录；本轮不执行）。

## 3. 关联远程并推送（需用户本人登录 / 凭据）

```powershell
git remote add origin https://github.com/<user>/<repo>.git
git push -u origin main
git push origin v2.4.1
```

## 4. 推送后复核

```powershell
$rows = Get-Content .\MANIFEST-v2.4.1.txt
$bad = 0
foreach ($r in $rows) {
  $p,$h,$s = $r -split "`t"
  $actual = (Get-FileHash -Algorithm SHA256 -LiteralPath $p).Hash.ToUpper()
  if ($actual -ne $h) { $bad++; Write-Output "MISMATCH $p" }
}
"checked=$($rows.Count) bad=$bad"
```

## 5. 不要上传的东西

- `~/.minimax/agents/<name>/.agent-instance-id` 等本机运行态文件
- `scripts/__pycache__/`、`*.pyc`
- 任务 artifacts 里的备份 zip、`agents-original/`、`_work/`、回归样例、测试 deck
- 素材库 `~/DesignAssets`、母版 `.pptx`、任何带版权的素材原件
- 任何密钥 / Cookie / 患者数据 / 院内未公开材料

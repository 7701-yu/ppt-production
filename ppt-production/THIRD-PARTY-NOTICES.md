# 第三方来源与许可（THIRD-PARTY NOTICES）

本技能（`ppt-production`）的规则文本、脚本与案例由作者自建；其中下列文件**改写或借鉴**了第三方开源项目的内容，特此署名。

## 1. PPT Master v8.2.0

- 项目：PPT Master（AI-driven presentation workflow skill）
- 仓库：https://github.com/hugohe3/ppt-master
- 作者：Hugo He
- 许可：MIT License，Copyright (c) 2025-2026 Hugo He
- 读取时间：2026-12-26（main 分支，`skills/ppt-master/SKILL.md` metadata version 8.2.0）

### 1.1 改写 / 借鉴的文件

| 本技能文件 | 对应 PPT Master 源文件 | 改动说明 |
|---|---|---|
| `kernel/styles/swiss-minimal.md`、`editorial.md`、`soft-rounded.md`、`dark-tech.md`、`blueprint.md`、`data-journalism.md`、`photo-editorial.md`、`ink-wash.md` | `references/visual-styles/<同名>.md`（8 份） | 译成中文并重写；删掉 HEX、SVG 专属写法、image-rendering 配对与插画配额细节；改成母版版式 + 原生形状（python-pptx）口径；每份压到 ≤30 行 |
| `kernel/styles/_index.md` §2 | `references/visual-styles/_index.md` §2–3 | 选型纪律（反同质化、跨族比较、形状语言从题材推导、1 lead + ≤1 互补）改写；清单只保留本机用得上的 9 个风格 |
| `kernel/visual-intent.md` | `references/visual-intent.md` | 保留「从目的到画面」的推导顺序与三时刻 / 第一眼 / 按 job 选媒介；删掉 `composition_recall.py`、`design_test` 等工具调用；不新增签核与场景维度 |
| `kernel/composition.md` | `scripts/composition_recall.py`（job 分类与检验问）、`references/image-layout-patterns.md`（P / M / A / C 分层） | 只保留 job → 构图 → 检验问与骨架分层；未导入构图研究库与脚本；实现方式改为母版版式 + 原生形状 |
| `kernel/typography.md` §5 | `references/executor-base.md`（行距倍率、间距起点、字号比例锚点、先量再定框、列平衡与孤字） | 按 16:9 画布换算到 pt（1 px = 0.75 pt），改成 python-pptx / 母版口径；测量工具改为本技能自带的 `scripts/aesthetic_check.py measure` |
| `kernel/render-qa.md` §3、§5、§6 | `references/visual-review.md`（H1–H9 / S1–S10、迭代预算与回滚）、`workflows/profiles/quick-generate.md`（程序化告警清单） | 删掉 SVG / spec_lock / 动画 / 品牌 token 专属项；按母版与 python-pptx 流程重写；程序化检查改为本技能自带的 `scripts/aesthetic_check.py` |

### 1.2 未复制的内容

- 未复制其任何脚本（`scripts/*.py`，含 `composition_recall.py`、`svg_quality_checker.py`、`visual_review.py`、`quick-verify`）、模板、图标、SVG 引擎与 753 页构图研究库（`templates/compositions/*.regions.json`）。
- 未复制其 SKILL.md、workflows、modes 叶子、image-renderings 叶子与 README 原文。
- 本技能 `scripts/aesthetic_check.py` 为独立编写，只使用 python-pptx 与 Pillow，未引用其代码。

### 1.3 MIT 许可全文

```text
MIT License

Copyright (c) 2025-2026 Hugo He

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

## 2. 运行时依赖（未打包进本技能）

| 依赖 | 用途 | 许可 |
|---|---|---|
| python-pptx | 母版 / 页面读写、自检脚本 | MIT |
| Pillow | `aesthetic_check.py` 的字体度量 | MIT-CMU / HPND |
| Noto Sans SC（思源黑体） | 默认中文字体（系统安装，未随包分发） | SIL Open Font License 1.1 |

## 3. 本技能自身许可

本技能（含本目录全部规则文本、脚本与案例）以 **MIT License** 发布，版权人 `ppt-production contributors`，全文见仓库根 `LICENSE`（单拷本技能目录时同目录也带一份）。§1 所列改写自 PPT Master v8.2.0 的内容按其原始 MIT 许可（Copyright (c) 2025-2026 Hugo He）继续适用，署名与许可全文见 §1.3。

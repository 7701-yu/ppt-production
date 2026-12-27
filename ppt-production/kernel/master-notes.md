# 母版实测与构建备忘（COM 纪律 / 排障）

权威范围：COM 启动纪律、ProgID 劫持事实、手改排查法、早期母版能力实测、WPS MCP 探测、成品兼容性。
母版方法本身见 `master-first.md`；工具表与失败回退见 `toolchain.md`；图片 z-order 见 `image-slots.md`；流程顺序见 `SKILL.md` 流程地图。

## 1. COM 启动纪律（本机必读；Office 2026-12-07 实测，WPS 2026-12-26 实测）

### 默认链路：WPS 演示（2026-12-26 起）

用户 2026-12-26 定：本机默认用 WPS 做 PPT，创建 / 编辑 / 导出渲染都走 WPS。

| 项 | 实测 |
|---|---|
| 安装位置 | 用户级 `C:\Users\<用户名>\AppData\Local\Kingsoft\WPS Office\12.1.0.30323\office6\wpp.exe`（**不在** `Program Files\Kingsoft`） |
| COM 版本 | `app.Version` = 12.0，`app.Build` = 12.1.0.30323 |
| ProgID | `KWPP.Application`（未被劫持）；`PowerPoint.Application` 在 HKCU 仍被 WPS 覆盖 |
| 干净链路 | `Popen([wpp.exe, "/Automation"])` → `GetActiveObject("KWPP.Application")` → 校验 `app.Path` 含 kingsoft/wps → `Presentations.Open(src, True, False, False)` → `pres.Export(dir, "PNG", 1280, 720)` |
| 窗口 | **不是无窗口的**：`/Automation` 会拉起一个可见的 `PP11FrameClass` 窗口（标题「WPS 演示」）；`app.Visible` 为 True 且**不能设为 False**（E_FAIL）。导出期间屏幕上可能出现 WPS 窗口，结束即退出 |
| 导出文件名 | 本地化 `幻灯片N.PNG`；`scripts/render_pptx_wps.py` 统一改名 `slide-01.png` |
| 母版 | `ApplyTemplate(母版.pptx)` ✅ 识别全部 8 个命名版式；`CustomLayouts.Add(12)` ✅ 11→12；`AddPlaceholder` ❌ E_FAIL（旧结论不变） |
| SmartArt | 见 `master-first.md` §6.2 |

收尾纪律与 Office 相同：只关自己开的文稿；只有本次启动的进程才 `Quit()`。

### ProgID 劫持

| 证据 | 结果 |
|---|---|
| HKLM `PowerPoint.Application` → LocalServer32 | `C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE /AUTOMATION`（真实 Office） |
| HKCU `Software\Classes\CLSID` 下的 WPS 覆盖 | 39 条，含 `{91493441-5A91-11CF-8700-00AA0060263B}` → `…\Kingsoft\WPSOFF~1\…\wpp.exe /Automation` |
| 优先级 | HKCU 高于 HKLM，故 `CoCreateInstance` / `Dispatch("PowerPoint.Application")` 一律命中 WPS |

WPS 专属 ProgID（未被劫持，**需要故意用 WPS** 时才走）：`KWPP.Application`（演示）、`KWPS.Application`（文字）、`KET.Application`（表格）。

### MS Office 的干净链路（备选：用 Office 制作时，或需要跨软件对照时）

1. `subprocess.Popen([OFFICE_PP, "/Automation"])`（或 `Start-Process -WindowStyle Hidden`）启动真实 `POWERPNT.EXE`；
2. `win32.GetActiveObject("PowerPoint.Application")`（或 `[System.Runtime.InteropServices.Marshal]::GetActiveObject`）经 ROT 附加；
3. `app.Presentations.Add(WithWindow=False)` 建页，`Slides(i).Export(path, "PNG", 1280, 720)` 导出；
4. 收尾只关自己开的文稿；只有 attached pid == 本次启动 pid 才允许 `Quit()`。

`scripts/render_pptx.ps1` 已封装这条链路。

### 三个坑（都踩过）

1. **单实例**：残留的自动化实例会把新进程的命令行转交并立刻退出，新实例永不注册 ROT —— 先清「无可见窗口」的残留。
2. **死 moniker**：ROT 里可能残留已死实例；属性读取（`Path` / `Version`）可能只是代理缓存，**只有方法往返（`Presentations.Count`）才证明活着**。
3. **降级重试**：残留 moniker 会让 `GetActiveObject` 返回不可用对象，附加失败要能降级重试。

### 残留实例的判据（实测）

自动化启动的 POWERPNT 持有的顶层窗口**全是隐藏的**，其中有一个 `PPTFrameClass`（标题「PowerPoint」）；GUI 实例的 `PPTFrameClass` 是**可见**的（最小化时 `IsWindowVisible` 仍为 true）。

所以「没有可见窗口」不足以单独判定残留。清理判据取两条**同时成立**：**无任何可见窗口** 且 **持有隐藏的 `PPTFrameClass`**。这样用户实例（含最小化、带未保存文档）永远不会被杀；代价是极少数异常残留会留在后台导致附加超时——那时手工关掉 PowerPoint 即可，不要放宽判据去乱杀。

### 不要做的

- `app.Visible = False`：自动化实例本就无窗口，设它会报「Hiding the application window is not allowed」。
- 用 `app.Hwnd` 判归属：自动化模式下取不到 pid。
- 杀用户的 Office 实例：只清「无可见窗口 + 隐藏 `PPTFrameClass`」的自动化残留。

### ProgID 占用范围比预期大

`office-mcp` 的 `office_info` 实测：`PowerPoint.Application` 与 `Excel.Application` 在 ROT 里**没有**活实例，但 `Word.Application` 解析到的是 **WPS**（`…\Kingsoft\WPS Office\12.1.0.29670\office6`）——即 Word 的 ProgID 同样被 WPS 覆盖。

所以：

- PPTX 导出走真实 Office 没问题（`/Automation` + ROT 可达真实 POWERPNT.EXE）；
- DOCX 导出会被护栏**主动拒绝**（检测到路径含 kingsoft / wps 就报错），这是正确行为——用文件级工具（python-docx）即可，不要为了导出 DOCX 去驱动 WPS；
- 任何驱动前都先校验实例路径：`kingsoft` / `wps` 一律拒绝。

## 2. 手改排查法（1.4.5）

判断在盘文件是否被手改过：

1. 查 `core_properties.last_modified_by` / `modified` / `revision` 是否异常；
2. 用同一脚本把稿子重建一份到 `_work/chk/`；
3. 对两份逐页逐 run 比对 `(text, latin, ea)`——差异就是这个文件被手改的范围。

发现被手改就重出，不要在被手改的文件上继续叠改。手改为什么会破坏字体声明见 `typography.md` §3。

## 3. 早期母版能力实测（2026-12-06）

| 路径 | 结果 |
|---|---|
| Office MCP | 不能生成母版 / 自定义版式 |
| PowerPoint COM `CustomLayouts.Add(12)` | 成功，3 个自定义版式可建 |
| PowerPoint COM `AddPlaceholder` | E_FAIL，不能稳定继承可编辑占位符 |
| WPS COM `AddPlaceholder` | E_FAIL，同上 |
| WPS MCP | 已接入 `wps-office`，占位符能力未验证 |

结论：COM 路线做不出可靠的可编辑占位符母版；真占位符母版走 `master-first.md` 的 python-pptx + 真实 Office 路线（`ApplyTemplate` 验证 + `CustomLayouts` 维护版式）。早期「母版背景层 + 页面按冻结坐标填内容」的做法已被实测证伪（0 占位符、234 个自由形状），不要回退。

## 4. WPS MCP 探测

相关工具：

- `wps_ppt_get_slide_master`：读母版 / 布局 / 背景 / 元素
- `wps_ppt_add_master_element`：向母版加文本框 / 形状 / 图片 / Logo
- `wps_ppt_set_master_background`：母版背景
- `wps_ppt_set_slide_layout`：设置页面布局（title / title_content / blank / two_column / comparison 等）
- `wps_ppt_add_slide`：按布局加页
- `wps_ppt_export_slide_as_image`：原生导出 PNG
- `wps_ppt_beautify_all_slides`：批量美化（business / tech / creative / minimal / academic）——会覆盖自定义视觉，只能在副本上试

探测步骤（只在副本上做）：

1. 新建或复制一份测试稿（不要用 `wps_ppt_create_presentation`，见 `toolchain.md`）；
2. `wps_ppt_get_slide_master` 记录布局；
3. `wps_ppt_add_master_element` 加一个页脚 / 文本框；
4. `wps_ppt_add_slide` 用 layout 加 2 页；
5. `wps_ppt_export_slide_as_image` 导出，检查母版元素是否继承、是否能逐页编辑；
6. 记录结论。

当前判断：WPS MCP 有母版级元素 / 背景 / 布局能力，但没有明确的「占位符创建」工具；占位符继承仍需实测。**也没有 SmartArt 插入工具**——`wps_ppt_create_flow_chart` / `wps_ppt_create_org_chart` 是用形状拼的，产物不是 `ppt/diagrams/*` 图示部件；SmartArt 一律走 WPS COM（`master-first.md` §6.2）。

## 5. 成品兼容性（WPS 重开实测）

用 `KWPP.Application` 打开由真实 Office 生成的成品副本：9 页、9 份备注全部可读，**讲稿汉字数 903 = python-pptx 读到的 903**，逐页一致；WPS 每页比 python-pptx 多 1 个字符，来源是备注页的 `SLIDE_NUMBER` 占位符（页码数字），不是内容差异。（该次为交互式打开；`/Automation` 链路的窗口事实见 §1。）

2026-12-26 补测（SmartArt 互开）：WPS 生成的「基本流程」SmartArt，MS Office 能打开、能渲染（3 节点、版式名与文字都对，画面与 WPS 一致），但 Office 侧 `Application.SmartArtLayouts` 报 `Object does not exist`、改节点文字 E_FAIL → Office 只读只渲染。python-pptx 打开再保存该文件，diagram 部件与 rels 零丢失，WPS 重开后节点与文字不变。

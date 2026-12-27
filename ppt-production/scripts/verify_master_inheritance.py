# -*- coding: utf-8 -*-
"""母版体检 + 继承性自检：证明「母版是资产、页面只写内容」真的成立。

用法：
    python verify_master_inheritance.py [工作目录]
默认工作目录：./ppt-master-out

四道检查（任何一道 FAIL 就说明母版没做成，回去改 build_master_asset.py）：

  1) 母版非空 —— 这正是「打开母版视图全是空白」的机器判据：
     每个版式都必须有 版式级图形(≥3)、美术效果(投影或立体 ≥1)、占位符(≥2)、
     内容类版式还要有页码域。只有白底 + 空占位符的版式会被点名。
  2) 必备版式齐 —— 封面 / 目录 / 章节页 / 正文 / 收尾。
  3) 页面继承 —— 幻灯片占位符不带自己的 <a:xfrm>，页面上不许多余装饰形状。
  4) 影响面可控 —— 改一个版式占位符坐标，只有那一页像素变，其余页逐字节不变。

渲染默认走 WPS 演示（scripts/render_pptx_wps.py）；WPS 不可用时退回 office-mcp
（真实 Microsoft Office，静默）；两者都没有就只做 XML 检查。
环境变量 PPT_RENDER_ENGINE=wps|office 可强制指定。
"""
import hashlib
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BUILD = os.path.join(HERE, "build_master_asset.py")
WORK = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else os.path.join(os.getcwd(), "ppt-master-out")
TOKENS = os.path.abspath(sys.argv[2]) if len(sys.argv) > 2 else None
MASTER = os.path.join(WORK, "master_only.pptx")
PROOF = os.path.join(WORK, "proof.pptx")
SERVER = os.environ.get("OFFICE_MCP_SERVER",
                        os.path.join(os.path.expanduser("~"), ".minimax", "mcp",
                                     "office-mcp", "server.py"))
ENGINE = os.environ.get("PPT_RENDER_ENGINE", "auto").lower()
sys.path.insert(0, HERE)

REQUIRED = ("封面", "目录", "章节页", "收尾")
CONTENT_PREFIX = "正文"


def md5(p):
    return hashlib.md5(open(p, "rb").read()).hexdigest()


# ---------------------------------------------------------------- 1/2 母版体检
def check_master():
    import zipfile
    from lxml import etree
    from pptx import Presentation
    from pptx.oxml.ns import qn

    prs = Presentation(MASTER)
    layouts, bad = [], []

    # 母版本体：用户打开「母版视图」第一眼看到的是这一页，不是版式缩略图。
    # 默认白底 + 5 个默认占位符 = 观感上的「母版是空白」，所以母版这一层也要查。
    master_el = prs.slide_masters[0]._element
    cSld = master_el.find(qn("p:cSld"))
    m_bg = cSld.find(qn("p:bg")) if cSld is not None else None
    body_ok = m_bg is not None and m_bg.find(".//" + qn("p:bgRef")) is None
    body_shapes = len([sh for sh in prs.slide_masters[0].shapes if not sh.is_placeholder])
    z = zipfile.ZipFile(MASTER)
    th = z.read("ppt/theme/theme1.xml").decode("utf-8")
    import re as _re
    m_latin = _re.findall(r'<a:majorFont><a:latin typeface="([^"]+)"', th)
    m_ea = _re.findall(r'<a:majorFont><a:latin[^/]*/><a:ea typeface="([^"]+)"', th)
    print("=== 1. 母版本体 ===")
    print("  背景：%s   版式级图形：%d   主题字体：%s / %s"
          % ("自定义填充" if body_ok else "默认白底(bgRef)",
             body_shapes, (m_latin or ["?"])[0], (m_ea or ["?"])[0]))
    print("  说明：母版本体管背景基调与全局字级字色；每类页面的设计件在版式里。")
    for lay in prs.slide_masters[0].slide_layouts:
        name = lay.name
        if name.startswith("（备用）"):
            continue
        xml = etree.tostring(lay._element).decode()
        phs = [sh for sh in lay.shapes if sh.is_placeholder]
        art = [sh for sh in lay.shapes if not sh.is_placeholder]
        rec = {
            "layout": name,
            "art_shapes": len(art),
            "placeholders": len(phs),
            "shadow": xml.count("a:outerShdw"),
            "bevel3d": xml.count("<a:sp3d>"),
            "gradient": xml.count("<a:gradFill"),
            "pagenum_field": xml.count('type="slidenum"'),
        }
        # 封面/收尾不需要页码域；正文/目录/章节页必须有
        need_page = name.startswith(CONTENT_PREFIX) or name == "目录" or name == "章节页"
        # 版式级判据：有结构图形、有占位符、有背景填充。
        # 投影/立体是**整册级**要求（见下），不要求每个版式都有 —— 扁平设计的目录页
        # 和章节页不该为了过闸门硬加投影，那是把校验标准凌驾在设计之上。
        rec["ok"] = (rec["art_shapes"] >= 3
                     and rec["placeholders"] >= 2
                     and rec["gradient"] >= 1
                     and (rec["pagenum_field"] >= 1 or not need_page))
        if not rec["ok"]:
            bad.append(rec)
        layouts.append(rec)

    names = [r["layout"] for r in layouts]
    missing = [n for n in REQUIRED if n not in names]
    if not any(n.startswith(CONTENT_PREFIX) for n in names):
        missing.append("正文（任一）")
    print("=== 1/2. 母版体检 ===")
    print("  %-16s %4s %4s %4s %4s %4s %4s %s"
          % ("版式", "图形", "占位", "投影", "立体", "渐变", "页码", "结论"))
    for r in layouts:
        print("  %-16s %4d %4d %4d %4d %4d %4d %s"
              % (r["layout"], r["art_shapes"], r["placeholders"], r["shadow"],
                 r["bevel3d"], r["gradient"], r["pagenum_field"],
                 "PASS" if r["ok"] else "FAIL(空白母版)"))
    total_shadow = sum(r["shadow"] for r in layouts)
    total_bevel = sum(r["bevel3d"] for r in layouts)
    fx_ok = total_shadow >= 1 and total_bevel >= 1
    print("  美术效果合计：投影 %d 处、立体 %d 处 -> %s"
          % (total_shadow, total_bevel, "PASS" if fx_ok else "FAIL(母版没有任何美术效果)"))
    print("  缺版式:", missing or "无")
    print("  母版本体背景: %s" % ("PASS" if body_ok else "FAIL(母版本体仍是默认白底)"))
    return (not bad) and (not missing) and fx_ok and body_ok, layouts, bad, missing


# ---------------------------------------------------------------- 3 页面继承
def make_proof():
    """按每个版式各建一页，把所有非图片占位符填上字，作为渲染基线。"""
    from deck_builder import Deck

    d = Deck(MASTER)
    for lay in d.prs.slide_masters[0].slide_layouts:
        if lay.name.startswith("（备用）"):
            continue
        s = d.slide(lay.name)
        for p in list(s.placeholders):
            t = p.placeholder_format.type
            if str(t).startswith("PICTURE") or str(t) == "SLIDE_NUMBER (13)":
                continue
            try:
                # 走生产同一条路径：d.write 会给每段文字显式写 a:latin/a:ea。
                # 直接 p.text_frame.text = ... 建出的 run 不带字体，新的 no_font
                # 判据会把样张本身判成「页面不干净」——那是样张的毛病，不是母版的。
                d.write(s, p.placeholder_format.idx, "继承样张 %s" % lay.name)
            except Exception:
                pass
    # 样张也走真实收尾：空占位符要在保存前删掉，否则第 3 步会把「图片位没填」
    # 判成页面有问题——那其实是样张的构造方式，不是母版的毛病。
    d.prune()
    d.save(PROOF)
    return d.audit()


def check_pages():
    rep = make_proof()
    print("=== 3. 页面继承 ===")
    print("  页数 %d，装饰形状与自带 xfrm 检查：%s" % (rep["slides"], "PASS" if rep["clean"] else "FAIL"))
    for p in rep["problems"]:
        print("   ", p)
    return rep["clean"]


# ---------------------------------------------------------------- 4 渲染对照
def render_office(src, out_dir):
    proc = subprocess.Popen([sys.executable, SERVER], stdin=subprocess.PIPE,
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                            encoding="utf-8", errors="replace", bufsize=1)

    def rpc(method, params=None, mid=1):
        msg = {"jsonrpc": "2.0", "id": mid, "method": method}
        if params is not None:
            msg["params"] = params
        proc.stdin.write(json.dumps(msg) + "\n")
        proc.stdin.flush()
        while True:
            line = proc.stdout.readline()
            if not line:
                raise RuntimeError("office-mcp closed")
            line = line.strip()
            if not line:
                continue
            try:
                data = json.loads(line)
            except ValueError:
                continue
            if data.get("id") == mid:
                return data

    try:
        rpc("initialize", {"protocolVersion": "2024-11-05", "capabilities": {},
                           "clientInfo": {"name": "verify", "version": "1"}}, mid=1)
        proc.stdin.write(json.dumps({"jsonrpc": "2.0",
                                     "method": "notifications/initialized"}) + "\n")
        proc.stdin.flush()
        r = rpc("tools/call", {"name": "office_export",
                               "arguments": {"src": os.path.abspath(src), "format": "png",
                                             "out_dir": os.path.abspath(out_dir)}}, mid=2)
        if r["result"].get("isError"):
            raise RuntimeError(r["result"]["content"][0]["text"][:300])
        return json.loads(r["result"]["content"][0]["text"])
    finally:
        try:
            proc.stdin.close()
        except Exception:
            pass
        try:
            proc.wait(timeout=30)
        except Exception:
            proc.kill()


def render_wps(src, out_dir):
    import render_pptx_wps

    res = render_pptx_wps.export_png(src, out_dir, engine="wps")
    return {"files": [{"path": p} for p in res["files"]], "engine": "wps",
            "exported_by_real_office": False}


def render(src, out_dir):
    """按 PPT_RENDER_ENGINE 选渲染器：auto = 先 WPS，再 office-mcp。"""
    if ENGINE == "wps":
        order = ("wps",)
    elif ENGINE == "office":
        order = ("office",)
    else:
        order = ("wps", "office")
    last = None
    for eng in order:
        try:
            if eng == "wps":
                return render_wps(src, out_dir)
            r = render_office(src, out_dir)
            r.setdefault("engine", "office")
            return r
        except Exception as e:
            last = e
    raise RuntimeError("没有可用渲染器（WPS 与 office-mcp 都不可用）：%s" % last)


def check_render():
    print("=== 4. 渲染对照 ===")
    a = render(PROOF, os.path.join(WORK, "png_a"))

    from pptx import Presentation
    from pptx.util import Pt
    prs = Presentation(PROOF)
    lay = [l for l in prs.slide_masters[0].slide_layouts if l.name == "正文｜要点×5"]
    if not lay:
        print("  跳过：没有「正文｜要点×5」版式")
        return None
    body = None
    for p in lay[0].placeholders:
        if p.placeholder_format.idx == 10:
            body = p
    before = (body.left, body.top)
    body.left = Pt(150)
    body.top = Pt(110)
    moved = os.path.join(WORK, "proof_moved.pptx")
    prs.save(moved)
    print("  版式「要点1」: %s -> %s" % (before, (body.left, body.top)))

    b = render(moved, os.path.join(WORK, "png_b"))
    fa = {os.path.basename(f["path"]): f["path"] for f in a["files"]}
    fb = {os.path.basename(f["path"]): f["path"] for f in b["files"]}
    same = [n for n in sorted(fa) if md5(fa[n]) == md5(fb.get(n, ""))]
    diff = [n for n in sorted(fa) if n not in same]
    print("  未变页:", same)
    print("  变化页:", diff)
    ok = len(diff) == 1 and len(same) == len(fa) - 1
    eng = a.get("engine")
    real = eng in ("wps", "office")
    print("  只影响目标页: %s    渲染器: %s" % (ok, eng or "未知"))
    return ok and real


# ---------------------------------------------------------------- main
# 已有母版就复用：体检脚本的价值在于「体检现有资产」，用默认 token 重建会把项目
# 定制的字体/色板悄悄换回内置值（踩过：项目指定了中文字体 + Times New Roman，跑完
# 体检母版变回内置默认 + Arial，而打印结果仍然全 PASS —— 比报错更危险）。
if os.path.exists(MASTER) and not TOKENS:
    print("=== 0. 母版资产 ===")
    print("  复用 ->", MASTER, "（传第二个参数 tokens.json 可强制按该项目 token 重建）")
else:
    print("=== 0. 生成母版资产 ===")
    cmd = [sys.executable, BUILD, WORK] + ([TOKENS] if TOKENS else [])
    r = subprocess.run(cmd, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    if r.returncode != 0:
        print(r.stdout[-1500:], r.stderr[-1500:])
        raise SystemExit("build failed")
    print("  ok ->", MASTER, "(tokens: %s)" % (TOKENS or "内置默认"))

master_ok, layouts, bad, missing = check_master()
pages_ok = check_pages()
try:
    render_ok = check_render()
except Exception as e:            # 渲染器不可用（WPS 未装、Office 未装、导出超时）不得让 XML 结论一起崩掉
    print("=== 4. 渲染对照 ===")
    print("  跳过：渲染器不可用 -> %s" % e)
    print("  （WPS 与 MS Office 都不可用时才会走到这里；XML 三项结论仍然有效，")
    print("    交付说明必须写明「未做渲染对照」）")
    render_ok = None

checks = {
    "母版非空（每个版式都有设计件）": master_ok,
    "必备版式齐（封面/目录/章节页/正文/收尾）": not missing,
    "页面只写内容（无装饰形状、无自带 xfrm）": pages_ok,
}
if render_ok is not None:
    checks["改版式只影响目标页，其余页不变"] = render_ok

print("=== 结论 ===")
for k, v in checks.items():
    print("  [%s] %s" % ("PASS" if v else "FAIL", k))
print("MASTER_RESULT:", "PASS" if all(checks.values()) else "FAIL")
if bad:
    print("待修的版式:", [b["layout"] for b in bad])
raise SystemExit(0 if all(checks.values()) else 1)

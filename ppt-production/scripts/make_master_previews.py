# -*- coding: utf-8 -*-
"""版式样张（layout preview）生成：把母版的每个带设计版式各建一页、填示例文字、渲染并拼成预览图。

用法：
    python scripts/make_master_previews.py <母版.pptx> <输出目录> [--slug <名字>] [--engine wps|office]

产出（全部在输出目录）：
    <slug>-layouts.pptx      样张册（每版式 1 页）
    <slug>-layouts/slide-XX.png  样张册的逐页渲染
    contact-sheet.png        全部样张的拼图（4 列，带版式名）

说明：母版本身是 0 页模板，只带版式；单独打开母版看不到任何页面。本脚本按每个版式生成一页示例页，
让人不写代码也能看到「目录 / 章节页 / 收尾 / 各正文变体」长什么样。示例文字只示版式结构，不是内容。
图片占位符（封面底图 / 收尾图 / 图示位）留空并移除——样张不发图；表格版的表格由 deck_builder.table() 写入，样张只显示表注。
"""
import argparse
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from deck_builder import Deck  # noqa: E402

RENDER = os.path.join(HERE, "render_pptx_wps.py")


def sample_text(layout_name, name, idx):
    """按版式与占位符名给一句示例文字；返回 None 表示不写（字段 / 图片位）。"""
    n = name or ""
    if n == "页码" or "底图" in n or n == "收尾图":
        return None
    if n == "图示位":
        return "图示区：原生形状图示 / 图表由内容页写入"
    cover = layout_name.startswith("封面")
    if layout_name == "目录":
        if n == "眉标":
            return "目录"
        if n == "标题":
            return "目录标题示例"
        m = re.match(r"目录号(\d+)", n)
        if m:
            return "%02d" % int(m.group(1))
        m = re.match(r"目录文字(\d+)", n)
        if m:
            return "条目 %s：章节标题" % m.group(1)
        m = re.match(r"目标页码(\d+)", n)
        if m:
            return "P%d" % (int(m.group(1)) + 2)
        if n == "页脚":
            return "标题示例 ｜ 副题示例 ｜ 2026-12-30"
        return None
    if layout_name == "章节页":
        if n == "章节水印":
            return "01"
        if n == "章节标题":
            return "章节标题示例"
        if n == "章节副标":
            return "副标示例：一句本章说明"
        if n == "页脚":
            return "页脚示例 ｜ 2026-12-30"
        return None
    if layout_name == "收尾":
        if n == "标题":
            return "收尾句示例：一句话收束"
        if n == "正文":
            return "正文示例：一句补充收尾，呼应封面主张。"
        if n == "页脚":
            return "来源与日期 ｜ 2026-12-30"
        return None
    if cover:
        if "眉标" in n:
            return "品牌 / 主题"
        if "年份" in n:
            return "1969"
        if n == "封面标题":
            return "标题示例"
        if "副题" in n:
            return "副题示例：一句补充说明"
        if "讲者" in n:
            return "讲者 ｜ 2026-12-30"
        return None
    # 正文类
    if n == "眉标":
        return "01 / 章节名"
    if n == "标题":
        return "标题示例：把结论写进标题"
    if n == "页脚":
        return "来源示例 ｜ 2026-12-30"
    if n == "表注":
        return "表注示例：口径与来源说明（表格本体由内容页写入）"
    if n == "图注":
        return "图注示例"
    if n == "锚点数字":
        return "32,768"
    if n == "数字说明":
        return "锚点说明示例：这个数字说明什么"
    if re.match(r"要点\d+$", n):
        return "要点 %s：一句支撑论点" % n[-1]
    if n.startswith("栏标题"):
        return "栏标题"
    if n.startswith("栏条目"):
        return "条目：一句支撑论点"
    if n.startswith("栏锚点数字"):
        return "69%"
    if n.startswith("栏锚点说明"):
        return "说明示例"
    if n.startswith("栏要点"):
        return "要点：一句支撑论点"
    if n.startswith("密排"):
        return "步骤 %s：单行短语示例" % n[-1]
    if n == "主句":
        return "主句示例：一句判断句"
    if n == "支撑句":
        return "支撑句示例：两三行解释说明，用来撑住主句。"
    return "示例文字"


def build_proof(master, out_pptx):
    d = Deck(master)
    for lay in d.prs.slide_masters[0].slide_layouts:
        if (not lay.name.strip()) or lay.name.startswith("（备用）"):
            continue
        s = d.slide(lay.name)
        lay_names = {ph.placeholder_format.idx: ph.name for ph in lay.placeholders}
        for p in list(s.placeholders):
            t = str(p.placeholder_format.type)
            if t.startswith("PICTURE") or t == "SLIDE_NUMBER (13)":
                continue
            pname = lay_names.get(p.placeholder_format.idx, p.name)
            txt = sample_text(lay.name, pname, p.placeholder_format.idx)
            if txt is None:
                continue
            try:
                d.write(s, p.placeholder_format.idx, txt)
            except Exception:
                pass
    d.prune()
    d.save(out_pptx)
    return d


def render(pptx, out_dir, engine):
    cmd = [sys.executable, RENDER, pptx, out_dir]
    if engine:
        cmd += ["--engine", engine]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        sys.stderr.write((r.stdout or "") + (r.stderr or ""))
        raise SystemExit("渲染失败：%s" % pptx)


def contact_sheet(png_dir, names, out_png):
    from PIL import Image, ImageDraw, ImageFont
    files = sorted(f for f in os.listdir(png_dir) if f.lower().startswith("slide-") and f.lower().endswith(".png"))
    if not files:
        raise SystemExit("没有渲染出 PNG")
    cols = 4
    tw, th, pad, cap = 640, 360, 16, 30
    rows = (len(files) + cols - 1) // cols
    W = cols * tw + (cols + 1) * pad
    H = rows * (th + cap) + (rows + 1) * pad
    canvas = Image.new("RGB", (W, H), (245, 245, 242))
    dr = ImageDraw.Draw(canvas)
    try:
        font = ImageFont.truetype("C:/Windows/Fonts/msyh.ttc", 18)
    except Exception:
        font = ImageFont.load_default()
    for i, f in enumerate(files):
        im = Image.open(os.path.join(png_dir, f)).convert("RGB")
        im.thumbnail((tw, th))
        r, c = divmod(i, cols)
        x = pad + c * (tw + pad)
        y = pad + r * (th + cap + pad)
        label = names[i] if i < len(names) else f
        dr.text((x + 2, y), "%02d  %s" % (i + 1, label), fill=(30, 30, 30), font=font)
        canvas.paste(im, (x, y + cap))
    canvas.save(out_png)
    return out_png


def main():
    ap = argparse.ArgumentParser(description="生成一份母版的版式样张（样张册 + 渲染 PNG + 拼图）")
    ap.add_argument("master")
    ap.add_argument("out_dir")
    ap.add_argument("--slug", default="")
    ap.add_argument("--engine", default="")
    a = ap.parse_args()
    master = os.path.abspath(a.master)
    out_dir = os.path.abspath(a.out_dir)
    slug = a.slug or os.path.splitext(os.path.basename(master))[0]
    os.makedirs(out_dir, exist_ok=True)
    proof = os.path.join(out_dir, "%s-layouts.pptx" % slug)
    d = build_proof(master, proof)
    names = [l.name for l in d.prs.slide_masters[0].slide_layouts
             if l.name.strip() and not l.name.startswith("（备用）")]
    png_dir = os.path.join(out_dir, "%s-layouts" % slug)
    render(proof, png_dir, a.engine)
    sheet = contact_sheet(png_dir, names, os.path.join(out_dir, "contact-sheet.png"))
    print("preview:", sheet, "| layouts:", len(names))


if __name__ == "__main__":
    main()

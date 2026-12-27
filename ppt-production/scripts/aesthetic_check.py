# -*- coding: utf-8 -*-
"""只读美学自检 + 文本测量（pptx / python-pptx）。

用法：
    python aesthetic_check.py check <pptx> [--json] [--body-floor-pt 12]
                                      [--project-floor-pt 18] [--max-pictures 1]
    python aesthetic_check.py measure --text "文字" --width-pt 200 --size-pt 15
                                      [--font "Noto Sans SC"] [--line-spacing 1.5]
                                      [--pad-pt 12]
    python aesthetic_check.py selftest [--json]

只读：只用 python-pptx 打开文件读取，不保存、不写回、不修改任何文件。
（`selftest` 例外：它在系统临时目录里现造两份极小的样张再自检，跑完即删。）

口径（与 kernel/typography.md §5、kernel/render-qa.md §3–5 一致）：
  * 字号：run → 段落 → 形状 lstStyle → 版式占位符 → 母版 txStyles 依次解析；
    解析不到记「未解析」，不当通过。
  * 内边距与对齐：bodyPr 的 lIns/rIns/tIns/bIns/anchor 按「页面占位符 → 版式占位符
    → OOXML 默认」解析。**实测（WPS 12.1）占位符走版式继承**：版式写 lIns=0 时，
    页面占位符即使自己没有 bodyPr 属性，渲染出来的文字也贴框左缘，不吃默认 7.2pt。
    早先按页面默认 7.2pt 算可用宽，会把可用宽低估 14.4pt（2026-12-27 复盘里
    「封面标题 100.1%」这个数就是这么来的；按真实内边距算是 106.2%）。
  * 文本度量：优先用本机字体文件（Pillow）量字宽；找不到字体时退化为
    「全角 1.0em / 半角 0.5em」估算并标注 heuristic。
  * 行高：倍数行距按 1.2 × 字号 × 倍数估算；固定行距（Pt）直接用。
  * 结论是**线索**，不是判据：结构检查通过 ≠ 视觉通过，仍要真机渲染 + 用户签收。

v2.4.0 新增 5 类检查（来源：2026-12-27 跨 Agent 成品复盘 §8.1）：
  1) 文字墨迹 vs 图形/容器边线：墨迹跨容器边线记 H；墨迹在容器外但距边线 <6pt 记 S。
  2) 单行文本宽度余量：估算宽 / 可用宽 ≥95% 记 S；≥100%（且 ≤115%，即「本该一行
     却刚好溢出」）记 H。
  3) 表格数据行行高密度：行高 >60pt 且单元格文本约 1 行记 S；>80pt 记 H。
  4) 跨页元素位置一致性：页码 / 页脚在不同版式间位置差 >20pt 记 S。
  5) 前景 / 背景对比度（WCAG）：<3:1 记 H；<4.5:1 记 S（≥18pt 或 ≥14pt 加粗按
     WCAG 大字口径，只判 <3:1）。
  已知不判的：名字带「水印 / watermark」的装饰大字（有意做淡）、压在图片上的文字
  （背景色未知，标为需渲染复核）、表格单元格文字与卡片边线的关系（估算误差大）。

退出码：0 = 没有 H 级线索；1 = 有 H 级线索；2 = 用法或读取错误。
"""
import argparse
import glob
import json
import os
import sys
from collections import Counter

from pptx import Presentation
from pptx.oxml.ns import qn

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
EMU_PT = 12700.0
DEFAULT_BODY_FLOOR = 12.0        # 正文硬底 12 pt（typography.md §4）
ABS_FLOOR = 9.0                  # 任何文字都不低于 9 pt
FOOTNOTE_HINTS = ("页脚", "页码", "眉标", "来源", "注释", "图注", "表注", "编号",
                   "水印", "footnote", "source", "caption", "note", "kicker", "eyebrow")
NON_CONTENT_HINTS = ("封面", "章节", "目录", "收尾", "结尾", "结束", "致谢", "cover",
                     "divider", "section", "closing", "thanks", "end")

# ---- v2.4.0 新增检查的阈值（与 kernel/render-qa.md §3 一致）
CONTAINER_MIN_AREA = 8000.0      # pt²：小于它的是装饰线 / 序号底，不当容器
CONTAINER_MAX_AREA_RATIO = 0.60  # 超过页面 60% 的是背景，不当容器
CONTAINER_MIN_SIDE = 20.0        # 细带 / 细线不当容器
CONTAINER_ALPHA_MIN = 50         # 填充透明度 <50% 视为装饰光斑，不当容器
INK_CLEARANCE_PT = 6.0           # 墨迹在容器外且距边线 <6pt → S
WIDTH_S_RATIO = 0.95
WIDTH_H_RATIO = 1.00
WIDTH_H_CAP_RATIO = 1.15         # 只抓「本该一行却刚好溢出」，长段落正常折行不判
ROW_S_PT = 60.0
ROW_H_PT = 80.0
POS_TOL_PT = 20.0
CONTRAST_H = 3.0
CONTRAST_S = 4.5
LARGE_TEXT_PT = 18.0
LARGE_BOLD_PT = 14.0
DECOR_HINTS = ("水印", "watermark")
DECOR_SIZE_PT = 60.0            # ≥60pt 的装饰大字（年份锚 / 章节编号）对比度不判
INK_TOP_EM = 0.88               # CJK 字面墨迹顶（相对基线向上，em）
INK_BOT_EM = 0.12               # CJK 字面墨迹底（相对基线向下，em）
INK_TOUCH_PT = 1.0              # 墨迹在容器外但距边线 <1pt：按「压线」判 H
DEFAULT_INSETS = {"lIns": 91440, "rIns": 91440, "tIns": 45720, "bIns": 45720}
RECT_GEOMS = ("rect", "roundRect", "snipRoundRect", "round1Rect", "round2SameRect")


# ---------------------------------------------------------------- 字体度量
def is_wide(ch):
    o = ord(ch)
    return (0x2E80 <= o <= 0x9FFF or 0xF900 <= o <= 0xFAFF
            or 0xFE30 <= o <= 0xFE4F or 0xFF00 <= o <= 0xFFEF)


def find_font(name):
    """按字体族名找本机字体文件；找不到返回 None。"""
    if not name:
        return None
    key = name.replace(" ", "").lower()
    roots = [r"C:\Windows\Fonts", "/usr/share/fonts", "/Library/Fonts",
             os.path.expanduser("~/.fonts"), os.path.expanduser("~/Library/Fonts")]
    cands = []
    for root in roots:
        if not os.path.isdir(root):
            continue
        for ext in ("otf", "ttf", "ttc", "OTF", "TTF", "TTC"):
            cands.extend(glob.glob(os.path.join(root, "**", "*.%s" % ext), recursive=True))
    for path in cands:
        base = os.path.splitext(os.path.basename(path))[0].replace(" ", "").lower()
        if base == key or base.startswith(key):
            return path
    return None


_FONT_CACHE = {}
_WIDTH_CACHE = {}


def _pil_font(path, size_pt):
    from PIL import ImageFont
    scale = 8
    px = max(1, int(round(size_pt * scale)))
    key = (path, px)
    if key not in _FONT_CACHE:
        _FONT_CACHE[key] = ImageFont.truetype(path, px)
    return _FONT_CACHE[key], scale


def text_width_pt(text, size_pt, font_path):
    """文本宽度（pt）。font_path 为 None 时退化为估算。"""
    if not text:
        return 0.0
    key = (text, round(size_pt, 2), font_path)
    if key in _WIDTH_CACHE:
        return _WIDTH_CACHE[key]
    if font_path:
        try:
            font, scale = _pil_font(font_path, size_pt)
            val = font.getlength(text) / float(scale)
        except Exception:
            val = sum(1.0 if is_wide(c) else 0.5 for c in text) * size_pt
            font_path = None
    else:
        val = sum(1.0 if is_wide(c) else 0.5 for c in text) * size_pt
    _WIDTH_CACHE[key] = val
    return val


CLOSERS = set("，。、；：！？）】》」』”’%…·,.;:!?)]}")


def tokens(s):
    """中文逐字、英文按词、空格单列。"""
    out, buf = [], ""
    for ch in s:
        if ch == " ":
            if buf:
                out.append(buf)
                buf = ""
            out.append(" ")
        elif is_wide(ch):
            if buf:
                out.append(buf)
                buf = ""
            out.append(ch)
        else:
            buf += ch
    if buf:
        out.append(buf)
    return out


def wrap_lines(text, width_pt, size_pt, font_path):
    """贪心断行（估算），返回每行文本。"""
    lines = []
    for hard in text.split("\n"):
        cur, cur_w = [], 0.0
        for tok in tokens(hard):
            tw = text_width_pt(tok, size_pt, font_path)
            if cur and cur_w + tw > width_pt and tok not in CLOSERS and tok != " ":
                lines.append("".join(cur).rstrip())
                cur, cur_w = [], 0.0
            if not cur and tok == " ":
                continue
            cur.append(tok)
            cur_w += tw
        lines.append("".join(cur).rstrip())
    return lines


def line_factor(font_path):
    """单倍行距下「行高 / 字号」的比值：优先用字体文件的 ascent + descent。"""
    if not font_path:
        return 1.2
    try:
        font, scale = _pil_font(font_path, 100)
        asc, desc = font.getmetrics()
        if asc and desc:
            return (asc + desc) / (100.0 * scale)
    except Exception:
        pass
    return 1.2


_METRIC_CACHE = {}


def font_metrics(font_path):
    """(ascent_em, descent_em)；取不到字体度量时返回 None。"""
    if font_path in _METRIC_CACHE:
        return _METRIC_CACHE[font_path]
    val = None
    if font_path:
        try:
            font, scale = _pil_font(font_path, 100)
            asc, desc = font.getmetrics()
            if asc and desc:
                val = (asc / (100.0 * scale), desc / (100.0 * scale))
        except Exception:
            val = None
    _METRIC_CACHE[font_path] = val
    return val


def line_height_pt(size_pt, spacing, factor=1.2):
    """行高（pt）。spacing 为倍数（float）或固定值（EMU int）；None 视为 1.0。"""
    if spacing is None:
        spacing = 1.0
    if isinstance(spacing, float):
        return size_pt * factor * spacing
    return float(spacing) / EMU_PT


# ---------------------------------------------------------------- 继承解析
def _sz(node):
    if node is None:
        return None
    v = node.get("sz")
    return int(v) / 100.0 if v else None


def _lst_style(el, lvl):
    """返回 (defRPr 节点, pPr 节点) —— 形状 / 占位符的 a:lstStyle。"""
    tx = el.find(qn("p:txBody"))
    if tx is None:
        return None, None
    lst = tx.find(qn("a:lstStyle"))
    if lst is None:
        return None, None
    for n in range(lvl + 1, 0, -1):
        pPr = lst.find(qn("a:lvl%dpPr" % n))
        if pPr is not None:
            return pPr.find(qn("a:defRPr")), pPr
    return None, None


def _lnspc_from_pPr(pPr):
    if pPr is None:
        return None
    ln = pPr.find(qn("a:lnSpc"))
    if ln is None:
        return None
    pct = ln.find(qn("a:spcPct"))
    if pct is not None and pct.get("val"):
        return int(pct.get("val")) / 100000.0
    pts = ln.find(qn("a:spcPts"))
    if pts is not None and pts.get("val"):
        return int(pts.get("val")) / 100.0 * EMU_PT        # 1/100 pt → EMU
    return None


def layout_placeholder(slide, shape):
    if not shape.is_placeholder:
        return None
    try:
        idx = shape.placeholder_format.idx
    except Exception:
        return None
    for ph in slide.slide_layout.placeholders:
        try:
            if ph.placeholder_format.idx == idx:
                return ph
        except Exception:
            continue
    return None


def _master_style(slide, shape, lvl):
    master = slide.slide_layout.slide_master
    kind = "other"
    if shape.is_placeholder:
        try:
            t = str(shape.placeholder_format.type)
        except Exception:
            t = ""
        if "TITLE" in t or "CENTER_TITLE" in t:
            kind = "title"
        elif "BODY" in t or "SUBTITLE" in t or "OBJECT" in t:
            kind = "body"
    node = master._element.find(qn("p:txStyles"))
    if node is None:
        return None, None
    style = node.find(qn("p:%sStyle" % kind))
    if style is None:
        return None, None
    for n in range(lvl + 1, 0, -1):
        pPr = style.find(qn("a:lvl%dpPr" % n))
        if pPr is not None:
            return pPr.find(qn("a:defRPr")), pPr
    return None, None


class _RunShim(object):
    """a:r / a:fld 的最小包装：让页码域也能参与字号、颜色与墨迹估算。

    python-pptx 的 paragraph.runs 只返回 a:r，页码是 a:fld——不包装的话页码永远
    进不了对比度与宽度检查（2026-12-27 复盘里「收尾页页码 2.40:1」就这么漏掉的）。
    """
    __slots__ = ("_r", "text")

    def __init__(self, el, text):
        self._r = el
        self.text = text

    @property
    def rPr(self):
        return self._r.find(qn("a:rPr"))

    @property
    def bold(self):
        rPr = self.rPr
        return bool(rPr is not None and rPr.get("b") == "1")


def para_runs(para):
    """段落里的文字单元：a:r 与 a:fld 都算。"""
    out = []
    for el in para._p:
        if el.tag in (qn("a:r"), qn("a:fld")):
            t = el.find(qn("a:t"))
            out.append(_RunShim(el, (t.text or "") if t is not None else ""))
    return out


def resolve_size(slide, shape, para, run, lay_ph):
    """返回 (字号 pt, 来源)；解析不到返回 (None, "unresolved")。"""
    v = _sz(run._r.find(qn("a:rPr")))
    if v:
        return v, "run"
    pPr = para._p.find(qn("a:pPr"))
    if pPr is not None:
        v = _sz(pPr.find(qn("a:defRPr")))
        if v:
            return v, "para"
    lvl = para.level or 0
    d, _ = _lst_style(shape._element, lvl)
    v = _sz(d)
    if v:
        return v, "shape"
    if lay_ph is not None:
        d, _ = _lst_style(lay_ph._element, lvl)
        v = _sz(d)
        if v:
            return v, "layout"
    d, _ = _master_style(slide, shape, lvl)
    v = _sz(d)
    if v:
        return v, "master"
    return None, "unresolved"


def resolve_spacing(slide, shape, para, lay_ph):
    pPr = para._p.find(qn("a:pPr"))
    v = _lnspc_from_pPr(pPr)
    if v is not None:
        return v
    lvl = para.level or 0
    for el in (shape._element, lay_ph._element if lay_ph is not None else None):
        if el is None:
            continue
        _, pp = _lst_style(el, lvl)
        v = _lnspc_from_pPr(pp)
        if v is not None:
            return v
    _, pp = _master_style(slide, shape, lvl)
    v = _lnspc_from_pPr(pp)
    return v


def resolve_align(slide, shape, para, lay_ph):
    """段落对齐：run 所在段落 → 形状 lstStyle → 版式占位符 → 母版 txStyles → 默认左。"""
    pPr = para._p.find(qn("a:pPr"))
    if pPr is not None and pPr.get("algn"):
        return pPr.get("algn")
    lvl = para.level or 0
    for el in (shape._element, lay_ph._element if lay_ph is not None else None):
        if el is None:
            continue
        _, pp = _lst_style(el, lvl)
        if pp is not None and pp.get("algn"):
            return pp.get("algn")
    _, pp = _master_style(slide, shape, lvl)
    if pp is not None and pp.get("algn"):
        return pp.get("algn")
    return "l"


def resolve_bodypr(shape, lay_ph):
    """内边距（pt）与 anchor：页面 → 版式占位符 → OOXML 默认。

    占位符在渲染时走版式继承（实测 WPS 12.1），所以版式写了 lIns=0 就要按 0 算，
    不能退回默认 7.2pt——否则可用宽被低估 14.4pt，宽度余量与溢出判断都偏保守。
    """
    bodies = []
    for el in (shape._element, lay_ph._element if lay_ph is not None else None):
        if el is None:
            continue
        tx = el.find(qn("p:txBody"))
        if tx is None:
            continue
        b = tx.find(qn("a:bodyPr"))
        if b is not None:
            bodies.append(b)
    out = {}
    for key, dflt in DEFAULT_INSETS.items():
        val = None
        for b in bodies:
            v = b.get(key)
            if v is not None:
                try:
                    val = int(v)
                except ValueError:
                    val = None
                break
        out[key] = (val if val is not None else dflt) / EMU_PT
    anchor = None
    for b in bodies:
        v = b.get("anchor")
        if v is not None:
            anchor = v
            break
    out["anchor"] = anchor or "t"
    return out


def geom_pt(shape, lay_ph):
    out = []
    for attr in ("left", "top", "width", "height"):
        v = getattr(shape, attr, None)
        if v is None and lay_ph is not None:
            v = getattr(lay_ph, attr, None)
        out.append(None if v is None else float(v) / EMU_PT)
    return out


# ---------------------------------------------------------------- 极性与颜色
def theme_colors(prs):
    out = {}
    try:
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        from lxml import etree
        part = prs.slide_masters[0].part.part_related_by(RT.THEME)
        root = etree.fromstring(part.blob)
        scheme = root.find(".//" + qn("a:clrScheme"))
        if scheme is None:
            return out
        for child in scheme:
            name = etree.QName(child).localname
            srgb = child.find(qn("a:srgbClr"))
            sysc = child.find(qn("a:sysClr"))
            if srgb is not None:
                out[name] = srgb.get("val")
            elif sysc is not None:
                out[name] = sysc.get("lastClr") or ("000000" if name.startswith("dk") else "FFFFFF")
        out.update({"tx1": out.get("dk1"), "tx2": out.get("dk2"),
                    "bg1": out.get("lt1"), "bg2": out.get("lt2")})
    except Exception:
        pass
    return {k: v for k, v in out.items() if v}


def _hex_of(clr_parent, theme):
    """从 <a:solidFill> 之类节点里取 6 位十六进制色；取不到返回 None。"""
    if clr_parent is None:
        return None
    node = clr_parent.find(qn("a:srgbClr"))
    if node is not None and node.get("val"):
        return node.get("val").upper()
    node = clr_parent.find(qn("a:schemeClr"))
    if node is not None:
        v = theme.get(node.get("val"))
        if v:
            return v.upper()
    node = clr_parent.find(qn("a:sysClr"))
    if node is not None:
        v = node.get("lastClr")
        if v:
            return v.upper()
    return None


def bg_hex(el, theme):
    csld = el.find(qn("p:cSld"))
    if csld is None:
        return None
    bg = csld.find(qn("p:bg"))
    if bg is None:
        return None
    node = bg.find(".//" + qn("a:srgbClr"))
    if node is not None and node.get("val"):
        return node.get("val").upper()
    node = bg.find(".//" + qn("a:schemeClr"))
    if node is not None:
        return theme.get(node.get("val"))
    return None


def luminance(hex6):
    try:
        rgb = [int(hex6[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]
    except Exception:
        return None

    def f(c):
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(rgb[0]) + 0.7152 * f(rgb[1]) + 0.0722 * f(rgb[2])


def contrast_ratio(fg, bg):
    l1, l2 = luminance(fg), luminance(bg)
    if l1 is None or l2 is None:
        return None
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def resolve_color(slide, shape, para, run, lay_ph, theme):
    """run 前景色：run → 段落 defRPr → 形状 lstStyle → 版式占位符 → 母版 txStyles。"""
    rPr = run._r.find(qn("a:rPr"))
    if rPr is not None:
        v = _hex_of(rPr.find(qn("a:solidFill")), theme)
        if v:
            return v, "run"
    pPr = para._p.find(qn("a:pPr"))
    if pPr is not None:
        v = _hex_of(pPr.find(qn("a:defRPr")).find(qn("a:solidFill"))
                    if pPr.find(qn("a:defRPr")) is not None else None, theme)
        if v:
            return v, "para"
    lvl = para.level or 0
    d, _ = _lst_style(shape._element, lvl)
    if d is not None:
        v = _hex_of(d.find(qn("a:solidFill")), theme)
        if v:
            return v, "shape"
    if lay_ph is not None:
        d, _ = _lst_style(lay_ph._element, lvl)
        if d is not None:
            v = _hex_of(d.find(qn("a:solidFill")), theme)
            if v:
                return v, "layout"
    d, _ = _master_style(slide, shape, lvl)
    if d is not None:
        v = _hex_of(d.find(qn("a:solidFill")), theme)
        if v:
            return v, "master"
    return None, "unresolved"


# ---------------------------------------------------------------- 容器（图形边线）
def _shape_geom_name(sp):
    spPr = sp._element.spPr
    if spPr is None:
        return None
    g = spPr.find(qn("a:prstGeom"))
    return g.get("prst") if g is not None else None


def _round_adj(sp):
    """roundRect 的圆角半径（pt）：adj 默认 16667（16.67% × 短边）。"""
    spPr = sp._element.spPr
    if spPr is None:
        return 0.0
    g = spPr.find(qn("a:prstGeom"))
    if g is None:
        return 0.0
    av = g.find(qn("a:avLst"))
    if av is None:
        return None
    for gd in av.findall(qn("a:gd")):
        if gd.get("name") == "adj":
            fmla = gd.get("fmla") or ""
            if fmla.startswith("val "):
                try:
                    return int(fmla[4:]) / 100000.0
                except ValueError:
                    return None
    return None


def _shape_fill(sp, theme):
    """返回 (是否有填充, 填充色或 None)。渐变算「有填充」但颜色记 None。"""
    spPr = sp._element.spPr
    if spPr is None:
        return False, None
    sf = spPr.find(qn("a:solidFill"))
    if sf is not None:
        alpha = sf.find(".//" + qn("a:alpha"))
        if alpha is not None:
            try:
                if int(alpha.get("val")) < CONTAINER_ALPHA_MIN * 1000:
                    return False, None          # 装饰光斑
            except (TypeError, ValueError):
                pass
        return True, _hex_of(sf, theme)
    if spPr.find(qn("a:gradFill")) is not None:
        return True, None
    if spPr.find(qn("a:blipFill")) is not None:
        return True, None
    return False, None


def _shape_line(sp, theme):
    """返回 (是否有描边, 颜色, 线宽 pt)。"""
    spPr = sp._element.spPr
    if spPr is None:
        return False, None, 0.0
    ln = spPr.find(qn("a:ln"))
    if ln is None or ln.find(qn("a:noFill")) is not None:
        return False, None, 0.0
    w = ln.get("w")
    try:
        w_pt = int(w) / EMU_PT if w else 0.75
    except (TypeError, ValueError):
        w_pt = 0.75
    col = _hex_of(ln.find(qn("a:solidFill")), theme)
    return True, col, w_pt


def collect_containers(slide, theme, sw, sh):
    """版式 / 母版 / 页面上带填充或描边的矩形容器（面积 >8000 pt²、占页面 <60%）。

    装饰线（细线、序号底）、渐变背景、椭圆光斑、fig| 前缀的图示形状都不算容器。
    """
    out = []
    page_area = sw * sh
    for src, shapes in (("页面", slide.shapes), ("版式", slide.slide_layout.shapes),
                        ("母版", slide.slide_layout.slide_master.shapes)):
        for sp in shapes:
            try:
                if sp.is_placeholder:
                    continue
                if getattr(sp, "has_table", False) and sp.has_table:
                    continue
                if sp.shape_type == 13 or sp._element.find(".//" + qn("a:blip")) is not None:
                    continue
                if sp.name.startswith("fig|"):
                    continue
                if sp.has_text_frame and sp.text_frame.text.strip():
                    continue
                l, t, w, h = (getattr(sp, k, None) for k in ("left", "top", "width", "height"))
                if None in (l, t, w, h):
                    continue
                l, t, w, h = l / EMU_PT, t / EMU_PT, w / EMU_PT, h / EMU_PT
                geom = _shape_geom_name(sp)
                if geom not in RECT_GEOMS:
                    continue
                area = w * h
                if area < CONTAINER_MIN_AREA or area > page_area * CONTAINER_MAX_AREA_RATIO:
                    continue
                if min(w, h) < CONTAINER_MIN_SIDE:
                    continue
                has_fill, fill_hex = _shape_fill(sp, theme)
                has_line, line_hex, line_w = _shape_line(sp, theme)
                if not has_fill and not has_line:
                    continue
                radius = 0.0
                if geom != "rect":
                    adj = _round_adj(sp)
                    if adj is None:
                        adj = 0.16667
                    radius = min(w, h) * adj
                out.append({"name": sp.name, "src": src, "rect": (l, t, l + w, t + h),
                            "area": area, "fill": fill_hex, "line": line_hex,
                            "band": max(line_w if has_line else 0.0, 1.5),
                            "radius": radius})
            except Exception:
                continue
    return out


def _fill_hex_any(sp, theme):
    """形状填充色（纯色或渐变首色）；无填充 / 装饰光斑返回 None；图片返回 "PIC"。

    只认矩形类几何：椭圆光斑的包围盒远大于形状本身，拿它当背景会误报。
    """
    spPr = sp._element.spPr
    if spPr is None:
        return None
    if _shape_geom_name(sp) not in RECT_GEOMS:
        return None
    sf = spPr.find(qn("a:solidFill"))
    if sf is not None:
        alpha = sf.find(".//" + qn("a:alpha"))
        if alpha is not None:
            try:
                if int(alpha.get("val")) < CONTAINER_ALPHA_MIN * 1000:
                    return None            # 半透明装饰光斑不是背景
            except (TypeError, ValueError):
                pass
        return _hex_of(sf, theme)
    gf = spPr.find(qn("a:gradFill"))
    if gf is not None:
        gs = gf.find(".//" + qn("a:gs"))
        return _hex_of(gs, theme) if gs is not None else None
    if spPr.find(qn("a:blipFill")) is not None:
        return "PIC"
    return None


def collect_bg_layers(slide, theme):
    """按绘制顺序（母版 → 版式 → 页面，页面内按文档顺序）收集带填充的形状。"""
    out = []
    for prio, shapes in ((0, slide.slide_layout.slide_master.shapes),
                         (1, slide.slide_layout.shapes),
                         (2, slide.shapes)):
        for order, sp in enumerate(shapes):
            try:
                l, t, w, h = (getattr(sp, k, None) for k in ("left", "top", "width", "height"))
                if None in (l, t, w, h):
                    continue
                hexv = _fill_hex_any(sp, theme)
                if hexv is None:
                    continue
                out.append({"prio": prio, "order": order,
                            "rect": (l / EMU_PT, t / EMU_PT, (l + w) / EMU_PT, (t + h) / EMU_PT),
                            "hex": hexv, "name": sp.name})
            except Exception:
                continue
    return out


def bg_for_ink(ink, layers, page_bg):
    """墨迹的实际背景：包含墨迹的最上层带填充形状；图片 → (None, "图片")。"""
    best = None
    for lay in layers:
        if not _ink_contains(lay["rect"], ink, tol=0.0):
            continue
        key = (lay["prio"], lay["order"])
        if best is None or key > best[0]:
            best = (key, lay)
    if best is None:
        return (page_bg, "页面背景") if page_bg else (None, None)
    lay = best[1]
    if lay["hex"] == "PIC":
        return None, "图片"
    return lay["hex"], "图形「%s」" % lay["name"]


def _rects_overlap(a, b):
    return min(a[2], b[2]) - max(a[0], b[0]) > 0 and min(a[3], b[3]) - max(a[1], b[1]) > 0


def _ink_contains(rect, ink, tol=0.5):
    return (ink[0] >= rect[0] - tol and ink[1] >= rect[1] - tol
            and ink[2] <= rect[2] + tol and ink[3] <= rect[3] + tol)


def _outside_gap(rect, ink):
    """墨迹完全在容器外时，返回 (间距 pt, 边名, 平行方向重叠比例)；否则 None。"""
    l, t, r, b = rect
    x0, y0, x1, y1 = ink
    if x1 <= l:
        gap, edge, ov = l - x1, "左边线", (min(y1, b) - max(y0, t)) / max(1e-6, y1 - y0)
    elif x0 >= r:
        gap, edge, ov = x0 - r, "右边线", (min(y1, b) - max(y0, t)) / max(1e-6, y1 - y0)
    elif y1 <= t:
        gap, edge, ov = t - y1, "上边线", (min(x1, r) - max(x0, l)) / max(1e-6, x1 - x0)
    elif y0 >= b:
        gap, edge, ov = y0 - b, "下边线", (min(x1, r) - max(x0, l)) / max(1e-6, x1 - x0)
    else:
        return None
    return gap, edge, ov


def ink_vs_containers(ink, containers):
    """返回 (H 容器, H 间距, H 边名, S 容器, S 间距, S 边名)；都没有时对应项为 None。

    墨迹跨边线、或在容器外但距边线 <1pt（视觉上已经贴到线）→ H；
    在容器外且 1pt ≤ 间距 <6pt → S。
    """
    hit_h = hit_s = None
    gap_h = edge_h = gap_s = edge_s = None
    for c in containers:
        rect = c["rect"]
        if _ink_contains(rect, ink):
            continue
        if _rects_overlap(rect, ink):
            # 圆角容器：墨迹只压在圆角外的空白角上不算压线
            if c["radius"] > 0:
                r = c["radius"]
                l, t, rr, b = rect
                corner = ((ink[2] <= l + r and ink[3] <= t + r)
                          or (ink[0] >= rr - r and ink[3] <= t + r)
                          or (ink[2] <= l + r and ink[1] >= b - r)
                          or (ink[0] >= rr - r and ink[1] >= b - r))
                if corner:
                    continue
            if hit_h is None or c["area"] < hit_h["area"]:
                hit_h, gap_h, edge_h = c, 0.0, "边线"
            continue
        res = _outside_gap(rect, ink)
        if not res or res[2] < 0.5:
            continue
        gap, edge, _ = res
        if gap < INK_TOUCH_PT:
            if hit_h is None or c["area"] < hit_h["area"]:
                hit_h, gap_h, edge_h = c, gap, edge
        elif gap < INK_CLEARANCE_PT:
            if hit_s is None or gap < gap_s:
                hit_s, gap_s, edge_s = c, gap, edge
    return hit_h, gap_h, edge_h, hit_s, gap_s, edge_s


# ---------------------------------------------------------------- 墨迹估算
def estimate_ink(shape, lay_ph, paras, font_path=None, factor=1.2):
    """按段落估算墨迹矩形 (x0, y0, x1, y1)（pt）。

    paras: [(text, size, lh, lines, align)]，lines 为估算断行结果。
    墨迹按 CJK 字面算：基线上 0.88em、基线下 0.12em；基线 = 行框顶 + 字体 ascent。
    （早先按「行框顶 + 行高 - 字号」估，会把墨迹顶低估约 0.17em——8pt 字差 1.3pt，
    正好把「贴到卡片边线」判成「离边线还有 1.6pt」。）
    """
    l, t, w, h = geom_pt(shape, lay_ph)
    if None in (l, t, w, h):
        return None
    bp = resolve_bodypr(shape, lay_ph)
    block_h = sum(lh * len(lines) for (_, size, lh, lines, _) in paras)
    if not paras or block_h <= 0:
        return None
    anchor = bp["anchor"]
    if anchor == "ctr":
        top = t + (h - block_h) / 2.0
    elif anchor == "b":
        top = t + h - bp["bIns"] - block_h
    else:
        top = t + bp["tIns"]
    met = font_metrics(font_path)
    asc_em = met[0] if met else factor * 0.8
    first_size, first_lh = paras[0][1], paras[0][2]
    last_size, last_lh = paras[-1][1], paras[-1][2]
    lead_first = max(0.0, first_lh - first_size * factor) * 0.5
    lead_last = max(0.0, last_lh - last_size * factor) * 0.5
    ink_top = top + lead_first + max(0.0, first_size * (asc_em - INK_TOP_EM))
    last_top = top + block_h - last_lh
    ink_bottom = last_top + lead_last + last_size * (asc_em + INK_BOT_EM)
    return (l, ink_top, l + w, ink_bottom)


def _para_ink_x(shape, lay_ph, para_info, font_path):
    """单段墨迹的 x 范围（按对齐方式）。"""
    l, t, w, h = geom_pt(shape, lay_ph)
    bp = resolve_bodypr(shape, lay_ph)
    avail_w = w - bp["lIns"] - bp["rIns"]
    text, size, lh, lines, align = para_info
    widths = [text_width_pt(x, size, font_path) for x in lines] or [0.0]
    lo, hi = None, None
    for lw in widths:
        if align == "ctr":
            x0 = l + bp["lIns"] + (avail_w - lw) / 2.0
        elif align == "r":
            x0 = l + w - bp["rIns"] - lw
        else:
            x0 = l + bp["lIns"]
        x1 = x0 + lw
        lo = x0 if lo is None else min(lo, x0)
        hi = x1 if hi is None else max(hi, x1)
    return lo, hi


def _element_kind(shape):
    """页码 / 页脚这类跨页元素；不是返回 None。"""
    try:
        ptype = str(shape.placeholder_format.type) if shape.is_placeholder else ""
    except Exception:
        ptype = ""
    nm = (shape.name or "").lower()
    if "SLIDE_NUMBER" in ptype or "页码" in shape.name or "pagenum" in nm or "page number" in nm:
        return "页码"
    if "FOOTER" in ptype or "页脚" in shape.name or "footer" in nm:
        return "页脚"
    return None


def _is_decor(name):
    low = (name or "").lower()
    return any(h in low for h in DECOR_HINTS)


# ---------------------------------------------------------------- 主检查
def check(path, body_floor, project_floor, max_pictures, allow_low_contrast=None):
    prs = Presentation(path)
    theme = theme_colors(prs)
    sw = prs.slide_width / EMU_PT
    sh = prs.slide_height / EMU_PT
    findings = []
    per_page = []
    unresolved_runs = 0
    total_runs = 0
    small_runs = 0
    content_polarity = {}
    font_path = find_font("Noto Sans SC")
    factor = line_factor(font_path)
    stats = {"runs": 0, "small": 0, "notes": 0, "min": None, "note_min": None}
    pos_records = {}
    counters = {"ink_edge": 0, "width": 0, "row": 0, "pos": 0, "contrast": 0,
                "contrast_skipped": 0, "contrast_allowed": 0}
    allow_low_contrast = {x.upper() for x in (allow_low_contrast or ())}

    def add(slide_no, layout, sev, kind, shape_name, detail, basis):
        findings.append({"slide": slide_no, "layout": layout, "severity": sev,
                         "kind": kind, "shape": shape_name, "detail": detail,
                         "basis": basis})

    for i, slide in enumerate(prs.slides, 1):
        layout = slide.slide_layout.name
        is_content = (i > 1) and not any(h in layout.lower() for h in NON_CONTENT_HINTS)
        page = {"slide": i, "layout": layout, "content": is_content,
                "pictures": 0, "tables": 0, "min_size": None, "polarity": None}

        # 极性
        hexbg = None
        for el in (slide._element, slide.slide_layout._element,
                   slide.slide_layout.slide_master._element):
            hexbg = bg_hex(el, theme)
            if hexbg:
                break
        if hexbg:
            lum = luminance(hexbg)
            if lum is not None:
                page["polarity"] = "dark" if lum < 0.18 else "light"
                if is_content:
                    content_polarity.setdefault(page["polarity"], []).append(i)
        page_bg = hexbg

        containers = collect_containers(slide, theme, sw, sh)
        bg_layers = collect_bg_layers(slide, theme)

        boxes = []
        for shape in slide.shapes:
            lay_ph = layout_placeholder(slide, shape)
            l, t, w, h = geom_pt(shape, lay_ph)
            name = shape.name
            # python-pptx 克隆占位符时会改名（Text Placeholder N），注释类判断要看版式里的原名
            eff_name = lay_ph.name if lay_ph is not None else shape.name
            size_bucket, note_bucket = [], []

            if shape.shape_type == 13 or shape._element.find(".//" + qn("a:blip")) is not None:
                page["pictures"] += 1
            if getattr(shape, "has_table", False) and shape.has_table:
                page["tables"] += 1
                if l is not None and w and h:
                    area = (w * h) / (sw * sh)
                    if area > 0.5:
                        add(i, layout, "S", "表格占比过高", name,
                            "表格约占页面 %.0f%%；考虑换图示或拆页" % (area * 100), "geometry")
                _check_table_rows(i, layout, slide, shape, font_path, add, counters)
                for row in shape.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                if not run.text.strip():
                                    continue
                                total_runs += 1
                                size, src = resolve_size(slide, shape, para, run, None)
                                if size is None:
                                    unresolved_runs += 1
                                else:
                                    _track_size(size, i, eff_name, page)
                                    (note_bucket if _is_note(eff_name)
                                     else size_bucket).append((size, src))
                _emit_sizes(i, layout, eff_name, size_bucket, note_bucket,
                            body_floor, project_floor, add, stats)
                continue

            if not shape.has_text_frame:
                continue
            tf = shape.text_frame
            has_text = bool(tf.text.strip())
            if has_text and None not in (l, t, w, h):
                boxes.append((name, l, t, w, h))

            if l is not None and None not in (l, t, w, h):
                if l < -1 or t < -1 or l + w > sw + 1 or t + h > sh + 1:
                    add(i, layout, "H", "越界", name,
                        "形状框 (%.1f, %.1f, %.1f, %.1f) pt 超出页面 %.0f×%.0f pt"
                        % (l, t, w, h, sw, sh), "geometry")

            kind_el = _element_kind(shape)
            if kind_el and None not in (l, t, w, h):
                pos_records.setdefault(kind_el, []).append((i, layout, (l, t), eff_name))

            if not has_text:
                continue

            body_pr = tf._txBody.find(qn("a:bodyPr"))
            autofit = body_pr is not None and body_pr.find(qn("a:normAutofit")) is not None
            bp = resolve_bodypr(shape, lay_ph)
            avail_w = (w - bp["lIns"] - bp["rIns"]) if w else None
            avail_h = (h - bp["tIns"] - bp["bIns"]) if h else None

            block_h = 0.0
            n_lines_total = 0
            unresolved_here = 0
            last_lh, last_size = 0.0, 0.0
            para_infos = []
            color_samples = []
            for pi, para in enumerate(tf.paragraphs, 1):
                runs = para_runs(para)
                text = "".join(r.text for r in runs)
                if not text.strip():
                    continue
                sizes = []
                first_run = None
                for run in runs:
                    if not run.text.strip():
                        continue
                    total_runs += 1
                    if first_run is None:
                        first_run = run
                    size, src = resolve_size(slide, shape, para, run, lay_ph)
                    if size is None:
                        unresolved_runs += 1
                        unresolved_here += 1
                    else:
                        sizes.append(size)
                        _track_size(size, i, eff_name, page)
                        (note_bucket if _is_note(eff_name)
                         else size_bucket).append((size, src))
                size = max(sizes) if sizes else None
                if size is None or avail_w is None or avail_w <= 0:
                    continue
                spacing = resolve_spacing(slide, shape, para, lay_ph)
                lines = wrap_lines(text, avail_w, size, font_path)
                n_lines_total += len(lines)
                lh = line_height_pt(size, spacing, factor)
                block_h += lh * len(lines)
                last_lh, last_size = lh, size
                align = resolve_align(slide, shape, para, lay_ph)
                para_infos.append((text, size, lh, lines, align))

                # ② 单行文本宽度余量
                full_w = text_width_pt(text, size, font_path)
                ratio = full_w / avail_w
                if WIDTH_S_RATIO <= ratio < WIDTH_H_RATIO:
                    add(i, layout, "S", "文本宽度余量不足", name,
                        "第 %d 段估算宽 %.1f pt / 可用 %.1f pt = %.1f%%（≥95%%，接近折行）"
                        % (pi, full_w, avail_w, ratio * 100), "estimate")
                    counters["width"] += 1
                elif WIDTH_H_RATIO <= ratio <= WIDTH_H_CAP_RATIO and len(lines) <= 2:
                    add(i, layout, "H", "文本宽度零余量", name,
                        "第 %d 段估算宽 %.1f pt / 可用 %.1f pt = %.1f%%（本该一行，"
                        "渲染时可能在折行与不折之间摇摆）"
                        % (pi, full_w, avail_w, ratio * 100), "estimate")
                    counters["width"] += 1

                if len(lines) >= 2:
                    last = lines[-1].strip()
                    if last and len(last) <= 2 and all(is_wide(c) for c in last):
                        add(i, layout, "H", "孤字末行", name,
                            "第 %d 段末行只剩「%s」（估算断行）" % (pi, last), "estimate")

                if first_run is not None and not _is_decor(eff_name):
                    col, src = resolve_color(slide, shape, para, first_run, lay_ph, theme)
                    if col:
                        bold = first_run.bold
                        color_samples.append((col, size, bold, src))

            _emit_sizes(i, layout, eff_name, size_bucket, note_bucket,
                        body_floor, project_floor, add, stats)

            if unresolved_here:
                add(i, layout, "S", "字号未解析", name,
                    "%d 个 run 的字号在 run / 段落 / 形状 / 版式 / 母版都解析不到，"
                    "该形状的溢出与孤字判断不完整" % unresolved_here, "declared")

            # 末行按「可见墨迹高度 ≈ 1 em」计：行框的下伸部分溢出框外不算视觉溢出
            visual_h = block_h - (last_lh - last_size) if n_lines_total else 0.0

            if avail_h and avail_h > 0 and not autofit:
                if visual_h > avail_h * 1.02 and visual_h - avail_h > 2.0:
                    add(i, layout, "H", "溢出估算", name,
                        "估算块高 %.1f pt > 可用 %.1f pt（%d 行）"
                        % (visual_h, avail_h, n_lines_total), "estimate")
                elif n_lines_total >= 2 and visual_h > avail_h * 0.95:
                    add(i, layout, "S", "拥挤", name,
                        "估算块高 %.1f pt ≈ 可用 %.1f pt（%d 行）"
                        % (visual_h, avail_h, n_lines_total), "estimate")
            elif autofit and avail_h and visual_h > avail_h * 1.02:
                add(i, layout, "S", "自动缩字", name,
                    "文本超出框高 %.1f pt，版式开了自动缩字，字号会被压小"
                    % (visual_h - avail_h), "estimate")

            # ① 文字墨迹 vs 容器边线
            if para_infos:
                ink = estimate_ink(shape, lay_ph, para_infos, font_path, factor)
                if ink is not None:
                    x_lo, x_hi = None, None
                    for info in para_infos:
                        a, b = _para_ink_x(shape, lay_ph, info, font_path)
                        x_lo = a if x_lo is None else min(x_lo, a)
                        x_hi = b if x_hi is None else max(x_hi, b)
                    ink = (x_lo, ink[1], x_hi, ink[3])
                    hit_h, gap_h, edge_h, hit_s, gap_s, edge_s = ink_vs_containers(
                        ink, containers)
                    if hit_h is not None:
                        add(i, layout, "H", "文字压容器边线", name,
                            "墨迹 (%.1f, %.1f)–(%.1f, %.1f) pt 压在「%s」（%s）%s上"
                            "（间距 %.1f pt）"
                            % (ink[0], ink[1], ink[2], ink[3], hit_h["name"], hit_h["src"],
                               edge_h or "边线", gap_h or 0.0),
                            "estimate")
                        counters["ink_edge"] += 1
                    elif hit_s is not None:
                        add(i, layout, "S", "文字贴容器边线", name,
                            "墨迹距「%s」（%s）%s 仅 %.1f pt（<%.0f pt）"
                            % (hit_s["name"], hit_s["src"], edge_s or "边线",
                               gap_s or 0.0, INK_CLEARANCE_PT),
                            "estimate")
                        counters["ink_edge"] += 1

                    # ⑤ 对比度（装饰水印 / ≥60pt 的装饰大字不判）
                    if color_samples and not _is_decor(eff_name):
                        bg, bg_src = bg_for_ink(ink, bg_layers, page_bg)
                        if bg is None:
                            counters["contrast_skipped"] += 1
                        else:
                            worst = None
                            for col, size, bold, src in color_samples:
                                if size >= DECOR_SIZE_PT:
                                    continue          # 装饰大字（年份锚等）不判
                                r = contrast_ratio(col, bg)
                                if r is None:
                                    continue
                                large = size >= LARGE_TEXT_PT or (bold and size >= LARGE_BOLD_PT)
                                if worst is None or r < worst[0]:
                                    worst = (r, col, size, large, src)
                            if worst:
                                r, col, size, large, src = worst
                                if col.upper() in allow_low_contrast:
                                    # 母版设计色放行（--allow-low-contrast）：只计数，不计入 H/S
                                    counters["contrast_allowed"] += 1
                                elif r < CONTRAST_H:
                                    add(i, layout, "H", "对比度不足", name,
                                        "前景 #%s / 背景 #%s（%s）= %.2f:1 < %.1f:1，"
                                        "%.1f pt%s"
                                        % (col, bg, bg_src, r, CONTRAST_H, size,
                                           "（大字）" if large else ""), "declared")
                                    counters["contrast"] += 1
                                elif r < CONTRAST_S and not large:
                                    add(i, layout, "S", "对比度偏低", name,
                                        "前景 #%s / 背景 #%s（%s）= %.2f:1 < %.1f:1，"
                                        "%.1f pt"
                                        % (col, bg, bg_src, r, CONTRAST_S, size), "declared")
                                    counters["contrast"] += 1

        # 文本框互相重叠（都有文字）
        for a in range(len(boxes)):
            for b in range(a + 1, len(boxes)):
                n1, l1, t1, w1, h1 = boxes[a]
                n2, l2, t2, w2, h2 = boxes[b]
                ox = min(l1 + w1, l2 + w2) - max(l1, l2)
                oy = min(t1 + h1, t2 + h2) - max(t1, t2)
                if ox <= 0 or oy <= 0:
                    continue
                ratio = (ox * oy) / max(1e-6, min(w1 * h1, w2 * h2))
                if ratio > 0.5:
                    add(i, layout, "H", "文本重叠", "%s × %s" % (n1, n2),
                        "两个有文字的框重叠 %.0f%%（按框算，需渲染确认）" % (ratio * 100),
                        "geometry")

        if is_content and page["pictures"] > max_pictures:
            add(i, layout, "S", "图片张数", "页面",
                "%d 张图 > 本次上限 %d（scene.md 未给时取保守默认）"
                % (page["pictures"], max_pictures), "geometry")
        per_page.append(page)

    min_size = stats["min"] or (None, None, None)

    # ④ 跨页元素位置一致性（页码 / 页脚）
    for kind, recs in pos_records.items():
        if len(recs) < 2:
            continue
        cnt = Counter((round(l, 1), round(t, 1)) for _, _, (l, t), _ in recs)
        ref, ref_n = cnt.most_common(1)[0]
        for slide_no, lay, (l, t), nm in recs:
            if abs(l - ref[0]) > POS_TOL_PT or abs(t - ref[1]) > POS_TOL_PT:
                add(slide_no, lay, "S", "跨页元素位置不一致", nm,
                    "%s 在本页 (%.1f, %.1f) pt，全册多数页为 (%.1f, %.1f) pt"
                    "（%d 页一致），差 >%.0f pt"
                    % (kind, l, t, ref[0], ref[1], ref_n, POS_TOL_PT), "geometry")
                counters["pos"] += 1

    # 极性一致
    if len(content_polarity) > 1:
        detail = "；".join("%s：%s" % (k, "、".join("P%d" % x for x in v))
                          for k, v in sorted(content_polarity.items()))
        findings.append({"slide": 0, "layout": "整册", "severity": "H",
                         "kind": "内容页极性混乱", "shape": "整册",
                         "detail": detail, "basis": "declared"})

    # 复用 deck_builder.audit()（页面装饰形状 / 空占位符 / 字体声明 / idx 重复）
    audit_note = None
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import deck_builder
        d = deck_builder.Deck.__new__(deck_builder.Deck)
        d.prs = prs
        d.style = dict(deck_builder.DEFAULT_STYLE)
        rep = d.audit()
        for p in rep.get("problems", []):
            no = p.get("slide")
            lay = p.get("layout", "")
            if p.get("own_xfrm"):
                add(no, lay, "H", "占位符自带 xfrm", "占位符",
                    "idx %s：改版式不再生效" % p["own_xfrm"], "geometry")
            if p.get("stray_shapes"):
                add(no, lay, "H", "页面装饰形状", "、".join(p["stray_shapes"][:4]),
                    "页面级自由形状 %d 个（内容图形应走 fig| 前缀）"
                    % len(p["stray_shapes"]), "geometry")
            if p.get("blank_placeholders"):
                add(no, lay, "H", "空占位符", "占位符",
                    "idx %s 未填内容" % p["blank_placeholders"], "geometry")
            if p.get("dup_idx"):
                add(no, lay, "H", "占位符 idx 重复", "占位符",
                    "idx %s 出现多次，PowerPoint 会报文件损坏" % p["dup_idx"], "geometry")
            if p.get("no_font"):
                add(no, lay, "H", "字体声明缺失", "文字 run",
                    "例：%s" % " / ".join(p["no_font"][:3]), "declared")
            if not p.get("placeholders"):
                add(no, lay, "S", "无占位符", "页面",
                    "该页没有继承版式占位符", "geometry")
    except Exception as exc:
        audit_note = "未复用 deck_builder.audit()：%s" % exc

    h = [f for f in findings if f["severity"] == "H"]
    s = [f for f in findings if f["severity"] == "S"]
    summary = {
        "slides": len(per_page),
        "canvas_pt": [round(sw, 1), round(sh, 1)],
        "font_metric": font_path or "heuristic",
        "H": len(h), "S": len(s),
        "runs": total_runs, "unresolved_runs": unresolved_runs,
        "body_runs": stats["runs"], "small_runs": stats["small"],
        "small_ratio": (round(stats["small"] / float(stats["runs"]), 4)
                        if stats["runs"] else None),
        "min_size_pt": min_size[0], "min_size_at": ({"slide": min_size[1], "shape": min_size[2]}
                                                   if min_size[0] else None),
        "content_polarity": {k: v for k, v in content_polarity.items()},
        "note_runs": stats["notes"],
        "note_min": stats["note_min"],
        "audit": audit_note or "ok",
        "v240_checks": counters,
    }
    return {"file": path, "pages": per_page, "findings": findings, "summary": summary}


def _check_table_rows(slide_no, layout, slide, shape, font_path, add, counters):
    """③ 表格数据行行高密度：>60pt 且单元格文本约 1 行记 S；>80pt 记 H。"""
    try:
        tbl = shape.table
    except Exception:
        return
    cols = []
    for col in tbl.columns:
        try:
            cols.append(col.width / EMU_PT)
        except Exception:
            cols.append(None)
    for ri, row in enumerate(tbl.rows):
        if ri == 0:
            continue                      # 表头行不判
        try:
            h_pt = row.height / EMU_PT if row.height else None
        except Exception:
            h_pt = None
        if h_pt is None or h_pt <= ROW_S_PT:
            continue
        max_lines = 0
        has_text = False
        for ci, cell in enumerate(row.cells):
            txt = cell.text_frame.text.strip()
            if not txt:
                continue
            has_text = True
            size = None
            for para in cell.text_frame.paragraphs:
                for run in para.runs:
                    if not run.text.strip():
                        continue
                    v, _ = resolve_size(slide, shape, para, run, None)
                    if v:
                        size = max(size or 0, v)
            if size is None:
                size = 12.5            # deck_builder 默认表体字号
            cw = cols[ci] if ci < len(cols) else None
            if not cw:
                continue
            ml = cell.margin_left if cell.margin_left is not None else 91440
            mr = cell.margin_right if cell.margin_right is not None else 91440
            avail = cw - (ml + mr) / EMU_PT
            if avail <= 0:
                continue
            max_lines = max(max_lines, len(wrap_lines(txt, avail, size, font_path)))
        if not has_text or max_lines > 1:
            continue
        if h_pt > ROW_H_PT:
            add(slide_no, layout, "H", "表格行高过大", shape.name,
                "数据行行高 %.1f pt > %.0f pt，而单元格文本只有 1 行；"
                "行内大片空白，考虑压缩行高或补内容" % (h_pt, ROW_H_PT), "geometry")
            counters["row"] += 1
        else:
            add(slide_no, layout, "S", "表格行高偏大", shape.name,
                "数据行行高 %.1f pt > %.0f pt，而单元格文本只有 1 行"
                % (h_pt, ROW_S_PT), "geometry")
            counters["row"] += 1


def _track_size(size, slide_no, shape_name, page):
    if page["min_size"] is None or size < page["min_size"]:
        page["min_size"] = round(size, 2)
        page["min_size_shape"] = shape_name
        page["min_size_slide"] = slide_no


def _is_note(name):
    """注释类形状（页脚 / 页码 / 眉标 / 来源 / 图注 / 表注 …）的小字不判 H，只记录。"""
    return any(h in name.lower() for h in FOOTNOTE_HINTS)


def _emit_sizes(slide_no, layout, name, sizes, note_sizes, body_floor, project_floor,
                add, stats):
    """一个形状的字号线索：按形状聚合，不逐 run 刷屏。"""
    stats["notes"] += len(note_sizes)
    if note_sizes:
        mn = min(s for s, _ in note_sizes)
        cur = stats["note_min"]
        if cur is None or mn < cur[0]:
            stats["note_min"] = (mn, slide_no, name)
    if not sizes:
        return
    stats["runs"] += len(sizes)
    vals = [s for s, _ in sizes]
    srcs = "/".join(sorted({src for _, src in sizes}))
    lo, hi = min(vals), max(vals)
    rng = "%.1f pt" % lo if abs(hi - lo) < 0.05 else "%.1f–%.1f pt" % (lo, hi)
    tail = "（%d 个 run，来源 %s）" % (len(vals), srcs)
    small = [s for s in vals if s < body_floor]
    stats["small"] += len(small)
    cur = stats["min"]
    if cur is None or lo < cur[0]:
        stats["min"] = (lo, slide_no, name)
    if lo < ABS_FLOOR:
        add(slide_no, layout, "H", "字号过小", name,
            "%s < 绝对下限 %.1f pt%s" % (rng, ABS_FLOOR, tail), "declared")
    elif small:
        add(slide_no, layout, "H", "字号低于正文下限", name,
            "%s < %.1f pt%s" % (rng, body_floor, tail), "declared")
    elif project_floor and lo < project_floor:
        add(slide_no, layout, "H", "低于投屏下限", name,
            "%s < %.1f pt%s" % (rng, project_floor, tail), "declared")


# ---------------------------------------------------------------- 输出
def print_report(rep):
    sm = rep["summary"]
    print("== aesthetic_check（只读，不写回文件） ==")
    print("文件：%s" % rep["file"])
    print("页数：%d  画布：%.0f×%.0f pt  字体度量：%s"
          % (sm["slides"], sm["canvas_pt"][0], sm["canvas_pt"][1], sm["font_metric"]))
    print("H 级线索：%d  S 级线索：%d  未解析字号 run：%d / %d"
          % (sm["H"], sm["S"], sm["unresolved_runs"], sm["runs"]))
    if sm["min_size_pt"]:
        at = sm["min_size_at"]
        print("最小字号：%.1f pt（P%s · %s）" % (sm["min_size_pt"], at["slide"], at["shape"]))
    if sm["small_ratio"] is not None:
        print("小字比例（< 正文下限）：%.1f%%" % (sm["small_ratio"] * 100))
    if sm.get("note_runs"):
        nm = sm["note_min"]
        print("注释类小字（不判 H）：%d 个 run，最小 %.1f pt（P%s · %s）"
              % (sm["note_runs"], nm[0], nm[1], nm[2]))
    if sm["content_polarity"]:
        print("内容页极性：" + "；".join(
            "%s %d 页" % (k, len(v)) for k, v in sorted(sm["content_polarity"].items())))
    v = sm.get("v240_checks")
    if v:
        print("v2.4.0 新增检查命中：压边线 %d · 宽度余量 %d · 表格行高 %d · "
              "跨页位置 %d · 对比度 %d（对比度未判 %d 处：压图或颜色未解析）"
              % (v["ink_edge"], v["width"], v["row"], v["pos"], v["contrast"],
                 v["contrast_skipped"]))
        if v.get("contrast_allowed"):
            print("已按 --allow-low-contrast 放行 %d 处母版设计色（不计入 H/S）"
                  % v["contrast_allowed"])
    if sm["audit"] != "ok":
        print("备注：%s" % sm["audit"])
    print("")
    by_page = {}
    for f in rep["findings"]:
        by_page.setdefault(f["slide"], []).append(f)
    for no in sorted(by_page):
        head = "整册" if no == 0 else "P%d" % no
        lay = by_page[no][0]["layout"]
        print("[%s · %s]" % (head, lay))
        for f in by_page[no]:
            print("  %s  %-12s %s：%s（%s）"
                  % (f["severity"], f["kind"], f["shape"], f["detail"], f["basis"]))
    print("")
    print("提示：以上是线索不是判据——结构检查通过 ≠ 视觉通过，"
          "仍需真机渲染 + 逐页看 + 用户贴图签收（kernel/render-qa.md）。")


def do_measure(args):
    font_path = find_font(args.font)
    lines = wrap_lines(args.text, args.width_pt, args.size_pt, font_path)
    factor = line_factor(font_path)
    lh = line_height_pt(args.size_pt, args.line_spacing, factor)
    block = lh * len(lines)
    print("文本：%s（%d 字）" % (args.text, len(args.text)))
    print("可用宽度：%.1f pt  字号：%.1f pt  行距：%s  字体：%s"
          % (args.width_pt, args.size_pt, args.line_spacing,
             ("%s（%s）" % (args.font, font_path)) if font_path
             else "%s（未找到字体文件，退化为全角 1.0em / 半角 0.5em 估算）" % args.font))
    print("行数：%d" % len(lines))
    print("字体单倍行高系数：%.4f（line_spacing=1.0 时行高 ≈ %.2f em）" % (factor, factor))
    print("单行高：%.1f pt  块高（不含内边距）：%.1f pt" % (lh, block))
    print("建议框高（内边距 2×%.1f pt）：%.1f pt" % (args.pad_pt, block + 2 * args.pad_pt))
    for n, ln in enumerate(lines, 1):
        print("  %2d | %s" % (n, ln))
    return 0


# ---------------------------------------------------------------- selftest
def _selftest_decks(tmp):
    """现造两份极小样张：一份故意带 5 类问题，一份干净。

    容器卡片画在**版式**上（版式图形会渲染到页面，且不会被 deck_builder.audit()
    判成页面装饰形状）；页面文字用文本框并加 fig| 前缀，run 显式写 a:latin / a:ea，
    这样 audit 的「页面装饰形状 / 字体声明缺失」不会混进自测结论。
    """
    from pptx.dml.color import RGBColor
    from pptx.oxml import parse_xml
    from pptx.util import Pt

    def set_fonts(run):
        rPr = run._r.get_or_add_rPr()
        rPr.append(parse_xml('<a:latin xmlns:a="%s" typeface="Times New Roman"/>' % A))
        rPr.append(parse_xml('<a:ea xmlns:a="%s" typeface="Noto Sans SC"/>' % A))

    def mk(path, bad):
        prs = Presentation()
        prs.slide_width = int(960 * EMU_PT)
        prs.slide_height = int(540 * EMU_PT)
        blank = prs.slide_layouts[6]

        # 版式图形没有 add_shape，直接往 spTree 里追加一段 <p:sp>
        blank.shapes._spTree.append(parse_xml(
            '<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
            ' xmlns:a="%s"><p:nvSpPr><p:cNvPr id="900" name="内容区"/><p:cNvSpPr/>'
            '<p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/>'
            '<a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
            '</a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
            '<a:ln w="9525"><a:solidFill><a:srgbClr val="D7E2EC"/></a:solidFill></a:ln>'
            '</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
            % (A, int(60 * EMU_PT), int(104 * EMU_PT), int(840 * EMU_PT), int(364 * EMU_PT))))

        def text(slide, name, l, t, w, h, s, size=14, color="17202A"):
            tb = slide.shapes.add_textbox(Pt(l), Pt(t), Pt(w), Pt(h))
            tb.name = "fig|" + name
            tf = tb.text_frame
            tf.word_wrap = True
            para = tf.paragraphs[0]
            run = para.add_run()
            run.text = s
            run.font.size = Pt(size)
            run.font.color.rgb = RGBColor.from_string(color)
            set_fonts(run)
            return tb

        # P1：干净页（卡片里的正常文字 + 页码）
        s1 = prs.slides.add_slide(blank)
        text(s1, "正文", 80, 140, 800, 40, "这是一段正常的正文文字", 16)
        text(s1, "页码", 856, 496, 48, 24, "1", 9, "5B6B7B")

        # P2：问题页 / 对照页
        s2 = prs.slides.add_slide(blank)
        if bad:
            # ① 墨迹跨卡片下边线：框 456 起 → 墨迹约 463.6–468.6，卡片下沿 468
            text(s2, "表注", 60, 456, 840, 22, "表注文字压在卡片下边线上", 9)
            # ② 宽度零余量：12 字 × 46pt = 552pt，文本框可用 505.6pt
            text(s2, "封面标题", 60, 40, 520, 60, "一二三四五六七八九十甲乙", 46)
            # ⑤ 对比度：极浅灰字压白卡
            text(s2, "弱文字", 80, 200, 400, 30, "几乎看不见的字", 12, "E6EEF5")
            # ④ 页码位置与 P1 差 300pt
            text(s2, "页码", 556, 496, 48, 24, "2", 9, "5B6B7B")
        else:
            text(s2, "表注", 60, 480, 840, 22, "表注文字在卡片下方", 9)
            text(s2, "封面标题", 60, 20, 520, 60, "短标题", 46)
            text(s2, "正文2", 80, 200, 400, 30, "正常对比度的字", 12, "17202A")
            text(s2, "页码", 856, 496, 48, 24, "2", 9, "5B6B7B")

        # P3：表格行高
        s3 = prs.slides.add_slide(blank)
        rows = 4
        gf = s3.shapes.add_table(rows, 2, Pt(60), Pt(104), Pt(840), Pt(300))
        tbl = gf.table
        for r in range(rows):
            tbl.rows[r].height = Pt(86 if (bad and r > 0) else 30)
            for c in range(2):
                cell = tbl.cell(r, c)
                cell.text = "词"
                for para in cell.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.size = Pt(12)
                        run.font.color.rgb = RGBColor.from_string("17202A")
                        set_fonts(run)
        prs.save(path)
        return path

    bad = mk(os.path.join(tmp, "selftest-bad.pptx"), True)
    good = mk(os.path.join(tmp, "selftest-good.pptx"), False)
    return bad, good


def do_selftest(as_json=False):
    import shutil
    import tempfile
    tmp = tempfile.mkdtemp(prefix="aesthetic-selftest-")
    try:
        bad, good = _selftest_decks(tmp)
        rb = check(bad, DEFAULT_BODY_FLOOR, 0.0, 1)
        rg = check(good, DEFAULT_BODY_FLOOR, 0.0, 1)
        kinds_b = {f["kind"] for f in rb["findings"]}
        kinds_g = {f["kind"] for f in rg["findings"]}
        expect_bad = ["文字压容器边线", "文本宽度零余量", "表格行高过大",
                      "跨页元素位置不一致", "对比度不足"]
        expect_clean = ["文字压容器边线", "文字贴容器边线", "文本宽度零余量",
                        "文本宽度余量不足", "表格行高过大", "表格行高偏大",
                        "跨页元素位置不一致", "对比度不足", "对比度偏低"]
        missing = [k for k in expect_bad if k not in kinds_b]
        false_pos = [k for k in expect_clean if k in kinds_g]
        ok = (not missing) and (not false_pos)
        out = {"ok": ok, "bad_deck": {"H": rb["summary"]["H"], "S": rb["summary"]["S"],
                                      "kinds": sorted(kinds_b)},
               "good_deck": {"H": rg["summary"]["H"], "S": rg["summary"]["S"],
                             "kinds": sorted(kinds_g)},
               "missing_in_bad": missing, "false_positive_in_good": false_pos}
        if as_json:
            print(json.dumps(out, ensure_ascii=False, indent=2))
        else:
            print("== aesthetic_check selftest ==")
            print("问题样张：H=%d S=%d 命中类别：%s"
                  % (rb["summary"]["H"], rb["summary"]["S"], "、".join(sorted(kinds_b))))
            print("干净样张：H=%d S=%d 命中类别：%s"
                  % (rg["summary"]["H"], rg["summary"]["S"], "、".join(sorted(kinds_g)) or "无"))
            print("问题样张缺漏：%s" % (missing or "无"))
            print("干净样张误报：%s" % (false_pos or "无"))
            print("SELFTEST_RESULT:", "PASS" if ok else "FAIL")
        return 0 if ok else 1
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main(argv=None):
    ap = argparse.ArgumentParser(description="只读美学自检 + 文本测量（pptx）")
    sub = ap.add_subparsers(dest="cmd")
    c = sub.add_parser("check", help="只读扫描一份 pptx")
    c.add_argument("pptx")
    c.add_argument("--json", action="store_true")
    c.add_argument("--body-floor-pt", type=float, default=DEFAULT_BODY_FLOOR)
    c.add_argument("--project-floor-pt", type=float, default=0.0)
    c.add_argument("--max-pictures", type=int, default=1)
    c.add_argument("--allow-low-contrast", default="",
                   help="放行的前景色 HEX（逗号分隔，如 FF6A3D）：母版设计色低于 WCAG 时只计数、不计入 H/S")
    m = sub.add_parser("measure", help="估行数与块高（先量再定框）")
    m.add_argument("--text", required=True)
    m.add_argument("--width-pt", type=float, required=True)
    m.add_argument("--size-pt", type=float, required=True)
    m.add_argument("--font", default="Noto Sans SC")
    m.add_argument("--line-spacing", type=float, default=1.5)
    m.add_argument("--pad-pt", type=float, default=12.0)
    st = sub.add_parser("selftest", help="现造两份极小样张，验证 v2.4.0 的 5 类检查")
    st.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)

    if args.cmd == "measure":
        return do_measure(args)
    if args.cmd == "selftest":
        return do_selftest(args.json)
    if args.cmd != "check":
        ap.print_help()
        return 2
    if not os.path.exists(args.pptx):
        print("文件不存在：%s" % args.pptx, file=sys.stderr)
        return 2
    try:
        allow = {x.strip().lstrip("#").upper()
                 for x in (args.allow_low_contrast or "").split(",") if x.strip()}
        rep = check(args.pptx, args.body_floor_pt, args.project_floor_pt, args.max_pictures, allow)
    except Exception as exc:
        print("读取失败：%s" % exc, file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(rep, ensure_ascii=False, indent=2))
    else:
        print_report(rep)
    return 1 if rep["summary"]["H"] else 0


if __name__ == "__main__":
    sys.exit(main())

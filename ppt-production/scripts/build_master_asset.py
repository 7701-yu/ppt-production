# -*- coding: utf-8 -*-
"""生成 0 页母版资产（.pptx）：母版主题 + 带设计的命名版式 + 可编辑占位符 + 预留插入位。

用法：
    python build_master_asset.py <输出目录> [tokens.json] [--palette <气质文件名>]

气质文件（v2.6.7）：assets/masters/palettes/*.json 记录一份母版的配色气质与四组开关
（色值 colors / 标题标记 title_marker.enabled / 页眉带 header_band.enabled /
封面构图名 cover_composition / 标题与数字字族 type_families）。给 --palette 就按该配色
与开关生成母版；优先级 tokens.json > --palette > 脚本内置默认 TOKENS。

产出的 pptx 是「母版资产」——0 页，只有母版与版式。构建脚本再这样消费：

    prs = Presentation("ppt-master-out/master_only.pptx")
    layouts = {l.name: l for l in prs.slide_masters[0].slide_layouts}
    slide = prs.slides.add_slide(layouts["正文｜要点×5"])
    slide.placeholders[10].text_frame.text = "第一条要点"

页面只写文字、只插表格/图片；位置与文字格式在渲染时从版式实时继承。
表格与图片没有原生占位符，坐标必须从这里取，不许在页面脚本里写死：

    from build_master_asset import frames
    box = frames(layouts["正文｜表格"])["内容区"]     # (l, t, w, h) 单位 pt

母版必备件（缺一件即不算母版，见 SKILL.md §7）：
  1) 背景：渐变或整幅底图，不是 Office 默认白底；
  2) 结构图形：页眉色带、分隔线、页脚带、几何点缀等版式级图形；
  3) 美术效果：卡片/底衬至少一处真实投影，重点图形至少一处立体（3D bevel）；
  4) 文本框与文字格式：标题/眉标/正文/页脚/页码各有占位符且带 lstStyle；
  5) 预留插入位：图片占位符（type=pic）与具名内容区（表格/图表落在同一矩形）；
  6) 目录版式：封面、目录、章节页、正文、收尾是标准套件。
"""
import json
import os
import re
import shutil
import sys
import zipfile

from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = 'xmlns:p="%s" xmlns:a="%s"' % (P, A)

TOKENS = {
    "canvas": [960.0, 540.0],
    "font_cn": "Noto Sans SC",
    "font_en": "Times New Roman",
    "c": {
        "navy": "0B3C6E", "blue": "1F6FB2", "teal": "2A9D8F", "amber": "E9A23B",
        "ink": "17202A", "muted": "5B6B7B", "border": "D7E2EC", "card": "F2F6FA",
        "white": "FFFFFF", "d_bg": "071A2B", "d_bg2": "0B3C6E",
        "d_ink": "E6EEF5", "d_sub": "C8D6E5", "d_foot": "8FA6BC", "wm": "D3E2F1",
        # v2.6.0：浅底渐变与封面巨字可选 token（默认仍为标准母版的冷白）
        "bg1": "FFFFFF", "bg2": "F4F8FC", "cover_ghost": "1C4368",
    },
    "s": {
        "cover_title": 36, "cover_sub": 18, "cover_by": 13,
        "title": 26, "eyebrow": 10, "body": 15, "item": 17, "card_head": 20,
        "foot": 9, "pageno": 9, "sec_num": 150, "sec_title": 30, "sec_sub": 14,
        "toc_item": 15, "end_item": 17, "caption": 9,
    },
}

_uid = [100]


def _next_id():
    _uid[0] += 1
    return _uid[0]


def merge(base, over):
    """浅合并 tokens：只覆盖给出的键。"""
    out = json.loads(json.dumps(base))
    for k, v in over.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k].update(v)
        else:
            out[k] = v
    return out


# ---------------------------------------------------------------- 气质文件（palettes）
PALETTE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets", "masters", "palettes")


def palette_path(name):
    """气质文件名（standard / retro-garage）或完整路径。"""
    if os.path.isfile(name):
        return os.path.abspath(name)
    fn = name if name.endswith(".json") else name + ".json"
    p = os.path.join(PALETTE_DIR, fn)
    if not os.path.isfile(p):
        raise FileNotFoundError("palette not found: %s (looked in %s)" % (name, PALETTE_DIR))
    return p


def load_palette(name):
    with open(palette_path(name), "r", encoding="utf-8") as fh:
        return json.load(fh)


def list_palettes():
    """列出随包的气质文件（按文件名排序）。"""
    if not os.path.isdir(PALETTE_DIR):
        return []
    return sorted(fn[:-5] for fn in os.listdir(PALETTE_DIR) if fn.endswith(".json"))


def palette_tokens(pal):
    """气质文件 → tokens：色值 + 四组开关（标题标记 / 页眉带 / 封面构图名 / 标题与数字字族）。"""
    fam = pal.get("type_families", {})
    title_fam = fam.get("title", {})
    num_fam = fam.get("numbers", {})
    poster = bool(pal.get("poster", False))
    return {
        "poster": poster,
        "font_cn": title_fam.get("cn", TOKENS["font_cn"]),
        "font_en": title_fam.get("en", TOKENS["font_en"]),
        "font_num": num_fam.get("en", title_fam.get("en", TOKENS["font_en"])),
        "c": dict(pal.get("colors", {})),
        "title_marker": bool(pal.get("title_marker", {}).get("enabled", True)),
        "header_band": bool(pal.get("header_band", {}).get("enabled", not poster)),
        "cover_composition": pal.get("cover_composition", "封面"),
    }


# ---------------------------------------------------------------- 绘图积木
def _fill_solid(hexcolor, alpha=None):
    if alpha is None:
        return '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % hexcolor
    return ('<a:solidFill><a:srgbClr val="%s"><a:alpha val="%d"/></a:srgbClr></a:solidFill>'
            % (hexcolor, int(alpha * 1000)))


def _fill_grad(c1, c2, ang):
    return ('<a:gradFill rotWithShape="1"><a:gsLst>'
            '<a:gs pos="0"><a:srgbClr val="%s"/></a:gs>'
            '<a:gs pos="100000"><a:srgbClr val="%s"/></a:gs>'
            '</a:gsLst><a:lin ang="%d" scaled="0"/></a:gradFill>' % (c1, c2, int(ang)))


def _fill_grad_alpha(hexcolor, stops, ang):
    """带透明度的渐变（v2.6.2 轮四）：stops = [(pos%, alpha%), ...]，如 [(0,100),(100,0)] 由实到透明。"""
    gs = "".join(
        '<a:gs pos="%d"><a:srgbClr val="%s"><a:alpha val="%d"/></a:srgbClr></a:gs>'
        % (int(pos * 1000), hexcolor, int(alpha * 1000)) for pos, alpha in stops)
    return ('<a:gradFill rotWithShape="1"><a:gsLst>%s</a:gsLst>'
            '<a:lin ang="%d" scaled="0"/></a:gradFill>' % (gs, int(ang)))


def _line(hexcolor=None, w=9525):
    if hexcolor is None:
        return '<a:ln><a:noFill/></a:ln>'
    return ('<a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>'
            % (int(w), hexcolor))


def _effect(shadow=None, bevel=False):
    """shadow=(hexcolor, alpha, blur, dist, dir)；bevel=True 加轻微立体。"""
    parts = []
    if shadow:
        clr, alpha, blur, dist, direction = shadow
        parts.append('<a:outerShdw blurRad="%d" dist="%d" dir="%d" algn="ctr" rotWithShape="0">'
                     '<a:srgbClr val="%s"><a:alpha val="%d"/></a:srgbClr></a:outerShdw>'
                     % (int(blur), int(dist), int(direction), clr, int(alpha * 1000)))
    if bevel:
        return ('<a:effectLst>%s</a:effectLst>'
                '<a:scene3d><a:camera prst="orthographicFront"/>'
                '<a:lightRig rig="threePt" dir="t"/></a:scene3d>'
                '<a:sp3d><a:bevelT w="38100" h="19050" prst="circle"/></a:sp3d>' % "".join(parts))
    return '<a:effectLst>%s</a:effectLst>' % "".join(parts)


def _txbody(text=None, size=12, color="17202A", bold=False, align="l",
            anchor="ctr", cn=None, en=None, ins=0):
    """非占位符图形的文字体：格式直接写在 run 上。"""
    # 字体默认值必须在这里解析，不能写进函数签名：签名在 import 时求值，外部
    # tokens.json 的 font_cn/font_en 就永远覆盖不到（踩过：项目指定了中文字体 +
    # Times New Roman，渲染出来却仍是内置默认 + Arial）。
    cn, en = cn or TOKENS["font_cn"], en or TOKENS["font_en"]
    algn = {"l": "l", "c": "ctr", "r": "r"}[align]
    if not text:
        return ('<p:txBody><a:bodyPr wrap="square" lIns="%d" tIns="%d" rIns="%d" bIns="%d" '
                'anchor="%s"/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody>'
                % (ins, ins, ins, ins, anchor))
    return ('<p:txBody><a:bodyPr wrap="square" lIns="%d" tIns="%d" rIns="%d" bIns="%d" '
            'anchor="%s"/><a:lstStyle/><a:p><a:pPr algn="%s"/>'
            '<a:r><a:rPr lang="zh-CN" sz="%d" b="%d">%s'
            '<a:latin typeface="%s"/><a:ea typeface="%s"/></a:rPr><a:t>%s</a:t></a:r>'
            '<a:endParaRPr lang="zh-CN"/></a:p></p:txBody>'
            % (ins, ins, ins, ins, anchor, algn, int(size * 100), 1 if bold else 0,
               _fill_solid(color), en, cn, text))


def shape(geo="rect", name="shape", l=0, t=0, w=100, h=100, fill=None, grad=None,
          alpha=None, line=None, line_w=9525, shadow=None, bevel=False, adj=None,
          text=None, size=12, color="17202A", bold=False, align="l",
          anchor="ctr", lock=True, cn=None, en=None, gradx=None):
    """返回一段 <p:sp>；调用方负责 append 到 p:spTree。"""
    cn, en = cn or TOKENS["font_cn"], en or TOKENS["font_en"]
    prst = '<a:prstGeom prst="%s"><a:avLst>%s</a:avLst></a:prstGeom>' % (
        geo, '<a:gd name="adj" fmla="val %d"/>' % adj if adj is not None else "")
    fill_xml = gradx if gradx else (_fill_grad(*grad) if grad else (_fill_solid(fill, alpha) if fill else "<a:noFill/>"))
    lockattr = ' noGrp="1" noSelect="1" noMove="1" noResize="1"' if lock else ' noGrp="1"'
    return ('<p:sp %s><p:nvSpPr><p:cNvPr id="%d" name="%s"/>'
            '<p:cNvSpPr><a:spLocks%s/></p:cNvSpPr><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>%s%s%s%s</p:spPr>'
            '%s</p:sp>'
            % (NS, _next_id(), name, lockattr,
               int(l * 12700), int(t * 12700), int(w * 12700), int(h * 12700),
               prst, fill_xml, _line(line, line_w), _effect(shadow, bevel),
               _txbody(text, size, color, bold, align, anchor, cn, en)))


def placeholder(idx, ph_type, name, l, t, w, h, size, color, bold=False, align="l",
                anchor="ctr", spacing=None, space_after=None, cn=None, en=None,
                ins=(0, 0, 0, 0), field=None, bullet=None, bullet_color=None, marL=18.7):
    """版式占位符：位置写在版式侧，文字格式写进 lstStyle（幻灯片继承这一层）。

    field="slidenum" 时塞入页码域，页码由 PowerPoint 自动按页更新。
    bullet 给字符时写成文字级项目符号（a:buChar）。**列表符号必须是文字格式，不能是
    版式图形**：图形是无条件绘制的，页面只填 3 条时第 4 个圆点照样画出来，变成孤点。
    """
    cn, en = cn or TOKENS["font_cn"], en or TOKENS["font_en"]
    defrpr = '<a:defRPr sz="%d" b="%d">%s<a:latin typeface="%s"/><a:ea typeface="%s"/></a:defRPr>' % (
        int(size * 100), 1 if bold else 0, _fill_solid(color), en, cn)
    lvl_children = ""
    if spacing:
        lvl_children += '<a:lnSpc><a:spcPct val="%d"/></a:lnSpc>' % int(spacing * 100000)
    if space_after is not None:
        lvl_children += '<a:spcAft><a:spcPts val="%d"/></a:spcAft>' % int(space_after * 100)
    if bullet:
        lvl_children += ('<a:buClr><a:srgbClr val="%s"/></a:buClr>'
                         '<a:buSzPct val="80000"/><a:buFont typeface="%s"/>'
                         '<a:buChar char="%s"/>' % (bullet_color or color, en, bullet))
        mar_attr = ' marL="%d" indent="%d"' % (int(marL * 12700), -int(marL * 12700))
    else:
        mar_attr = ""
    lvl = '<a:lvl1pPr algn="%s"%s>%s%s</a:lvl1pPr>' % (
        {"l": "l", "c": "ctr", "r": "r"}[align], mar_attr, lvl_children, defrpr)
    if field:
        body = ('<a:p><a:pPr algn="%s"/>'
                '<a:fld id="{5F1A2B90-0000-4000-8000-%012d}" type="slidenum">'
                '<a:rPr lang="en-US" sz="%d" b="0">%s<a:latin typeface="%s"/><a:ea typeface="%s"/></a:rPr>'
                '<a:t>1</a:t></a:fld><a:endParaRPr lang="zh-CN"/></a:p>'
                % ({"l": "l", "c": "ctr", "r": "r"}[align], idx, int(size * 100),
                   _fill_solid(color), en, cn))
    else:
        body = '<a:p><a:endParaRPr lang="zh-CN" sz="%d"/></a:p>' % int(size * 100)
    return ('<p:sp %s><p:nvSpPr><p:cNvPr id="%d" name="%s"/>'
            '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            '<p:nvPr><p:ph type="%s" idx="%d"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            '<p:txBody><a:bodyPr wrap="square" lIns="%d" tIns="%d" rIns="%d" bIns="%d" anchor="%s"/>'
            '<a:lstStyle>%s</a:lstStyle>%s</p:txBody></p:sp>'
            % (NS, _next_id(), name, ph_type, idx,
               int(l * 12700), int(t * 12700), int(w * 12700), int(h * 12700),
               int(ins[0] * 12700), int(ins[1] * 12700), int(ins[2] * 12700), int(ins[3] * 12700),
               anchor, lvl, body))


def set_bg(layout, grad=None, solid=None):
    cSld = layout._element.find(qn("p:cSld"))
    for old in cSld.findall(qn("p:bg")):
        cSld.remove(old)
    inner = _fill_grad(*grad) if grad else _fill_solid(solid)
    bg = parse_xml('<p:bg %s><p:bgPr>%s<a:effectLst/></p:bgPr></p:bg>' % (NS, inner))
    cSld.insert(0, bg)


def add_layout_picture(layout, image_path, l, t, w, h, name="版式底图"):
    """版式级图片（v2.6.2 轮四）：照片直接画在版式里，遮罩/红条/文字再叠上去。

    不走图片占位符：页面插入的占位符图片会盖住版式里的遮罩与红条（已实测）；
    版式级图片与遮罩同层，按 spTree 顺序叠放（图在底、遮罩/红条在上）。
    """
    part = layout.part
    image_part, rId = part.get_or_add_image_part(image_path)
    ns_r = ('xmlns:p="%s" xmlns:a="%s" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' % (P, A))
    xml = ('<p:pic %s><p:nvPicPr><p:cNvPr id="%d" name="%s"/>'
           '<p:cNvPicPr><a:picLocks noGrp="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
           '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
           '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
           '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
           % (ns_r, _next_id(), name, rId,
              int(l * 12700), int(t * 12700), int(w * 12700), int(h * 12700)))
    layout.shapes._spTree.append(parse_xml(xml))


def put(layout, *xmls):
    tree = layout.shapes._spTree
    for x in xmls:
        if x:
            tree.append(parse_xml(x))


def clear_layout(layout):
    cSld = layout._element.find(qn("p:cSld"))
    for old in cSld.findall(qn("p:bg")):
        cSld.remove(old)
    for sp in list(layout.shapes):
        sp._element.getparent().remove(sp._element)


def frames(layout):
    """版式里具名图形的矩形（pt），供表格/图片等不可继承元素落位。"""
    out = {}
    for sp in layout.shapes:
        try:
            off, ext = sp._element.spPr.find(qn("a:xfrm")).find(qn("a:off")), None
            ext = sp._element.spPr.find(qn("a:xfrm")).find(qn("a:ext"))
            out[sp.name] = (off.get("x") / 12700.0, off.get("y") / 12700.0,
                            ext.get("cx") / 12700.0, ext.get("cy") / 12700.0)
        except Exception:
            continue
    return out


# ---------------------------------------------------------------- 版式
def _band(layout, T):
    """轻标题区：小色标 + 细线 + 短强调线（正文类与目录版式共用）。

    2026-12-26 用户定：正文页标题区的大色块很占地方，改成留白 + 细线 + 小色标。
    现役两份母版（standard-master / charcoal-orange-master）已按同一口径改过。
    v2.6.7：两组开关由气质文件给——title_marker（标题标记 有/无）、header_band（页眉带 有/无）。
    """
    C = T["c"]
    marker = T.get("title_marker", True)
    band = T.get("header_band", not T.get("poster"))
    if T.get("poster"):
        # v2.6.1 海报方向：只留红竖条做标识；黄铜细线做「标题基线」，与竖条不同高；删整宽细线
        # v2.6.5：标题不双标记——删掉「标题基线」细线（竖条已足够定位），页眉只留竖条一个标记
        if marker:
            put(layout,
                shape("rect", "标题色标", 60, 44, 5, 40, fill=C["amber"]))
        return
    parts = []
    if marker:
        parts.append(shape("rect", "标题色标", 60, 44, 5, 40, fill=C["amber"]))
    if band:
        parts.append(shape("rect", "页眉分隔线", 60, 92, 840, 1, fill=C["border"]))
    # 短强调线是标题区的第二标记，不随 header_band 开关走（midcentury 无左侧色标也保留它）
    parts.append(shape("rect", "标题强调线", 60, 92, 96, 2, fill=C["teal"]))
    put(layout, *parts)


def _footer(layout, T, dark=False):
    C = T["c"]
    s = T["s"]
    if dark:
        put(layout, shape("rect", "页脚基线", 0, 486, 960, 0.75, fill=C["d_bg2"]))
        foot_color, num_color = C["d_foot"], C["d_foot"]
    else:
        put(layout,
            shape("rect", "页脚带", 0, 486, 960, 54, fill=C["card"]),
            shape("rect", "页脚基线", 0, 486, 960, 0.75, fill=C["border"]))
        foot_color, num_color = C["muted"], C["muted"]
    put(layout,
        placeholder(30, "body", "页脚", 60, 496, 720, 24, s["foot"], foot_color),
        placeholder(31, "sldNum", "页码", 856, 496, 48, 24, s["pageno"], num_color,
                    align="r", field="slidenum"))


def layout_cover(layout, T):
    C, s = T["c"], T["s"]
    cn, en = T["font_cn"], T["font_en"]
    set_bg(layout, grad=("061826", C["d_bg2"], 2700000))
    # 图片位 600..960 占满右栏。版式里的非占位符图形永远画在页面形状之下，所以任何
    # 压在图片位上的装饰件（遮罩/光斑/强调条）都会被页面插入的图盖住 —— 装饰件只能
    # 放在图片位之外，字符叠加只好交给「深色照片 + 白字」本身。
    put(layout,
        shape("ellipse", "光斑-大", 300, -170, 420, 420, fill=C["white"], alpha=5),
        shape("ellipse", "光斑-小", 180, 320, 320, 320, fill=C["blue"], alpha=8),
        shape("rect", "封面分栏线", 596, 0, 4, 540, grad=(C["amber"], C["teal"], 5400000)),
        shape("roundRect", "强调条", 60, 168, 64, 8, fill=C["amber"], bevel=True, adj=30000),
        placeholder(20, "pic", "封面底图", 600, 0, 360, 540, 12, C["white"]),
        # v2.4.0：标题框 500 → 520pt（60..580，仍在分栏线 x=596 左侧），字号 40 → 36pt。
        # 13 个全角字 × 36pt = 468pt，468/520 = 90.0%，留 10% 余量；
        # 40pt 时 13 字正好 520/520 = 100% 零余量（aesthetic_check 判 H）。
        placeholder(0, "title", "封面标题", 60, 196, 520, 136, s["cover_title"], C["white"], bold=True),
        placeholder(1, "subTitle", "封面副题", 60, 336, 520, 64, s["cover_sub"], C["d_sub"]),
        placeholder(2, "body", "封面讲者", 60, 424, 520, 26, s["cover_by"], C["d_foot"]))
    return {"封面底图": None}


def layout_toc(layout, T):
    C, s = T["c"], T["s"]
    set_bg(layout, grad=(C.get("bg1", "FFFFFF"), C.get("bg2", "F4F8FC"), 5400000))
    _band(layout, T)
    put(layout,
        placeholder(1, "body", "眉标", 76, 30, 420, 18, s["eyebrow"], C["muted"]),
        placeholder(0, "title", "标题", 76, 46, 760, 40, s["title"], C["navy"], bold=True))
    for i in range(6):
        y = 128 + i * 58
        put(layout,
            shape("rect", "目录行线%d" % (i + 1), 60, y + 46, 840, 0.75, fill=C["border"]),
            placeholder(10 + i, "body", "目录号%d" % (i + 1), 60, y, 48, 46, 26, C["teal"], bold=True),
            placeholder(20 + i, "body", "目录文字%d" % (i + 1), 112, y, 700, 46, s["toc_item"], C["ink"]),
            placeholder(40 + i, "body", "目标页码%d" % (i + 1), 820, y, 80, 46, 16, C["muted"], align="r"))
    _footer(layout, T)


def layout_section(layout, T):
    C, s = T["c"], T["s"]
    set_bg(layout, grad=(C.get("bg1", "FFFFFF"), C.get("bg2", "F4F8FC"), 2700000))
    put(layout,
        shape("ellipse", "章节圆-上", 620, -170, 540, 540, fill=C.get("bg2", "F4F8FC")),
        shape("ellipse", "章节圆-下", 430, 330, 600, 600, fill=C.get("border", "D7E2EC")),
        shape("rect", "章节强调条", 60, 150, 120, 2, fill=C["blue"]),
        placeholder(0, "body", "章节水印", 520, 236, 380, 250, s["sec_num"], C["wm"],
                    bold=True, align="r", anchor="b"),
        placeholder(1, "title", "章节标题", 60, 190, 700, 62, s["sec_title"], C["navy"], bold=True),
        placeholder(2, "body", "章节副标", 60, 262, 620, 40, s["sec_sub"], C["muted"]))
    _footer(layout, T)


def _content_head(layout, T, well=False, card_h=364):
    """正文类版式的公共头：轻标题区 + 页脚带；well=True 时加「内容区」卡片。

    card_h 可调：表格版式要给表注留出「墨迹距卡片下沿 ≥6pt、距页脚带 ≥4pt」的位置，
    卡片高度由调用方按表注几何反推（见 layout_table）。
    """
    C, s = T["c"], T["s"]
    set_bg(layout, grad=(C.get("bg1", "FFFFFF"), C.get("bg2", "F4F8FC"), 5400000))
    _band(layout, T)
    put(layout,
        placeholder(1, "body", "眉标", 76, 30, 420, 18, s["eyebrow"], C["muted"]),
        placeholder(0, "title", "标题", 76, 46, 800, 40, s["title"], C["navy"], bold=True))
    if well:
        put(layout, shape("roundRect", "内容区", 60, 104, 840, card_h, fill=C["white"],
                          line=C["border"], shadow=(C["navy"], 10, 76200, 19050, 5400000), adj=2600))
    _footer(layout, T)


def layout_bullets(layout, T):
    C, s = T["c"], T["s"]
    _content_head(layout, T)
    for i in range(5):
        y = 104 + i * 72
        put(layout,
            shape("roundRect", "要点卡%d" % (i + 1), 60, y, 840, 66, fill=C["white"],
                  line=C["border"], shadow=(C["navy"], 9, 63500, 15240, 5400000), adj=8000),
            shape("rect", "要点序号底%d" % (i + 1), 76, y + 17, 40, 32, fill=C["card"],
                  line=C["border"]),
            shape("rect", "要点序号%d" % (i + 1), 76, y + 17, 40, 32, text="%02d" % (i + 1),
                  size=14, color=C["blue"], bold=True, align="c"),
            placeholder(10 + i, "body", "要点%d" % (i + 1), 132, y, 736, 66, s["item"], C["ink"]))


def _col(layout, T, l, top_idx):
    C, s = T["c"], T["s"]
    if T.get("poster"):
        # v2.6.1 海报：无圆角卡 / 无投影；0.75pt 墨线做栏标题线与行分隔；行距 66 → 46
        put(layout,
            placeholder(top_idx, "body", "栏标题%s" % l, l, 116, 392, 32, s["card_head"], C["navy"], bold=True),
            shape("rect", "栏标题线%s" % l, l, 156, 392, 0.75, fill=C["ink"]))
        for i in range(4):
            put(layout,
                placeholder(top_idx + 2 + i, "body", "栏条目%d-%s" % (i + 1, l),
                            l + 2, 168 + i * 46, 384, 40, s["item"], C["ink"],
                            bullet="\u2022", bullet_color=C["teal"], marL=15))
        return
    put(layout,
        shape("roundRect", "栏卡%s" % l, l, 104, 405, 370, fill=C["white"],
              line=C["border"], shadow=(C["navy"], 10, 76200, 19050, 5400000), adj=4500))
    put(layout,
        placeholder(top_idx, "body", "栏标题%s" % l, l + 26, 124, 353, 34, s["card_head"],
                    C["navy"], bold=True),
        shape("rect", "栏标题线%s" % l, l + 26, 164, 353, 0.75, fill=C["border"]))
    for i in range(4):
        y = 182 + i * 66
        put(layout,
            placeholder(top_idx + 2 + i, "body", "栏条目%d-%s" % (i + 1, l),
                        l + 30, y, 340, 58, s["item"], C["ink"],
                        bullet="\u2022", bullet_color=C["teal"], marL=15))


def layout_two(layout, T):
    C = T["c"]
    _content_head(layout, T)
    if T.get("poster"):
        put(layout, shape("rect", "栏间竖线", 477, 120, 0.75, 330, fill=C["ink"]))
    _col(layout, T, 60, 10)
    _col(layout, T, 495, 20)


def layout_table(layout, T):
    """表格版式：内容区卡片 + 表注。

    v2.4.0 修（2026-12-27 跨 Agent 复盘 §8.1-6①）：表注由「10pt 高 / 8pt 字」改成
    「15pt 高 / 9pt 字」，并按墨迹反推卡片高度，保证
      * 表注框不与内容区卡片重叠；
      * 9pt 字的墨迹（基线上 0.88em、下 0.12em）距卡片下沿 ≥6pt；
      * 墨迹底距页脚带顶边 ≥4pt。
    9pt + anchor=t + tIns=0 时：墨迹顶 = 框顶 + 2.5pt，墨迹底 = 框顶 + 11.5pt。
    """
    C, s = T["c"], T["s"]
    card_top, card_h = 104, 352            # 卡片下沿 456（原来 468，放不下合规表注）
    note_size = 9
    card_bottom = card_top + card_h        # 456
    note_top = card_bottom + 4             # 460 → 墨迹顶 462.5，距卡片 6.5pt
    if T.get("poster"):
        # v2.6.1 海报：拆圆角白卡片与投影；留透明「内容区」框供 table() 取位
        _content_head(layout, T, well=False)
        put(layout,
            shape("rect", "内容区", 60, 104, 840, card_h, line=None),
            placeholder(10, "body", "表注", 60, note_top, 840, 15, note_size, C["muted"], anchor="t"))
        return
    _content_head(layout, T, well=True, card_h=card_h)
    put(layout, placeholder(10, "body", "表注", 60, note_top, 840, 15, note_size,
                            C["muted"], anchor="t"))


def layout_fig(layout, T):
    C, s = T["c"], T["s"]
    _content_head(layout, T, well=True)
    put(layout,
        placeholder(10, "pic", "图示位", 76, 118, 808, 314, 12, C["white"]),
        placeholder(11, "body", "图注", 76, 436, 808, 20, s["caption"], C["muted"], anchor="t"))


def layout_end(layout, T):
    """收尾版式。

    v2.4.0 修（复盘 §8.1-6③）：页码 / 页脚与正文页对齐（x=856 / y=496），
    为此把收尾图与分栏线裁到页脚带以上（0..486），并在底部补一条深色页脚带——
    否则对齐后的页码会压在页面插入的图片上（版式图形永远画在页面形状之下，
    挡不住图）。配色身份不变：仍是深色渐变 + 同一条分栏线 + 强调条。
    """
    C, s = T["c"], T["s"]
    set_bg(layout, grad=(C["d_bg"], C["d_bg2"], 2700000))
    put(layout,
        shape("rect", "页脚带", 0, 486, 960, 54, fill=C["d_bg"]),
        shape("rect", "页脚基线", 0, 486, 960, 0.75, fill=C["d_bg2"]),
        placeholder(10, "pic", "收尾图", 640, 0, 320, 486, 12, C["white"]),

        # 与封面同一条分栏线（镜像配色）：封面与收尾是同一对页，结构件要能对上
        shape("rect", "收尾分栏线", 636, 0, 4, 486, grad=(C["amber"], C["teal"], 5400000)),
        shape("roundRect", "收尾强调条", 60, 132, 52, 7, fill=C["amber"], bevel=True, adj=30000),
        placeholder(0, "title", "标题", 60, 158, 540, 56, 28, C["white"], bold=True),
        placeholder(1, "body", "正文", 60, 236, 520, 230, s["end_item"], C["d_ink"],
                    spacing=1.3, space_after=12),
        placeholder(2, "body", "页脚", 60, 496, 720, 24, s["foot"], C["d_foot"]))
    # 页码与正文页同位（856 / 496）：跨页元素位置一致，闸门 ④ 不会误报
    put(layout, placeholder(31, "sldNum", "页码", 856, 496, 48, 24, s["pageno"], C["d_foot"],
                            align="r", field="slidenum"))


def layout_anchor(layout, T):
    """正文变体（v2.6.0）：锚点大数字页。左列巨型数字 + 说明，右列 3 条支撑要点。"""
    C, s = T["c"], T["s"]
    _content_head(layout, T)
    if T.get("poster"):
        # v2.6.1：右侧 1 拖 2 层级——第一条 20pt 加粗，后两条 14pt 辅助小字；墨线分隔代替浅边线
        put(layout,
            shape("rect", "竖分隔线", 400, 124, 0.75, 328, fill=C["ink"]),
            placeholder(10, "body", "锚点数字", 60, 124, 320, 140, 88, C["blue"], bold=True, anchor="b"),
            placeholder(11, "body", "数字说明", 60, 272, 320, 90, 16, C["muted"], spacing=1.25, anchor="t"),
            shape("rect", "要点线1", 432, 124, 468, 0.75, fill=C["ink"]),
            placeholder(12, "body", "要点1", 432, 136, 468, 72, 20, C["ink"], bold=True, spacing=1.2, anchor="t"),
            shape("rect", "要点线2", 432, 258, 468, 0.5, fill=C["border"]),
            placeholder(13, "body", "要点2", 432, 268, 468, 40, 14, C["muted"], spacing=1.2, anchor="t"),
            shape("rect", "要点线3", 432, 392, 468, 0.5, fill=C["border"]),
            placeholder(14, "body", "要点3", 432, 402, 468, 40, 14, C["muted"], spacing=1.2, anchor="t"))
        return
    put(layout,
        shape("rect", "竖分隔线", 400, 124, 0.75, 300, fill=C["border"]),
        placeholder(10, "body", "锚点数字", 60, 128, 320, 136, 88, C["blue"], bold=True, anchor="b"),
        placeholder(11, "body", "数字说明", 60, 274, 320, 90, 16, C["muted"], spacing=1.25, anchor="t"))
    for i in range(3):
        y = 128 + i * 100
        put(layout,
            shape("rect", "要点线%d" % (i + 1), 432, y, 468, 0.75, fill=C["border"]),
            placeholder(12 + i, "body", "要点%d" % (i + 1), 432, y + 14, 468, 80, 17, C["ink"],
                        anchor="t", spacing=1.25))


def layout_dense(layout, T):
    """正文变体（v2.6.0）：密排页。双列 × 3 条，小字号细线列表，无卡片。"""
    C, s = T["c"], T["s"]
    _content_head(layout, T)
    if T.get("poster"):
        # v2.6.1：行距收紧（112 → 88），底线改 0.75pt 墨线
        # v2.6.2 返工：删每列末条悬空尾线（row 2，y=366）——行线只作行间分隔
        # v2.6.5：密排要真密——行距 88 → 68（紧凑档 64–72 取 68），块在内容区垂直居中（行起 200）
        for i in range(6):
            col, row = i % 2, i // 2
            x = 60 + col * 432
            y = 200 + row * 68
            if row < 2:
                put(layout, shape("rect", "密排行线%d" % (i + 1), x, y + 56, 400, 0.75, fill=C["ink"]))
            put(layout,
                shape("rect", "密排号底%d" % (i + 1), x, y, 30, 20, fill=C["card"]),
                shape("rect", "密排序号%d" % (i + 1), x, y, 30, 20, text="%02d" % (i + 1), size=10,
                      color=C["blue"], bold=True, align="c"),
                placeholder(10 + i, "body", "密排%d" % (i + 1), x + 40, y - 4, 360, 54, 15, C["ink"],
                            spacing=1.25, anchor="t"))
        return
    for i in range(6):
        col, row = i % 2, i // 2
        x = 60 + col * 432
        y = 118 + row * 112
        put(layout,
            shape("rect", "密排行线%d" % (i + 1), x, y + 92, 400, 0.75, fill=C["border"]),
            shape("rect", "密排号底%d" % (i + 1), x, y, 30, 22, fill=C["card"]),
            shape("rect", "密排序号%d" % (i + 1), x, y, 30, 22, text="%02d" % (i + 1), size=10,
                  color=C["blue"], bold=True, align="c"),
            placeholder(10 + i, "body", "密排%d" % (i + 1), x + 40, y - 2, 360, 84, 15, C["ink"],
                        spacing=1.3, anchor="t"))


def layout_air(layout, T):
    """正文变体（v2.6.0）：留白页（一句话页）。主句 + 一句支撑，无卡片。"""
    C, s = T["c"], T["s"]
    _content_head(layout, T)
    if T.get("poster"):
        # v2.6.1：主句 32pt 墨黑，支撑句 15pt 灰、行距放宽
        put(layout,
            placeholder(10, "body", "主句", 60, 206, 840, 100, 32, C["ink"], bold=True, spacing=1.3, anchor="t"),
            placeholder(11, "body", "支撑句", 60, 310, 780, 80, 15, C["muted"], spacing=1.45, anchor="t"))
        return
    put(layout,
        placeholder(10, "body", "主句", 60, 190, 840, 140, 30, C["navy"], bold=True, spacing=1.3, anchor="t"),
        placeholder(11, "body", "支撑句", 60, 350, 780, 70, 16, C["muted"], spacing=1.3, anchor="t"))


def layout_two_anchor(layout, T):
    """正文变体（v2.6.1）：双栏锚点页。左右各一个 ≥40pt 锚点数字 + 说明 + 3 条要点，硬直角、墨线分栏。"""
    C, s = T["c"], T["s"]
    _content_head(layout, T)
    put(layout, shape("rect", "栏间竖线", 477, 144, 0.75, 308, fill=C["ink"]))
    for l, top_idx in ((60, 10), (495, 20)):
        put(layout,
            placeholder(top_idx, "body", "栏锚点数字", l, 136, 392, 92, 52, C["blue"], bold=True, anchor="b"),
            placeholder(top_idx + 1, "body", "栏锚点说明", l, 234, 392, 28, 14, C["muted"]),
            shape("rect", "栏锚点线", l, 266, 392, 0.75, fill=C["ink"]))
        for i in range(3):
            put(layout, placeholder(top_idx + 2 + i, "body", "栏要点%d" % (i + 1), l + 2, 278 + i * 48, 390, 42,
                                    16, C["ink"], bullet="\u2022", bullet_color=C["teal"], marL=15))


def layout_cover_redbars(layout, T):
    """封面概念 1「四缸条」（v2.6.2 轮四）：满版赛车红纯色 + 暖纸大字 + 右下四根竖条。

    四条竖条 = 四缸，是 P5「四出排气」的图形回声，也是封面唯一图形；无渐变、无网格。
    """
    C = T["c"]
    red, paper = C["blue"], C["bg1"]
    # 纯色红用「双停同色」的 gradFill：视觉仍是纯色，母版体检要求每个版式至少 1 处渐变填充
    set_bg(layout, grad=(red, red, 0))
    # 定稿（轮四）：竖条加宽到 40pt、间距 16pt（仍止于 900pt=1200px）——四条更像气缸
    for i in range(4):
        put(layout, shape("rect", "四缸条%d" % (i + 1), 692 + i * 56, 210, 40, 270, fill=paper))
    put(layout,
        placeholder(4, "body", "封面眉标", 60, 64, 300, 38, 28, paper),
        placeholder(0, "title", "封面标题", 60, 100, 680, 320, 128, paper, bold=True,
                    spacing=0.92, anchor="t"),
        placeholder(3, "body", "封面年份", 620, 95, 280, 130, 96, paper, bold=True,
                    align="r", anchor="b"),
        placeholder(1, "subTitle", "封面副题", 60, 424, 540, 34, 20, paper),
        placeholder(2, "body", "封面讲者", 60, 486, 480, 22, 13, paper))


def layout_cover_hero(layout, T):
    """封面概念 2「全幅定妆照」（v2.6.2 轮四）：整页发动机特写 + 左侧深棕遮罩 + 暖纸字 + 红条。

    版式底图 = 整幅照片（T["hero_image"]，缺失时退回深棕底）；遮罩一条 rect（0..600）：
    0–53% 实色、到 100% 渐隐透明。照片走「版式级图片」而非图片占位符（占位符的图会
    盖住版式图形）；遮罩只做一条，文字整段都落在它里面对比度才判得对。
    """
    C = T["c"]
    paper, dark, red = C["bg1"], C["d_bg"], C["amber"]
    hero = T.get("hero_image")
    set_bg(layout, solid=C["d_bg"])
    if hero and os.path.exists(hero):
        add_layout_picture(layout, hero, 0, 0, 960, 540)
    put(layout,
        shape("rect", "遮罩", 0, 0, 600, 540,
              gradx=_fill_grad_alpha(dark, [(0, 100), (53, 100), (100, 0)], 0)),
        shape("rect", "红条", 60, 330, 54, 7.5, fill=red),
        placeholder(0, "title", "封面标题", 60, 352, 740, 80, 56, paper, bold=True, anchor="t"),
        placeholder(1, "body", "封面副题", 60, 200, 420, 30, 16, paper),
        placeholder(3, "body", "封面年份", 60, 72, 360, 120, 88, paper, bold=True, anchor="t"))


# 封面构图名 → 生成函数（气质文件的 cover_composition 开关按名取用）
COVER_FNS = {
    "封面": layout_cover,
    "封面｜四缸条": layout_cover_redbars,
    "封面｜定妆照": layout_cover_hero,
}

LAYOUTS = [
    ("封面", layout_cover),
    ("目录", layout_toc),
    ("章节页", layout_section),
    ("正文｜要点×5", layout_bullets),
    ("正文｜双栏×4", layout_two),
    ("正文｜双栏锚点", layout_two_anchor),
    ("正文｜表格", layout_table),
    ("正文｜图示", layout_fig),
    ("收尾", layout_end),
    # 封面｜全幅标题（layout_cover_full）于 v2.6.3 从现役版式移除：被判「普通」，不再作示例；历史版本见母版库 _history v10
    ("正文｜锚点大数字", layout_anchor),
    ("正文｜密排×6", layout_dense),
    ("正文｜留白", layout_air),
    ("封面｜四缸条", layout_cover_redbars),
    ("封面｜定妆照", layout_cover_hero),
]


def _ensure_layouts(prs, n):
    """python-pptx 默认模板只有 11 个版式；v2.6.0 的变体版式超出时克隆最后一个版式补足到 n 个。

    克隆只发生在建母版时（母版资产），不涉及页面；新版的 sldLayoutId 追加进母版引用表。
    """
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.opc.packuri import PackURI
    from pptx.parts.slide import SlideLayoutPart
    master = prs.slide_masters[0]
    src = list(master.slide_layouts)[-1]
    used = set(p.partname for p in prs.part.package.iter_parts())
    num = 12
    while len(list(master.slide_layouts)) < n:
        while PackURI("/ppt/slideLayouts/slideLayout%d.xml" % num) in used:
            num += 1
        part = SlideLayoutPart(PackURI("/ppt/slideLayouts/slideLayout%d.xml" % num),
                               src.part.content_type, prs.part.package, parse_xml(src.part.blob))
        part.relate_to(master.part, RT.SLIDE_MASTER)
        rid = master.part.relate_to(part, RT.SLIDE_LAYOUT)
        lst = master._element.find(qn("p:sldLayoutIdLst"))
        newid = max(int(e.get("id")) for e in lst) + 1
        lst.append(parse_xml(
            '<p:sldLayoutId xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'id="%d" r:id="%s"/>' % (newid, rid)))
        num += 1


def patch_theme(path, cn, en):
    """把主题的东亚/西文字体改成本项目的字体，用户在 PowerPoint 里新加的字也跟手。"""
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/theme/theme"):
                x = data.decode("utf-8")
                x = re.sub(r'(<a:majorFont>\s*)<a:latin typeface="[^"]*"/>\s*(<a:ea typeface="[^"]*"/>)?',
                           lambda m: m.group(1) + '<a:latin typeface="%s"/><a:ea typeface="%s"/>' % (en, cn), x)
                x = re.sub(r'(<a:minorFont>\s*)<a:latin typeface="[^"]*"/>\s*(<a:ea typeface="[^"]*"/>)?',
                           lambda m: m.group(1) + '<a:latin typeface="%s"/><a:ea typeface="%s"/>' % (en, cn), x)
                data = x.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)


def build(out_path, tokens=None, palette=None):
    T = merge(TOKENS, {})
    if palette:
        pal = palette if isinstance(palette, dict) else load_palette(palette)
        T = merge(T, palette_tokens(pal))
    if tokens:
        T = merge(T, tokens)
    # 把项目 token 回写进模块级 TOKENS：_txbody/shape/placeholder 的字体默认值
    # 要在绘图时从这里解析，才能吃到外部 tokens.json 的 font_cn/font_en。
    TOKENS.update(T)
    C, s = T["c"], T["s"]
    cn, en = T["font_cn"], T["font_en"]
    W, H = T["canvas"]

    prs = Presentation()
    prs.slide_width = int(W * 12700)
    prs.slide_height = int(H * 12700)
    master = prs.slide_masters[0]

    # 母版本体也要有背景。用户打开「母版视图」第一眼看到的是母版这一页本身：
    # 默认白底 + 5 个默认占位符，就是「母版是空白」的观感来源——设计件都做在
    # 版式里，母版本体也不该是一张白纸。这里给浅色渐变基调；8 个版式各有自己的
    # 背景会覆盖它，所以页面渲染不受影响，只有母版视图和未使用的备用版式看得到。
    set_bg(master, grad=("FFFFFF", "EAF1F8", 5400000))

    # 母版主题的默认字号：标题 28 / 正文 16，颜色随项目
    styles = master._element.find(qn("p:txStyles"))
    if styles is None:
        styles = parse_xml('<p:txStyles %s/>' % NS)
        master._element.append(styles)
    for tag, size, color in (("p:titleStyle", 28, C["navy"]), ("p:bodyStyle", 16, C["ink"])):
        node = styles.find(qn(tag))
        if node is None:
            node = parse_xml('<%s %s/>' % (tag, NS))
            styles.append(node)
        for old in node.findall(qn("a:lvl1pPr")):
            node.remove(old)
        node.append(parse_xml(
            '<a:lvl1pPr %s><a:defRPr sz="%d" b="0">%s<a:latin typeface="%s"/>'
            '<a:ea typeface="%s"/></a:defRPr></a:lvl1pPr>'
            % ('xmlns:a="%s"' % A, int(size * 100), _fill_solid(color), en, cn)))

    _ensure_layouts(prs, len(LAYOUTS))
    layouts = list(master.slide_layouts)
    for i, layout in enumerate(layouts):
        clear_layout(layout)
        if i < len(LAYOUTS):
            name, fn = LAYOUTS[i]
            if name == "封面":
                # 气质文件的「封面构图名」只作用于「封面」槽位；未知名退回默认封面
                fn = COVER_FNS.get(T.get("cover_composition", "封面"), fn)
            layout.name = name
            fn(layout, T)
        else:
            layout.name = "（备用）%d" % (i - len(LAYOUTS) + 1)
            set_bg(layout, solid=C["white"])

    prs.save(out_path)
    patch_theme(out_path, cn, en)
    return out_path


if __name__ == "__main__":
    args = list(sys.argv[1:])
    palette = None
    if "--palette" in args:
        i = args.index("--palette")
        palette = args[i + 1] if i + 1 < len(args) else None
        del args[i:i + 2]
    if "--list-palettes" in args:
        print("palettes:", ", ".join(list_palettes()))
        sys.exit(0)
    out_dir = os.path.abspath(args[0]) if len(args) > 0 else os.path.join(os.getcwd(), "ppt-master-out")
    os.makedirs(out_dir, exist_ok=True)
    tok = None
    if len(args) > 1 and os.path.exists(args[1]):
        with open(args[1], "r", encoding="utf-8") as fh:
            tok = json.load(fh)
    p = build(os.path.join(out_dir, "master_only.pptx"), tok, palette=palette)
    print("master:", p)
    if palette:
        print("palette:", palette)

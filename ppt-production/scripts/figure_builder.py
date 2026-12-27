# -*- coding: utf-8 -*-
"""原生示意图：形状 + 文本框，文字在 PowerPoint 里直接改。

为什么必须有这个模块（一句话）：PIL 画一张 PNG 插进去，图里的字就变成像素，
用户在 PowerPoint 里点不动、改不了。用户 2026-12-09 明确要求「圈起来的位置
文字都是不能编辑的」→ 内容性图形必须是原生矢量，不能烧字。

分工（不要混）：
  * 装饰件（页眉带、光斑、遮罩、强调条）→ 放母版版式，页面不画；
  * 内容性图形（示意图/流程/阶梯/漏斗）→ 用本模块画在页面上，文字可编辑。

用法：

    from deck_builder import Deck
    from figure_builder import funnel

    d = Deck("deck/ppt-master-out/master_only.pptx")
    s = d.slide("正文｜图示")
    rect = d.frame(s, "图示位")          # (l, t, w, h) 单位 pt，从版式取，不写死
    funnel(s, rect)                     # 画原生图形，文字随形状可编辑

坐标系统：每个图先在 2240x940 的设计画布上按相对位置写好（沿用旧 PNG 的
布局比例），再等比缩放进 rect 并居中。缩放在 __init__ 里一次算完，
所以换版式改「图示位」的大小，图形自动跟着变，不用改这里的坐标。

字体：每个 run 同时写 a:latin（西文）和 a:ea（中文），所以中英混排、
数字、缩写各走各的字体，符合「西文一律 Times New Roman」的规范。
"""
import os

from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Pt

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"

TOKENS = {
    "font_cn": "Noto Sans SC",
    "font_en": "Times New Roman",
    "c": {
        "navy": "0B3C6E", "blue": "1F6FB2", "teal": "2A9D8F", "amber": "E9A23B",
        "ink": "17202A", "muted": "5B6B7B", "border": "D7E2EC", "card": "F2F6FA",
        "white": "FFFFFF",
    },
}

# 设计画布：沿用旧 PNG 的 2240x940（1 单位 = 1/2240 画布宽）
VW, VH = 2240.0, 940.0
PREFIX = "fig|"          # 形状名前缀：Deck.audit() 靠它认出「这是内容不是装饰」
_uid = [500]


def _eid():
    _uid[0] += 1
    return _uid[0]


def _emu(pt):
    return int(round(pt * 12700.0))


def _solid(hexcolor):
    return '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % hexcolor


def _ln(color=None, w=1.0, dash=None, head=False, tail=False):
    if color is None:
        return "<a:ln><a:noFill/></a:ln>"
    out = ['<a:ln w="%d">' % _emu(w), _solid(color)]
    if dash:
        out.append('<a:prstDash val="%s"/>' % dash)
    if head:
        out.append('<a:headEnd type="triangle" w="med" len="med"/>')
    if tail:
        out.append('<a:tailEnd type="triangle" w="med" len="med"/>')
    out.append("</a:ln>")
    return "".join(out)


def _prst(prst, adj=None):
    if adj is None:
        return '<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>' % prst
    return ('<a:prstGeom prst="%s"><a:avLst>'
            '<a:gd name="adj" fmla="val %d"/></a:avLst></a:prstGeom>' % (prst, int(adj)))


def _cust(pts, close, w, h):
    """pts 为已换算成 EMU 的 (x, y)，相对包围盒原点。"""
    path = ['<a:path w="%d" h="%d">' % (w, h),
            '<a:moveTo><a:pt x="%d" y="%d"/></a:moveTo>' % pts[0]]
    for px, py in pts[1:]:
        path.append('<a:lnTo><a:pt x="%d" y="%d"/></a:lnTo>' % (px, py))
    if close:
        path.append("<a:close/>")
    path.append("</a:path>")
    return ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
            '<a:rect l="0" t="0" r="%d" b="%d"/><a:pathLst>%s</a:pathLst></a:custGeom>'
            % (w, h, "".join(path)))


def _sp(name, x, y, w, h, geom, fill_xml, ln_xml, txbody="", txbox=False):
    return parse_xml(
        '<p:sp xmlns:p="%s" xmlns:a="%s">'
        '<p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr%s/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '%s%s%s<a:effectLst/></p:spPr>'
        '%s</p:sp>'
        % (P, A, _eid(), name, ' txBox="1"' if txbox else "",
           _emu(x), _emu(y), max(_emu(w), 1), max(_emu(h), 1),
           geom, fill_xml, ln_xml, txbody))


def _esc(t):
    return (t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def _is_cjk(ch):
    o = ord(ch)
    return (0x2E80 <= o <= 0x9FFF or 0xF900 <= o <= 0xFAFF
            or 0xFE30 <= o <= 0xFE4F or 0xFF00 <= o <= 0xFFEF)


def _segments(text):
    """切成「纯中文 / 纯西文」连续片段：字体框才能分别报对中西文字体。"""
    out = []
    for ch in text:
        k = _is_cjk(ch)
        if out and out[-1][1] == k:
            out[-1][0].append(ch)
        if not out or out[-1][1] != k:
            out.append(([ch], k))
    return [("".join(s), k) for s, k in out]


def _txbody(lines, size, color, bold, align, anchor, ins, wrap):
    cn, en = TOKENS["font_cn"], TOKENS["font_en"]
    algn = {"l": "l", "c": "ctr", "r": "r"}[align]
    paras = []
    for ln in lines:
        runs = []
        for seg, cjk in _segments(ln):
            # 纯中文段不给 a:latin：给了就把这一段里后来补的英文/数字也锁成中文字体。
            # 不给则继承西文字体，中文走 ea、英文数字走 latin，随手补字自动各归各位。
            latin = "" if cjk else '<a:latin typeface="%s"/>' % en
            runs.append(
                '<a:r><a:rPr lang="zh-CN" sz="%d" b="%d" dirty="0">'
                '%s%s<a:ea typeface="%s"/></a:rPr>'
                '<a:t>%s</a:t></a:r>'
                % (int(size * 100), 1 if bold else 0, _solid(color),
                   latin, cn, _esc(seg)))
        paras.append('<a:p><a:pPr algn="%s"/>%s<a:endParaRPr lang="zh-CN" sz="%d" dirty="0"/></a:p>'
                     % (algn, "".join(runs), int(size * 100)))
    return ('<p:txBody><a:bodyPr wrap="%s" lIns="%d" tIns="%d" rIns="%d" bIns="%d" '
            'anchor="%s"><a:noAutofit/></a:bodyPr><a:lstStyle/>%s</p:txBody>'
            % (wrap, _emu(ins), _emu(ins), _emu(ins), _emu(ins), anchor, "".join(paras)))


def _est_w(txt, size):
    """粗估字宽（设计单位）：汉字算 1 个字高，ASCII 算 0.52。"""
    w = 0.0
    for ch in txt:
        w += size * (1.0 if (ord(ch) >= 0x2000 and ch not in "\u2013\u2014") else 0.52)
    return w


class Fig:
    """把一个 slide 上的矩形当成设计画布来画原生图形。"""

    def __init__(self, slide, rect, span=None, **tokens):
        """span = 内容真实边界 (x0, y0, x1, y1)，省略则用整块设计画布。

        为什么要传 span：设计画布 2240x940 里，阶梯只占下半、时间轴只占中间一条，
        按整块画布缩放会在框里留下大片空白（旧 PNG 是靠裁切把空白切掉的）。
        按内容真实边界缩放，图就撑满「图示位」，也不裁掉任何东西。
        """
        self.slide = slide
        self.spTree = slide.shapes._spTree
        l, t, w, h = rect
        x0, y0, x1, y1 = span if span else (0.0, 0.0, VW, VH)
        bw, bh = max(x1 - x0, 1.0), max(y1 - y0, 1.0)
        self.s = min(w / bw, h / bh)
        self.ox = l + (w - bw * self.s) / 2.0 - x0 * self.s
        self.oy = t + (h - bh * self.s) / 2.0 - y0 * self.s
        self.c = dict(TOKENS["c"])
        for k, v in tokens.items():
            if k == "c" and isinstance(v, dict):
                self.c.update(v)
            elif k in ("font_cn", "font_en"):
                TOKENS[k] = v
        self.n = 0

    # ---------------------------------------------------------- 坐标
    def X(self, v):
        return self.ox + v * self.s

    def Y(self, v):
        return self.oy + v * self.s

    def L(self, v):
        return v * self.s

    def _name(self, tag):
        self.n += 1
        return "%s%s|%03d" % (PREFIX, tag, self.n)

    def _add(self, el):
        self.spTree.append(el)
        return el

    # ---------------------------------------------------------- 几何
    def rect(self, x, y, w, h, fill=None, line=None, lw=1.0, dash=None, tag="box"):
        fill_xml = _solid(fill) if fill else "<a:noFill/>"
        self._add(_sp(self._name(tag), self.X(x), self.Y(y), self.L(w), self.L(h),
                      _prst("rect"), fill_xml, _ln(line, self.L(lw), dash)))

    def rrect(self, x, y, w, h, r, fill=None, line=None, lw=1.0, dash=None, tag="rbox"):
        adj = 0.0 if min(w, h) <= 0 else min(r / min(w, h), 0.5) * 100000
        fill_xml = _solid(fill) if fill else "<a:noFill/>"
        self._add(_sp(self._name(tag), self.X(x), self.Y(y), self.L(w), self.L(h),
                      _prst("roundRect", adj), fill_xml, _ln(line, self.L(lw), dash)))

    def ellipse(self, cx, cy, rx, ry=None, fill=None, line=None, lw=1.0, dash=None, tag="oval"):
        ry = rx if ry is None else ry
        fill_xml = _solid(fill) if fill else "<a:noFill/>"
        self._add(_sp(self._name(tag), self.X(cx - rx), self.Y(cy - ry),
                      self.L(2 * rx), self.L(2 * ry),
                      _prst("ellipse"), fill_xml, _ln(line, self.L(lw), dash)))

    def poly(self, pts, close=True, fill=None, line=None, lw=1.0, dash=None, tag="poly"):
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        x0, y0, x1, y1 = min(xs), min(ys), max(xs), max(ys)
        w = self.L(max(x1 - x0, 0.01))
        h = self.L(max(y1 - y0, 0.01))
        ep = [(_emu(self.L(px - x0)), _emu(self.L(py - y0))) for px, py in pts]
        fill_xml = _solid(fill) if fill else "<a:noFill/>"
        self._add(_sp(self._name(tag), self.X(x0), self.Y(y0), w, h,
                      _cust(ep, close, _emu(w), _emu(h)), fill_xml,
                      _ln(line, self.L(lw), dash)))

    def line(self, pts, color, lw=1.0, dash=None, tail=False, head=False, tag="line"):
        self.poly(pts, close=False, fill=None, line=color, lw=lw, dash=dash, tag=tag)
        if tail or head:
            el = self.spTree[-1]
            ln = el.find(qn("p:spPr")).find(qn("a:ln"))
            if head:
                ln.append(parse_xml('<a:headEnd xmlns:a="%s" type="triangle" w="med" len="med"/>' % A))
            if tail:
                ln.append(parse_xml('<a:tailEnd xmlns:a="%s" type="triangle" w="med" len="med"/>' % A))

    def arrow(self, x1, y1, x2, y2, color, lw=1.0, tag="arrow"):
        self.line([(x1, y1), (x2, y2)], color, lw, tail=True, tag=tag)

    # ---------------------------------------------------------- 文字
    def text(self, x, y, txt, size, color, bold=False, align="c", valign="m",
             w=None, wrap="square", tag="txt"):
        """txt 可以是字符串或行列表；文字是独立文本框，点开就能改。"""
        lines = [txt] if isinstance(txt, str) else list(txt)
        need = max(_est_w(t, size) for t in lines) if lines else 0.0
        bw = w if w is not None else max(need + size * 0.8, size * 2)
        bh = size * (1.42 * len(lines) + 0.5)
        lx = x - bw / 2.0 if align == "c" else (x - bw if align == "r" else x)
        ly = y - bh / 2.0 if valign == "m" else (y if valign == "t" else y - bh)
        anchor = {"m": "ctr", "t": "t", "b": "b"}[valign]
        body = _txbody(lines, self.L(size), color, bold, align, anchor,
                       self.L(size * 0.08), wrap)
        self._add(_sp(self._name(tag), self.X(lx), self.Y(ly), self.L(bw), self.L(bh),
                      _prst("rect"), "<a:noFill/>", _ln(None), body, txbox=True))


# ================================================================= 小图标
def _ic_magnifier(f, cx, cy, r, col):
    f.ellipse(cx, cy - r * 0.15, r, fill=None, line=col, lw=r * 0.22)
    d = r * 0.62
    f.line([(cx + d, cy - r * 0.15 + d), (cx + r * 1.15, cy - r * 0.15 + r * 1.15)],
           col, r * 0.30)


def _ic_list(f, cx, cy, w, h, col):
    for i in (-1, 0, 1):
        yy = cy + i * h * 0.42
        f.ellipse(cx - w * 0.36, yy, h * 0.07, fill=col)
        f.line([(cx - w * 0.16, yy), (cx + w * 0.42, yy)], col, h * 0.10)


def _ic_person(f, cx, cy, h, col):
    f.ellipse(cx, cy - h * 0.22, h * 0.16, fill=None, line=col, lw=h * 0.055)
    f.rrect(cx - h * 0.30, cy + h * 0.02, h * 0.60, h * 0.36, h * 0.14,
            fill=None, line=col, lw=h * 0.055)


def _ic_doc(f, cx, cy, s, col, bg):
    f.rrect(cx - s * 0.30, cy - s * 0.42, s * 0.60, s * 0.84, s * 0.08,
            fill=None, line=col, lw=s * 0.075)
    for i in range(3):
        f.line([(cx - s * 0.16, cy - s * 0.20 + i * s * 0.20),
                (cx + s * 0.16, cy - s * 0.20 + i * s * 0.20)], col, s * 0.06)
    f.ellipse(cx + s * 0.26, cy + s * 0.26, s * 0.24, fill=bg, line=col, lw=s * 0.075)
    f.line([(cx + s * 0.42, cy + s * 0.42), (cx + s * 0.58, cy + s * 0.58)], col, s * 0.09)


def _ic_warn(f, cx, cy, s, col):
    f.poly([(cx, cy - s * 0.46), (cx + s * 0.46, cy + s * 0.40),
            (cx - s * 0.46, cy + s * 0.40)], fill=col, line=col, lw=1)
    f.text(cx, cy + s * 0.10, "!", s * 0.62, TOKENS["c"]["white"], bold=True)


# ================================================================= 四个图
def funnel(slide, rect, **tk):
    """P9：AI 做第二筛。三段漏斗 + 右侧指标卡。"""
    f = Fig(slide, rect, span=(58, 62, 2196, 848), **tk)
    c = f.c
    cx = 700.0
    for (y0, y1, wt, wb), fl, bd in (
            ((70, 290, 1240, 900), c["card"], c["border"]),
            ((290, 510, 900, 620), c["blue"], c["blue"]),
            ((510, 730, 620, 400), c["navy"], c["navy"])):
        f.poly([(cx - wt / 2, y0), (cx + wt / 2, y0),
                (cx + wb / 2, y1), (cx - wb / 2, y1)], fill=fl, line=bd, lw=3)
    f.text(cx, 180, "检索命中", 60, c["ink"], bold=True)
    f.text(cx, 400, "Rayyan 排序后：95% 相关文献排在前一半", 36, c["white"])
    f.text(cx, 578, "筛到 20% 时", 34, c["white"])
    f.text(cx, 640, "可预测排除 65%", 34, c["white"])
    f.text(60, 815, "样本为 100 篇摘要", 28, c["muted"], align="l")

    x0, y0, w, h = 1380.0, 100.0, 810.0, 680.0
    f.rrect(x0, y0, w, h, 26, fill=c["card"], line=c["teal"], lw=4)
    _ic_doc(f, x0 + 104, y0 + 104, 86, c["teal"], c["card"])
    f.text(x0 + 168, y0 + 104, "ChatGPT 4.0 筛摘要", 44, c["teal"], bold=True, align="l")
    f.line([(x0 + 40, y0 + 160), (x0 + w - 40, y0 + 160)], c["border"], 3)
    for i, (lab, val) in enumerate((("敏感度", "88–89%"), ("阳性预测值", "11%"),
                                    ("阴性预测值", "99%"))):
        yy = y0 + 230 + i * 128
        f.text(x0 + 50, yy, lab, 36, c["muted"], align="l")
        f.text(x0 + w - 50, yy, val, 62, c["ink"], bold=True, align="r")
        if i < 2:
            f.line([(x0 + 40, yy + 64), (x0 + w - 40, yy + 64)], c["border"], 2)
    ny = y0 + 592
    f.ellipse(x0 + 76, ny, 26, fill=c["teal"])
    f.text(x0 + 76, ny, "2", 34, c["white"], bold=True)
    f.text(x0 + 122, ny, "只能当第二筛", 38, c["teal"], bold=True, align="l")
    return f


def three_gates(slide, rect, **tk):
    """P11：每条引用过三关。三张卡 + 两段箭头 + 底部琥珀条。"""
    f = Fig(slide, rect, span=(88, 124, 2156, 816), **tk)
    c = f.c
    gw, gh, gy = 520.0, 400.0, 130.0
    xs = [150.0, 860.0, 1570.0]
    cards = [("1", "存在吗", "Crossref、DOI 回查", _ic_magnifier),
             ("2", "题录对吗", "作者、年份、卷期", _ic_list),
             ("3", "支持论点吗", "读原文", _ic_person)]
    for i, (num, title, sub, icon) in enumerate(cards):
        x = xs[i]
        last = i == 2
        frame = c["navy"] if last else c["blue"]
        fill = c["navy"] if last else c["card"]
        tcol = c["white"] if last else c["ink"]
        scol = c["border"] if last else c["muted"]
        # 卡片描边走圆角矩形本身，不另画四条边条：边条做不到圆角，
        # 拼出来是方框套圆角卡，四角还会露出缺口。
        f.rrect(x, gy, gw, gh, 18, fill=fill, line=(None if last else frame), lw=3)
        f.ellipse(x + 58, gy + 58, 30, fill=None,
                  line=(c["border"] if last else frame), lw=4)
        f.text(x + 58, gy + 58, num, 34, (c["white"] if last else c["navy"]), bold=True)
        if icon is _ic_magnifier:
            icon(f, x + gw / 2, gy + 140, 34, (c["border"] if last else frame))
        elif icon is _ic_list:
            icon(f, x + gw / 2, gy + 140, 100, 96, (c["border"] if last else frame))
        else:
            icon(f, x + gw / 2, gy + 148, 104, (c["border"] if last else frame))
        f.text(x + gw / 2, gy + 258, title, 54, tcol, bold=True)
        f.text(x + gw / 2, gy + 332, sub, 32, scol)
    ay = gy + gh / 2
    for i in range(2):
        xa, xb = xs[i] + gw + 60, xs[i + 1] - 60
        f.line([(xa, ay), (xb - 26, ay)], c["blue"], 10)
        f.poly([(xb, ay), (xb - 46, ay - 22), (xb - 46, ay + 22)], fill=c["blue"],
               line=c["blue"], lw=1)
    bx0, by0, bw, bh = 90.0, 650.0, 2060.0, 160.0
    f.rrect(bx0, by0, bw, bh, 20, fill=c["amber"])
    _ic_warn(f, bx0 + 150, by0 + bh / 2, 84, c["ink"])
    f.text(bx0 + bw / 2 + 40, by0 + bh / 2, "三个模型幻觉率 28.6%–91.4%", 54, c["ink"],
           bold=True)
    return f


def ladder(slide, rect, **tk):
    """P14：难度看门槛。四级台阶 + 底部难度轴。"""
    f = Fig(slide, rect, span=(58, 284, 2196, 936), **tk)
    c = f.c
    bw, gap, base = 500.0, 30.0, 820.0
    data = [("D1 起步", "稿件写完即可", "Korean Journal of Anesthesiology、Minerva Anestesiologica", 260),
            ("D2 进阶", "要有注册号与 PRISMA 清单", "J Anaesthesiol Clin Pharmacol、Indian J Anaesth", 350),
            ("D3 拿意见", "稿子更厚，有费用和等待", "Anesthesiol Res Pract、Journal of Anesthesia", 440),
            ("D4 要批准", "选题先被编辑部认可", "Anesthesiology、Anaesthesia、CJA、BJA", 530)]
    for i, (name, gate, journals, hh) in enumerate(data):
        x = 75.0 + i * (bw + gap)
        top = base - hh
        if i == 0:
            f.rrect(x, top, bw, hh, 16, fill=c["card"], line=c["border"], lw=3)
            tcol, gcol, jcol = c["navy"], c["ink"], c["muted"]
        elif i == 1:
            f.rrect(x, top, bw, hh, 16, fill=c["border"], line=c["blue"], lw=3)
            tcol, gcol, jcol = c["navy"], c["ink"], c["muted"]
        elif i == 2:
            f.rrect(x, top, bw, hh, 16, fill=c["blue"])
            tcol, gcol, jcol = c["white"], c["white"], c["card"]
        else:
            f.rrect(x, top, bw, hh, 16, fill=None, line=c["muted"], lw=4, dash="dash")
            tcol = gcol = jcol = c["muted"]
        f.text(x + 34, top + 62, name, 44, tcol, bold=True, align="l")
        f.text(x + 34, top + 122, gate, 30, gcol, align="l")
        f.text(x + 34, top + 190, journals, 24, jcol, align="l", valign="t",
               w=bw - 68)
    f.line([(60, 856), (2150, 856)], c["navy"], 6, tail=True)
    f.text(2180, 902, "投稿难度 →", 30, c["muted"], align="r")
    return f


def timeline(slide, rect, **tk):
    """P16：前六个月按阶段走。横向时间轴 + 回退虚线。"""
    f = Fig(slide, rect, span=(10, 244, 2192, 706), **tk)
    c = f.c
    ay = 520.0
    xs = [190.0, 645.0, 1100.0, 1555.0, 2010.0]
    nodes = [("0", "动笔前", "定类型，按阶梯定目标刊"),
             ("1", "注册", "系统综述先注册，再检索"),
             ("2", "检索与筛选", "按 PRISMA-S 留痕"),
             ("3", "投稿", "核字数、引用、图表上限"),
             ("4", "被拒", "按阶梯换下一档，带意见改稿")]
    f.line([(80, ay), (2140, ay)], c["blue"], 6, tail=True)
    # 回退虚线：右竖边放在 2120，避开「阶段 4」文字，否则虚线会穿过那个 4。
    f.line([(2040, 495), (2120, 470), (2120, 250), (585, 250), (585, 470), (620, 495)],
           c["muted"], 6, dash="dash", tail=True)
    for i, (num, title, desc) in enumerate(nodes):
        x = xs[i]
        f.text(x, 430, "阶段 " + num, 30, c["muted"])
        if i == 4:
            f.ellipse(x, ay, 36, fill=c["white"], line=c["navy"], lw=5, dash="dash")
            f.text(x, ay, num, 42, c["navy"], bold=True)
        else:
            f.ellipse(x, ay, 36, fill=c["navy"])
            f.text(x, ay, num, 42, c["white"], bold=True)
        f.text(x, 600, title, 44, c["ink"], bold=True)
        f.text(x, 664, desc, 27, c["muted"], w=430)
    return f


FIGS = {"funnel": funnel, "three_gates": three_gates,
        "ladder": ladder, "timeline": timeline}


def draw(slide, rect, key, **tk):
    if key not in FIGS:
        raise KeyError("没有名为「%s」的示意图。现有：%s" % (key, sorted(FIGS)))
    return FIGS[key](slide, rect, **tk)

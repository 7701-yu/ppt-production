# -*- coding: utf-8 -*-
"""母版消费侧：页面只写内容，坐标与文字格式从版式继承。

配套 scripts/build_master_asset.py（产出 0 页母版资产 .pptx）。那个脚本负责「母版里
真的有设计」，本模块负责「页面里真的没有设计」。两者合起来，母版才不是一张白纸。

    from deck_builder import Deck

    d = Deck("deck/ppt-master-out/master_only.pptx")
    s = d.slide("正文｜要点×5")
    d.write(s, 0, "标题")                 # 位置/字号/字体/颜色全部来自版式 lstStyle
    d.write(s, 10, ["要点一", "要点二"])
    x, y, w, h = d.frame(s, "内容区")      # 表格/图片的框从版式取，不写死
    d.table(s, rows, weights=[3, 2, 4])
    d.save("deck/out.pptx")
    print(d.audit())                      # 证明每页装饰形状 = 0

为什么必须有这一层（都是实测踩出来的）：

  * add_slide() 不克隆页码位。python-pptx 只克隆 TITLE/BODY/OBJECT 等可克隆占位符，
    自动排除 DATE/FOOTER/SLIDE_NUMBER。不补回来，版式里做好的页码永远不显示。
  * 补页码必须按 idx 去重。layout.shapes.clone_layout_placeholders() 会把已有占位符
    再克隆一遍（idx 出现两次），PowerPoint 直接报文件损坏。这里用 have 集合挡住。
  * 克隆的元素要删掉自己的 <a:xfrm>。留着就是把版式坐标烤进页面，改版式不再生效。
  * 表格/图片没有原生占位符，但它们的框必须从版式读（frame()），否则「改版式一处、
    全册跟着动」就断在表格页和图示页上。
  * 手写列宽会溢出版心。table() 按权重把列宽压到内容区宽度以内，右端永不越界。
"""
import copy
import os

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Pt

A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def is_cjk(ch):
    """这个字符走中文字体还是西文字体。

    区间覆盖汉字、CJK 标点（、。「」）、全角符号（：，）与全角字母数字。
    半角 ASCII（含 A-Z a-z 0-9 和 .,%:）一律算西文。
    """
    o = ord(ch)
    return (0x2E80 <= o <= 0x9FFF or 0xF900 <= o <= 0xFAFF
            or 0xFE30 <= o <= 0xFE4F or 0xFF00 <= o <= 0xFFEF)


def segments(text):
    """把一行文字切成「纯中文 / 纯西文」的连续片段，保持原顺序。"""
    out = []
    for ch in text:
        k = is_cjk(ch)
        if out and out[-1][1] == k:
            out[-1][0].append(ch)
        if not out or out[-1][1] != k:
            out.append(([ch], k))
    return [("".join(s), k) for s, k in out]


DEFAULT_STYLE = {
    "font_cn": "Noto Sans SC",
    "font_en": "Times New Roman",
    "table_head_fill": "0B3C6E",
    "table_head_ink": "FFFFFF",
    "table_row_fill": ["FFFFFF", "F2F6FA"],
    "table_ink": "17202A",
    "table_size": 12.5,
    "table_head_size": 13,
}


def _pt(emu):
    return round(emu / 12700.0, 2)


class Deck:
    """吃一个母版资产，产出只含内容的页面。"""

    def __init__(self, master, **style):
        if not os.path.exists(master):
            raise FileNotFoundError("母版资产不存在：%s（先跑 build_master_asset.py）" % master)
        self.prs = Presentation(master)
        self.layouts = {l.name: l for l in self.prs.slide_masters[0].slide_layouts}
        self.style = dict(DEFAULT_STYLE)
        self.style.update(style)
        self.missing = []

    # ------------------------------------------------------------ 版式
    def layout(self, name):
        if name not in self.layouts:
            raise KeyError("版式「%s」不存在。现有：%s" % (name, sorted(self.layouts)))
        return self.layouts[name]

    # ------------------------------------------------------------ 建页
    def slide(self, layout_name):
        """按版式建页，并把 python-pptx 丢掉的页码位按 idx 去重补回。"""
        lay = self.layout(layout_name)
        s = self.prs.slides.add_slide(lay)
        have = {p.placeholder_format.idx for p in s.placeholders}
        for ph in lay.placeholders:
            if ph.placeholder_format.idx in have:
                continue
            el = copy.deepcopy(ph._element)
            spPr = el.find(qn("p:spPr"))
            if spPr is not None:
                for x in spPr.findall(qn("a:xfrm")):
                    spPr.remove(x)
            s.shapes._spTree.append(el)
        return s

    # ------------------------------------------------------------ 取框
    def frame(self, slide, name):
        """从版式里按形状名取 (l, t, w, h)，单位 pt。表格/图片用。"""
        lay = slide.slide_layout
        for sh in lay.shapes:
            if sh.name == name:
                return (_pt(sh.left), _pt(sh.top), _pt(sh.width), _pt(sh.height))
        names = [sh.name for sh in lay.shapes]
        raise KeyError("版式「%s」里没有名为「%s」的形状。现有：%s" % (lay.name, name, names))

    # ------------------------------------------------------------ 写文字
    @staticmethod
    def ph(slide, idx):
        for p in slide.placeholders:
            if p.placeholder_format.idx == idx:
                return p
        return None

    def write(self, slide, idx, lines, size=None, color=None, bold=None):
        """只往占位符里写文字；字号/颜色不覆盖，交给版式。字体必须显式写。"""
        p = self.ph(slide, idx)
        if p is None:
            self.missing.append((idx, str(lines)[:30]))
            return None
        tf = p.text_frame
        tf.word_wrap = True
        tf.clear()
        if isinstance(lines, str):
            lines = [lines]
        for i, line in enumerate(lines):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            for seg, cjk in segments(line):
                run = para.add_run()
                run.text = seg
                if size:
                    run.font.size = Pt(size)
                if color:
                    run.font.color.rgb = RGBColor.from_string(color)
                if bold is not None:
                    run.font.bold = bold
                self._run_font(run, cjk)
        return p

    def clear(self, slide, idx):
        p = self.ph(slide, idx)
        if p is not None:
            p.text_frame.clear()
        return p

    # ------------------------------------------------------------ 插图片
    def picture(self, slide, idx, path):
        """插进版式的图片占位符，位置与裁剪从版式继承。"""
        p = self.ph(slide, idx)
        if p is None:
            self.missing.append((idx, "pic:" + os.path.basename(path)))
            return None
        if not os.path.exists(path):
            self.missing.append((idx, "MISSING:" + path))
            return None
        return p.insert_picture(path)

    # ------------------------------------------------------------ 表格
    @staticmethod
    def _set_ea(rPr, face):
        """写 a:ea，并按 schema 顺序插在 a:cs / a:sym / a:hlinkClick 之前。"""
        ea = rPr.find(qn("a:ea"))
        if ea is not None:
            ea.set("typeface", face)
            return
        ea = parse_xml('<a:ea xmlns:a="%s" typeface="%s"/>' % (A, face))
        for tag in ("a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst"):
            nxt = rPr.find(qn(tag))
            if nxt is not None:
                nxt.addprevious(ea)
                return
        rPr.append(ea)

    def _run_font(self, run, cjk):
        """给单个 run 显式写字体——不能靠主题或版式继承。

        这是修过的真问题：继承链上任何一环被改动、文字被重新编辑、或者文件被拷到
        一台没装项目字体的机器，字就掉了。实测 v10 有 75/120 个中文 run 的 rPr 是空
        的，PowerPoint 的字体框对这类 run 只能报西文字体，看着就像「字体没设对」。

        纯中文段只写 a:ea、**不写 a:latin**。写成 a:latin=中文字体 会让这一段里后来
        敲进去的英文、数字也变成中文字体——用户 2026-12-09 直接驳回：「文字本来就是
        穿插，如果加上了数字和英文就不能改字体也不合理」。不写 a:latin 时这一段继承
        主题/版式的西文字体（Times New Roman），中文走 ea、英文数字走继承的 latin，
        随手补字自动各归各位，和手工做出来的文字行为一致。

        纯西文段写 a:latin=Times New Roman，a:ea 照样写中文字体，这样以后在这段里
        补中文也不会掉字体。
        """
        rPr = run._r.get_or_add_rPr()
        if cjk:
            for old in rPr.findall(qn("a:latin")):
                rPr.remove(old)
            self._set_ea(rPr, self.style["font_cn"])
        else:
            run.font.name = self.style["font_en"]
            self._set_ea(rPr, self.style["font_cn"])

    def table(self, slide, data, frame_name="内容区", weights=None, header_h=32.0,
              gap=8.0, max_row_h=None, valign="middle"):
        """在版式的内容区里放表格。列宽按 weights 等比压到框内，右端不越界。

        v2.4.0 新增（安全 helper，不是硬闸门）：默认仍把数据行拉满内容区（旧行为不变）。
        行数少、单元格只有一行时，拉满会留下大片行内空白——`aesthetic_check.py` 会判
        S「表格行高偏大」（>60pt）或 H「表格行高过大」（>80pt）。这时传 `max_row_h`
        （建议 44：15pt 字两行 + 单元格上下边距）让表格按自然高度摆放，`valign` 决定
        它在内容区里垂直居中（默认 `"middle"`）、顶对齐（`"top"`）还是底对齐（`"bottom"`）。
        """
        l, t, w, h = self.frame(slide, frame_name)
        rows, cols = len(data), len(data[0])
        weights = list(weights) if weights else [1] * cols
        if len(weights) != cols:
            raise ValueError("weights 长度 %d ≠ 列数 %d" % (len(weights), cols))
        cell_w = w - gap * 2
        total = float(sum(weights))
        widths = [cell_w * x / total for x in weights]
        bottom = t + h - gap
        row_h = (bottom - t - header_h) / max(rows - 1, 1)
        if max_row_h is not None:
            row_h = min(row_h, float(max_row_h))
        tbl_h = header_h + row_h * (rows - 1)
        slack = (bottom - t) - tbl_h
        top = t
        if slack > 0 and valign == "middle":
            top = t + slack / 2.0
        elif slack > 0 and valign == "bottom":
            top = bottom - tbl_h
        gf = slide.shapes.add_table(rows, cols, Pt(l + gap), Pt(top), Pt(cell_w),
                                   Pt(tbl_h))
        tbl = gf.table
        tbl.first_row = False
        tbl.horz_banding = False
        for i, cw in enumerate(widths):
            tbl.columns[i].width = Pt(cw)
        tbl.rows[0].height = Pt(header_h)
        for r in range(1, rows):
            tbl.rows[r].height = Pt(row_h)
        band = self.style["table_row_fill"]
        for r, row in enumerate(data):
            for c, val in enumerate(row):
                cell = tbl.cell(r, c)
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(
                    self.style["table_head_fill"] if r == 0 else band[r % len(band)])
                cell.margin_left = Pt(6)
                cell.margin_right = Pt(6)
                cell.margin_top = Pt(3)
                cell.margin_bottom = Pt(3)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = cell.text_frame
                tf.word_wrap = True
                para = tf.paragraphs[0]
                para.line_spacing = 1.15
                for seg, cjk in segments(str(val)):
                    run = para.add_run()
                    run.text = seg
                    run.font.size = Pt(self.style["table_size"] if r else self.style["table_head_size"])
                    run.font.bold = (r == 0)
                    run.font.color.rgb = RGBColor.from_string(
                        self.style["table_head_ink"] if r == 0 else self.style["table_ink"])
                    self._run_font(run, cjk)
        return gf

    # ------------------------------------------------------------ 收尾清理
    @staticmethod
    def _blank_placeholder(el):
        """判断占位符是不是「空壳」：没文字、没图片、不是页码域。"""
        if el.find(".//" + qn("a:fld")) is not None:
            return False
        if el.find(".//" + qn("a:blip")) is not None:
            return False
        texts = [t.text or "" for t in el.iter(qn("a:t"))]
        return not "".join(texts).strip()

    def prune(self, slide=None, keep=()):
        """删掉空占位符。编辑视图里那些「单击此处添加文本」的框就是它们。

        为什么不留给用户「占位符还在、以后能填」：空占位符在放映时看不见，
        但在编辑视图里是一个个空框，截图里页眉眉标和页脚就是这种框，看着像
        没做完。已填文字/已插图/页码域的占位符一律保留。
        """
        n = 0
        for s in ([slide] if slide is not None else self.prs.slides):
            for p in list(s.placeholders):
                if p.placeholder_format.idx in keep:
                    continue
                el = p._element
                if self._blank_placeholder(el):
                    el.getparent().remove(el)
                    n += 1
        return n

    # ------------------------------------------------------------ 备注
    @staticmethod
    def notes(slide, text):
        slide.notes_slide.notes_text_frame.text = text

    # ------------------------------------------------------------ 存盘
    def save(self, path):
        self.prs.save(path)
        return path

    # ------------------------------------------------------------ 自检
    def audit(self):
        """页面级硬检查：装饰形状为 0、无空占位符、占位符不带 xfrm、idx 不重复。

        什么算「装饰形状」：不是占位符、不是表格/图片、也不是原生示意图画的形状。
        示意图（figure_builder）画在页面上的形状名叫「fig|...」，是内容不是装饰，
        必须放行；否则「内容图形原生可编辑」这条就和自检互相打架。
        """
        report = {"slides": len(self.prs.slides), "clean": True, "problems": []}
        for i, s in enumerate(self.prs.slides, 1):
            lay = s.slide_layout.name
            phs = list(s.placeholders)
            own = [p.placeholder_format.idx for p in phs
                   if (p._element.find(qn("p:spPr")) is not None
                       and p._element.find(qn("p:spPr")).find(qn("a:xfrm")) is not None)]
            stray, blank = [], []
            for sh in s.shapes:
                if sh.is_placeholder:
                    if self._blank_placeholder(sh._element):
                        blank.append(sh.placeholder_format.idx)
                    continue
                if sh.has_table or sh.shape_type == 13:      # 13 = PICTURE
                    continue
                if sh.name.startswith("fig|"):
                    continue
                stray.append(sh.name)
            # 有文字却缺 a:latin / a:ea 的 run：中文会悄悄退回主题或系统字体。
            # v10 曾出现 75/120 个中文 run 的 rPr 为空，靠主题继承才没显形——一旦重新
            # 编辑、拷到别的文件或换机器就掉字体，所以在这里卡住。
            nofont = []
            for sh in s.shapes:
                if sh.has_text_frame:
                    frames = [sh.text_frame]
                elif getattr(sh, "has_table", False) and sh.has_table:
                    frames = [c.text_frame for row in sh.table.rows for c in row.cells]
                else:
                    continue
                for tf in frames:
                    for para in tf.paragraphs:
                        for run in para.runs:
                            if not run.text.strip():
                                continue
                            rPr = run._r.find(qn("a:rPr"))
                            ea = rPr.find(qn("a:ea")) if rPr is not None else None
                            la = rPr.find(qn("a:latin")) if rPr is not None else None
                            bad = ea is None
                            if not bad and la is not None:
                                # 纯中文段允许不写 latin（继承西文字体）；但写了就必须
                                # 是西文字体——写成中文字体会锁死后面补进去的英文。
                                bad = la.get("typeface") != self.style["font_en"]
                            if not bad and not any(is_cjk(c) for c in run.text):
                                bad = la is None      # 纯西文段必须自己声明
                            if bad:
                                nofont.append(run.text[:12])
            idxs = [p.placeholder_format.idx for p in phs]
            dup = sorted({x for x in idxs if idxs.count(x) > 1})
            if own or stray or dup or blank or nofont or not phs:
                report["clean"] = False
                report["problems"].append(
                    {"slide": i, "layout": lay, "own_xfrm": own,
                     "stray_shapes": stray, "blank_placeholders": blank,
                     "dup_idx": dup, "no_font": nofont[:6],
                     "placeholders": len(phs)})
        return report


def main():
    import sys
    target = sys.argv[1] if len(sys.argv) > 1 else None
    if not target:
        print("用法：python deck_builder.py <pptx>   # 只做页面级自检")
        raise SystemExit(2)
    prs = Presentation(target)
    d = Deck.__new__(Deck)
    d.prs = prs
    d.style = dict(DEFAULT_STYLE)   # audit() 要读 style["font_en"]；__new__ 不带默认属性
    print(d.audit())


if __name__ == "__main__":
    main()

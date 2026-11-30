# -*- coding: utf-8 -*-
"""编辑模板用的底层工具：字体、单元格写入、行复制。"""
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

DARK = RGBColor(0x16, 0x2C, 0x46)
MUTED = RGBColor(0x5D, 0x6B, 0x7B)
BODY_FONT_CN = "宋体"
BODY_FONT_EN = "Times New Roman"
MONO = "Consolas"


def set_run(run, size=10.5, bold=False, color=None, cn=BODY_FONT_CN, en=BODY_FONT_EN,
            italic=False):
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.name = en
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), en)
    rfonts.set(qn("w:hAnsi"), en)
    rfonts.set(qn("w:eastAsia"), cn)
    if color is not None:
        run.font.color.rgb = color
    return run


def fmt_para(p, before=0, after=0, line=1.25, align=None, indent_left=0, first_line=0):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    if indent_left:
        pf.left_indent = Pt(indent_left)
    if first_line:
        pf.first_line_indent = Pt(first_line)
    return p


def clear_cell(cell):
    """清空单元格，只留一个空段落，并去掉多余段落。"""
    tc = cell._tc
    for p in list(tc.findall(qn("w:p")))[1:]:
        tc.remove(p)
    p0 = cell.paragraphs[0]
    for r in list(p0.runs):
        r._element.getparent().remove(r._element)
    return p0


def cell_para(cell, text="", size=10.5, bold=False, color=DARK, align=None,
              first=False, before=0, after=0, line=1.15, cn=BODY_FONT_CN, en=BODY_FONT_EN):
    p = clear_cell(cell) if first else cell.add_paragraph()
    fmt_para(p, before=before, after=after, line=line, align=align)
    if text:
        set_run(p.add_run(text), size=size, bold=bold, color=color, cn=cn, en=en)
    return p


def add_rich(cell, segments, size=10.5, align=None, first=False, before=0, after=0,
             line=1.15, indent_left=0):
    """segments: [(text, {bold/color/cn/en/size}), ...]"""
    p = clear_cell(cell) if first else cell.add_paragraph()
    fmt_para(p, before=before, after=after, line=line, align=align, indent_left=indent_left)
    for text, kw in segments:
        opts = dict(size=size)
        opts.update({k: v for k, v in kw.items() if k != "size"})
        if "size" in kw:
            opts["size"] = kw["size"]
        set_run(p.add_run(text), **opts)
    return p


def body_para(doc, text="", size=10.5, bold=False, color=DARK, align=None,
              before=0, after=0, line=1.25, indent_left=0, cn=BODY_FONT_CN, en=BODY_FONT_EN):
    p = doc.add_paragraph()
    fmt_para(p, before=before, after=after, line=line, align=align, indent_left=indent_left)
    if text:
        set_run(p.add_run(text), size=size, bold=bold, color=color, cn=cn, en=en)
    return p


def set_cell_width(cell, twips):
    from docx.oxml.ns import qn as _qn
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(_qn("w:tcW"))
    if tcW is None:
        tcW = tcPr.makeelement(_qn("w:tcW"), {})
        tcPr.append(tcW)
    tcW.set(_qn("w:w"), str(twips))
    tcW.set(_qn("w:type"), "dxa")


def cell_pad(cell, left=80, right=80, top=30, bottom=30):
    from docx.oxml.ns import qn as _qn
    tcPr = cell._tc.get_or_add_tcPr()
    mar = tcPr.find(_qn("w:tcMar"))
    if mar is None:
        mar = tcPr.makeelement(_qn("w:tcMar"), {})
        tcPr.append(mar)
    for side, val in (("left", left), ("right", right), ("top", top), ("bottom", bottom)):
        el = mar.find(_qn(f"w:{side}"))
        if el is None:
            el = mar.makeelement(_qn(f"w:{side}"), {})
            mar.append(el)
        el.set(_qn("w:w"), str(val))
        el.set(_qn("w:type"), "dxa")


def cell_valign(cell, val="top"):
    cell.vertical_alignment = {"top": WD_ALIGN_VERTICAL.TOP,
                               "center": WD_ALIGN_VERTICAL.CENTER,
                               "bottom": WD_ALIGN_VERTICAL.BOTTOM}[val]


def copy_row(table, src_index=-1):
    """复制一行（含格式），追加到表尾，返回新行对象。"""
    import copy
    from docx.table import _Row
    src = table.rows[src_index]._tr
    new_tr = copy.deepcopy(src)
    src.addnext(new_tr)
    return _Row(new_tr, table)


def set_row_height(row, twips):
    from docx.oxml.ns import qn as _qn
    trPr = row._tr.get_or_add_trPr()
    trH = trPr.find(_qn("w:trHeight"))
    if trH is None:
        trH = trPr.makeelement(_qn("w:trHeight"), {})
        trPr.append(trH)
    trH.set(_qn("w:val"), str(twips))
    trH.set(_qn("w:hRule"), "atLeast")


def shade_cell(cell, fill):
    from docx.oxml.ns import qn as _qn
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(_qn("w:shd"))
    if shd is None:
        shd = tcPr.makeelement(_qn("w:shd"), {})
        tcPr.append(shd)
    shd.set(_qn("w:val"), "clear")
    shd.set(_qn("w:color"), "auto")
    shd.set(_qn("w:fill"), fill)


def borderless(table):
    """给嵌套表加细边框（沿用模板的 D5DFEA 配色）。"""
    from docx.oxml.ns import qn as _qn
    tblPr = table._tbl.tblPr
    borders = tblPr.find(_qn("w:tblBorders"))
    if borders is None:
        borders = tblPr.makeelement(_qn("w:tblBorders"), {})
        tblPr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = borders.find(_qn(f"w:{edge}"))
        if el is None:
            el = borders.makeelement(_qn(f"w:{edge}"), {})
            borders.append(el)
        el.set(_qn("w:val"), "single")
        el.set(_qn("w:sz"), "4")
        el.set(_qn("w:color"), "D5DFEA")

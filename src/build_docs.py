# -*- coding: utf-8 -*-
"""生成审核说明精简版／详细版 DOCX、PDF 与提审信息速查表 XLSX。

用法：.venv/bin/python src/build_docs.py
输出：docs/ 目录下 6 个文件（2 份 DOCX、2 份 PDF、1 份 XLSX、1 份 TXT）。
"""

import os
import re
import sys
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import content as C

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(ROOT, "docs")
os.makedirs(DOCS, exist_ok=True)

# ---------------------------------------------------------------- 通用

def non_space_len(text: str) -> int:
    return len(re.sub(r"\s", "", text))


# ---------------------------------------------------------------- DOCX

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_BREAK


def set_run_font(run, east_asia="宋体", ascii_font="Times New Roman", size=None,
                 bold=None, color=None):
    run.font.name = ascii_font
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), east_asia)
    rfonts.set(qn("w:ascii"), ascii_font)
    rfonts.set(qn("w:hAnsi"), ascii_font)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor(*color)


def style_setup(doc):
    # Normal
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi"):
        rfonts.set(qn(attr), "宋体" if attr == "w:eastAsia" else "Times New Roman")
    pf = normal.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing = 1.5
    pf.first_line_indent = Pt(24)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)

    heading_fonts = {"Heading 1": (16, 14, 6), "Heading 2": (14, 11, 5), "Heading 3": (12, 9, 4)}
    for name, (size, before, after) in heading_fonts.items():
        st = doc.styles[name]
        st.font.name = "Times New Roman"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        rpr = st.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.append(rfonts)
        rfonts.set(qn("w:eastAsia"), "黑体")
        rfonts.set(qn("w:ascii"), "Times New Roman")
        rfonts.set(qn("w:hAnsi"), "Times New Roman")
        pf = st.paragraph_format
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.keep_with_next = True
        pf.line_spacing = 1.3
        pf.first_line_indent = Pt(0)

    # Title / Subtitle
    title = doc.styles["Title"]
    title.font.name = "Times New Roman"
    title.font.size = Pt(18)
    title.font.bold = True
    title.font.color.rgb = RGBColor(0, 0, 0)
    tre = title.element.get_or_add_rPr()
    tf = tre.find(qn("w:rFonts"))
    if tf is None:
        tf = OxmlElement("w:rFonts")
        tre.append(tf)
    tf.set(qn("w:eastAsia"), "黑体")
    tf.set(qn("w:ascii"), "Times New Roman")
    tf.set(qn("w:hAnsi"), "Times New Roman")
    tpf = title.paragraph_format
    tpf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tpf.space_after = Pt(18)
    tpf.first_line_indent = Pt(0)

    sub = doc.styles["Subtitle"]
    sub.font.name = "Times New Roman"
    sub.font.size = Pt(12)
    sub.font.color.rgb = RGBColor(0, 0, 0)
    sre = sub.element.get_or_add_rPr()
    sf = sre.find(qn("w:rFonts"))
    if sf is None:
        sf = OxmlElement("w:rFonts")
        sre.append(sf)
    sf.set(qn("w:eastAsia"), "楷体")
    sf.set(qn("w:ascii"), "Times New Roman")
    sf.set(qn("w:hAnsi"), "Times New Roman")
    spf = sub.paragraph_format
    spf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    spf.space_after = Pt(12)
    spf.first_line_indent = Pt(0)

    # Caption
    cap = doc.styles["Caption"]
    cap.font.name = "Times New Roman"
    cap.font.size = Pt(10.5)
    cap.font.bold = False
    cap.font.color.rgb = RGBColor(0, 0, 0)
    cre = cap.element.get_or_add_rPr()
    cf = cre.find(qn("w:rFonts"))
    if cf is None:
        cf = OxmlElement("w:rFonts")
        cre.append(cf)
    cf.set(qn("w:eastAsia"), "宋体")
    cf.set(qn("w:ascii"), "Times New Roman")
    cf.set(qn("w:hAnsi"), "Times New Roman")
    cpf = cap.paragraph_format
    cpf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cpf.space_before = Pt(4)
    cpf.space_after = Pt(4)
    cpf.first_line_indent = Pt(0)
    cpf.keep_with_next = True


def add_page_number_footer(section, start_at=None):
    section.footer.is_linked_to_previous = False
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    run = p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)
    set_run_font(run, "宋体", "Times New Roman", 10.5)
    if start_at is not None:
        sectPr = section._sectPr
        pgNumType = sectPr.find(qn("w:pgNumType"))
        if pgNumType is None:
            pgNumType = OxmlElement("w:pgNumType")
            sectPr.append(pgNumType)
        pgNumType.set(qn("w:start"), str(start_at))


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    # CT_TcPr 顺序：shd 应位于 vAlign / tcMar 等之前
    anchor = None
    for tag in ("w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark"):
        anchor = tcPr.find(qn(tag))
        if anchor is not None:
            break
    if anchor is not None:
        anchor.addprevious(shd)
    else:
        tcPr.append(shd)


def _insert_before_look(parent, child):
    """将 tblPr 子元素插到 tblLook 之前，满足 OOXML 子元素顺序。"""
    look = parent.find(qn("w:tblLook"))
    if look is not None:
        look.addprevious(child)
    else:
        parent.append(child)


def set_cell_margins(table, left=0.19, right=0.19, top=0.08, bottom=0.08):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for tag, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{tag}")
        el.set(qn("w:w"), str(int(val * 567)))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    _insert_before_look(tblPr, mar)


def set_table_width(table, pct=100):
    tblPr = table._tbl.tblPr
    w = tblPr.find(qn("w:tblW"))
    if w is None:
        w = OxmlElement("w:tblW")
        _insert_before_look(tblPr, w)
    w.set(qn("w:type"), "pct")
    w.set(qn("w:w"), str(int(pct * 50)))


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    trPr.append(el)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    trPr.append(el)


def add_table(doc, cols, rows, widths, font_size=10.5):
    table = doc.add_table(rows=1, cols=len(cols))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_width(table)
    set_cell_margins(table)
    hdr = table.rows[0]
    prevent_row_split(hdr)
    repeat_header(hdr)
    for i, name in enumerate(cols):
        cell = hdr.cells[i]
        cell.width = Cm(widths[i])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(name)
        set_run_font(r, "宋体", "Times New Roman", font_size, True)
        set_cell_shading(cell, "D9D9D9")
    for row in rows:
        cells = table.add_row()
        prevent_row_split(cells)
        for i, value in enumerate(row):
            cell = cells.cells[i]
            cell.width = Cm(widths[i])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            center_cols = {"序号", "组", "步骤", "上限", "实际", "结果", "验证码"}
            if i == 0 or cols[i] in center_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(str(value))
            set_run_font(r, "宋体", "Times New Roman", font_size)
    return table


def add_hyperlink(paragraph, url, text, size=12, color=(0, 0, 255)):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:eastAsia"), "宋体")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rPr.append(rFonts)
    c = OxmlElement("w:color")
    c.set(qn("w:val"), "%02X%02X%02X" % color)
    rPr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink


def add_quote_block(doc, text):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_width(table)
    set_cell_margins(table, left=0.4, right=0.4, top=0.3, bottom=0.3)
    cell = table.rows[0].cells[0]
    cell.width = Cm(16.0)
    set_cell_shading(cell, "F2F2F2")
    p = cell.paragraphs[0]
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    set_run_font(r, "宋体", "Times New Roman", 11.5)


def build_docx(detailed=True, out_path=None):
    doc = Document()
    style_setup(doc)
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Cm(2.5))

    if detailed:
        # 封面
        p = doc.add_paragraph(style="Title")
        p.paragraph_format.space_before = Pt(72)
        r = p.add_run(C.TITLE)
        set_run_font(r, "黑体", "Times New Roman", 18, True, (0, 0, 0))
        p = doc.add_paragraph(style="Subtitle")
        r = p.add_run(C.SUBTITLE)
        set_run_font(r, "楷体", "Times New Roman", 12, False, (0, 0, 0))
        doc.add_paragraph("")

        meta = doc.add_table(rows=0, cols=2)
        meta.alignment = WD_TABLE_ALIGNMENT.CENTER
        meta.autofit = False
        set_table_width(meta, 70)
        set_cell_margins(meta, left=0.3, right=0.3, top=0.14, bottom=0.14)
        for k, v in C.META:
            row = meta.add_row()
            prevent_row_split(row)
            c0, c1 = row.cells
            c0.width = Cm(3.6)
            c1.width = Cm(8.0)
            c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p0 = c0.paragraphs[0]
            p0.paragraph_format.first_line_indent = Pt(0)
            p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r0 = p0.add_run(k)
            set_run_font(r0, "宋体", "Times New Roman", 10.5, True)
            p1 = c1.paragraphs[0]
            p1.paragraph_format.first_line_indent = Pt(0)
            p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r1 = p1.add_run(v)
            set_run_font(r1, "宋体", "Times New Roman", 10.5)
        # 封面说明
        p = doc.add_paragraph("")
        p = doc.add_paragraph("")
        p.paragraph_format.first_line_indent = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("本文件仅用于微信小程序平台审核，全部主体与数据均为虚构。")
        set_run_font(r, "宋体", "Times New Roman", 10.5, False, (89, 89, 89))

        # 目录节
        doc.add_section(WD_SECTION.NEW_PAGE)
        sec2 = doc.sections[-1]
        for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
            setattr(sec2, side, Cm(2.5))
        sec2.footer.is_linked_to_previous = False
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("目　录")
        set_run_font(r, "黑体", "Times New Roman", 16, True, (0, 0, 0))
        p.paragraph_format.space_after = Pt(18)

        # TOC field
        para = doc.add_paragraph()
        para.paragraph_format.first_line_indent = Pt(0)

        def _field_run(el):
            r = para.add_run()
            r._r.append(el)
            return r

        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        _field_run(fld_begin)
        instr_run = para.add_run()
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = ' TOC \\o "1-2" \\h \\z \\u '
        instr_run._r.append(instr)
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        _field_run(fld_sep)
        placeholder = para.add_run("打开文档后如目录未自动更新，请右键选择「更新域」生成目录。")
        set_run_font(placeholder, "宋体", "Times New Roman", 10.5, False, (89, 89, 89))
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        _field_run(fld_end)

        # 打开时自动更新域
        settings = doc.settings.element
        update = OxmlElement("w:updateFields")
        update.set(qn("w:val"), "true")
        settings.append(update)

        # 正文节
        doc.add_section(WD_SECTION.NEW_PAGE)
        sec3 = doc.sections[-1]
        for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
            setattr(sec3, side, Cm(2.5))
        add_page_number_footer(sec3, start_at=1)
        # 正文页码从 1 开始
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)

        render_docx_blocks(doc, C.BLOCKS)

        doc.core_properties.title = C.TITLE + "（详细版）"
        doc.core_properties.subject = C.SUBTITLE
        doc.core_properties.author = "项目交付组"
        doc.core_properties.comments = "ClawHunt 工单 3002 交付物；仅虚构数据。"
        out_path = out_path or os.path.join(DOCS, "审核说明-详细版.docx")
    else:
        p = doc.add_paragraph(style="Title")
        p.paragraph_format.space_before = Pt(60)
        r = p.add_run("会员空间小程序提审审核说明")
        set_run_font(r, "黑体", "Times New Roman", 18, True, (0, 0, 0))
        p = doc.add_paragraph(style="Subtitle")
        r = p.add_run("精简版（后台版本描述／审核说明字段用）")
        set_run_font(r, "楷体", "Times New Roman", 12, False, (0, 0, 0))
        doc.add_paragraph("")
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("对应小程序版本：1.0.0　　编制日期：2026-12-09")
        set_run_font(r, "宋体", "Times New Roman", 10.5, False, (89, 89, 89))
        p = doc.add_paragraph("")
        add_quote_block(doc, C.CONCISE)
        p = doc.add_paragraph("")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run(f"字数：{non_space_len(C.CONCISE)} 字（按非空白字符统计，标点计 1 字；内部预控不超过 200 字，非官方 version_desc 上限）。")
        set_run_font(r, "宋体", "Times New Roman", 10.5, False, (89, 89, 89))
        p = doc.add_paragraph("")
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run("使用说明：以上灰底文本可直接复制到微信公众平台后台的版本描述／审核说明输入框。详细说明、测试账号与 UGC 机制见同目录《详细版》。")
        set_run_font(r, "宋体", "Times New Roman", 12)
        add_page_number_footer(doc.sections[-1], start_at=1)
        doc.core_properties.title = "会员空间小程序提审审核说明（精简版）"
        doc.core_properties.author = "项目交付组"
        out_path = out_path or os.path.join(DOCS, "审核说明-精简版.docx")

    doc.save(out_path)
    return out_path


def render_docx_blocks(doc, blocks):
    for kind, payload in blocks:
        if kind == "h1":
            p = doc.add_paragraph(payload, style="Heading 1")
            p.paragraph_format.first_line_indent = Pt(0)
        elif kind == "h2":
            p = doc.add_paragraph(payload, style="Heading 2")
            p.paragraph_format.first_line_indent = Pt(0)
        elif kind == "p":
            doc.add_paragraph(payload)
        elif kind == "lead":
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(0)
            r = p.add_run(payload)
            set_run_font(r, "宋体", "Times New Roman", 12, True)
        elif kind == "caption":
            p = doc.add_paragraph(payload, style="Caption")
            p.paragraph_format.first_line_indent = Pt(0)
        elif kind == "table":
            add_table(doc, payload["cols"], payload["rows"], payload["widths"])
            # 表后留一点间距
            sp = doc.add_paragraph("")
            sp.paragraph_format.first_line_indent = Pt(0)
            sp.paragraph_format.space_before = Pt(0)
            sp.paragraph_format.space_after = Pt(0)
            sp.paragraph_format.line_spacing = 0.8
        elif kind == "pagebreak":
            doc.add_page_break()
        elif kind == "quote":
            add_quote_block(doc, payload)
        elif kind == "refs":
            for idx, (name, url) in enumerate(payload, start=1):
                p = doc.add_paragraph()
                p.paragraph_format.first_line_indent = Pt(0)
                p.paragraph_format.left_indent = Pt(0)
                p.paragraph_format.space_after = Pt(6)
                r = p.add_run(f"[{idx}] {name}")
                set_run_font(r, "宋体", "Times New Roman", 12)
                p2 = doc.add_paragraph()
                p2.paragraph_format.first_line_indent = Pt(0)
                p2.paragraph_format.left_indent = Pt(24)
                p2.paragraph_format.space_after = Pt(8)
                r2 = p2.add_run("链接：")
                set_run_font(r2, "宋体", "Times New Roman", 9)
                add_hyperlink(p2, url, url, size=9)
        else:
            raise ValueError(f"未知块类型：{kind}")


# ---------------------------------------------------------------- PDF

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (BaseDocTemplate, Frame, PageTemplate, Paragraph,
                                PageBreak, Spacer, Table, TableStyle, KeepTogether,
                                NextPageTemplate)
from reportlab.platypus.tableofcontents import TableOfContents
from reportlab.lib.styles import getSampleStyleSheet
from xml.sax.saxutils import escape


def register_fonts():
    pdfmetrics.registerFont(TTFont("SongSC", "/System/Library/Fonts/Supplemental/Songti.ttc", subfontIndex=6))
    pdfmetrics.registerFont(TTFont("SongSC-Light", "/System/Library/Fonts/Supplemental/Songti.ttc", subfontIndex=3))
    pdfmetrics.registerFont(TTFont("SongSC-Bold", "/System/Library/Fonts/Supplemental/Songti.ttc", subfontIndex=1))
    pdfmetrics.registerFont(TTFont("HeiSC", "/System/Library/Fonts/STHeiti Medium.ttc", subfontIndex=1))


class DocTpl(BaseDocTemplate):
    def __init__(self, filename, **kw):
        super().__init__(filename, pagesize=A4,
                         leftMargin=2.5 * cm, rightMargin=2.5 * cm,
                         topMargin=2.5 * cm, bottomMargin=2.5 * cm,
                         title=C.TITLE, author="项目交付组", **kw)
        frame = Frame(self.leftMargin, self.bottomMargin, self.width, self.height, id="F")
        self.addPageTemplates([
            PageTemplate(id="Cover", frames=[frame], onPage=self.on_cover),
            PageTemplate(id="TOC", frames=[frame], onPage=self.on_toc),
            PageTemplate(id="Body", frames=[frame], onPage=self.on_body),
        ])
        self.body_page_no = 0
        self.body_first_abs = None
        self._toc_seq = 0

    def _startBuild(self, filename=None, canvasmaker=None):
        # multiBuild 每次 pass 都从第 1 页重新计正文页码与目录键
        self.body_page_no = 0
        self.body_first_abs = None
        self._toc_seq = 0
        import reportlab.pdfgen.canvas as _canvas
        return super()._startBuild(filename=filename, canvasmaker=canvasmaker or _canvas.Canvas)

    def on_cover(self, canv, doc):
        pass

    def on_toc(self, canv, doc):
        pass

    def on_body(self, canv, doc):
        if self.body_first_abs is None:
            self.body_first_abs = doc.page
        self.body_page_no += 1
        canv.saveState()
        canv.setFont("SongSC", 10.5)
        canv.setFillColor(colors.black)
        canv.drawCentredString(A4[0] / 2, 1.5 * cm, str(self.body_page_no))
        canv.restoreState()

    def afterFlowable(self, flowable):
        if isinstance(flowable, Paragraph):
            style = flowable.style.name
            if style in ("H1", "H2"):
                level = 0 if style == "H1" else 1
                text = flowable.getPlainText()
                self._toc_seq += 1
                key = f"h-{self._toc_seq}"
                self.canv.bookmarkPage(key)
                self.canv.addOutlineEntry(text, key, level, 0)
                page = self.body_page_no if self.body_page_no else 0
                self.notify("TOCEntry", (level, text, max(page, 1), key))


def pstyle(name, font="SongSC", size=12, leading=None, align=TA_LEFT, first=24,
           before=0, after=0, left=0, right=0, textColor=colors.black, keep=0,
           backColor=None, border=0):
    return ParagraphStyle(
        name=name, fontName=font, fontSize=size, leading=leading or size * 1.5,
        alignment=align, firstLineIndent=first, spaceBefore=before, spaceAfter=after,
        leftIndent=left, rightIndent=right, textColor=textColor,
        keepWithNext=keep, backColor=backColor, borderWidth=border, borderPadding=8,
        borderColor=colors.HexColor("#D9D9D9"), wordWrap="CJK",
    )


def build_pdf(detailed=True, out_path=None):
    register_fonts()
    if detailed:
        styles = {
            "H1": pstyle("H1", "HeiSC", 16, 22, TA_LEFT, 0, 14, 6, keep=1),
            "H2": pstyle("H2", "HeiSC", 14, 19, TA_LEFT, 0, 11, 5, keep=1),
            "P": pstyle("P", "SongSC", 12, 21.6, TA_LEFT, 24, 0, 0),
            "Caption": pstyle("Caption", "SongSC", 10.5, 14, TA_CENTER, 0, 6, 4, keep=1),
            "Quote": pstyle("Quote", "SongSC", 11.5, 19, TA_LEFT, 0, 0, 6, left=12, right=12,
                            backColor=colors.HexColor("#F2F2F2"), border=0.5),
            "Cell": pstyle("Cell", "SongSC", 9.3, 12, TA_LEFT, 0, 2, 2),
            "CellC": pstyle("CellC", "SongSC", 9.3, 12, TA_CENTER, 0, 2, 2),
            "HeadCell": pstyle("HeadCell", "SongSC-Bold", 9.3, 12, TA_CENTER, 0, 2, 2),
            "TOC1": pstyle("TOC1", "SongSC-Bold", 11, 18, TA_LEFT, 0, 6, 2),
            "TOC2": pstyle("TOC2", "SongSC", 10.5, 15, TA_LEFT, 18, 0, 0),
        }
        story = []
        # 封面
        story.append(Spacer(1, 4.0 * cm))
        story.append(Paragraph(escape(C.TITLE), ParagraphStyle(
            "CoverTitle", fontName="HeiSC", fontSize=18, leading=28, alignment=TA_CENTER,
            spaceAfter=20, textColor=colors.black)))
        story.append(Paragraph(escape(C.SUBTITLE), ParagraphStyle(
            "CoverSub", fontName="SongSC", fontSize=12, leading=18, alignment=TA_CENTER,
            spaceAfter=40, textColor=colors.black)))
        cover_rows = [[Paragraph(escape(k), ParagraphStyle("ck", fontName="SongSC-Bold", fontSize=10.5, leading=15, alignment=TA_LEFT)),
                       Paragraph(escape(v), ParagraphStyle("cv", fontName="SongSC", fontSize=10.5, leading=15, alignment=TA_LEFT))]
                      for k, v in C.META]
        t = Table(cover_rows, colWidths=[3.6 * cm, 8.0 * cm], hAlign="CENTER")
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#BFBFBF")),
            ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F2F2F2")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 6), ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        story.append(t)
        story.append(Spacer(1, 1.2 * cm))
        story.append(Paragraph("本文件仅用于微信小程序平台审核，全部主体与数据均为虚构。",
                               ParagraphStyle("CoverNote", fontName="SongSC", fontSize=10.5,
                                              leading=15, alignment=TA_CENTER, textColor=colors.HexColor("#595959"))))
        story.append(NextPageTemplate("TOC"))
        story.append(PageBreak())

        # 目录
        story.append(Paragraph("目　录", ParagraphStyle(
            "TOCTitle", fontName="HeiSC", fontSize=16, leading=22, alignment=TA_CENTER,
            spaceAfter=18, textColor=colors.black)))
        toc = TableOfContents()
        toc.levelStyles = [styles["TOC1"], styles["TOC2"]]
        toc.dotsMinLevel = 0
        story.append(toc)
        story.append(NextPageTemplate("Body"))
        story.append(PageBreak())

        # 正文
        for kind, payload in C.BLOCKS:
            story.extend(pdf_blocks(kind, payload, styles))

        out_path = out_path or os.path.join(DOCS, "审核说明-详细版.pdf")
        doc = DocTpl(out_path)
        doc.multiBuild(story)
        return out_path
    else:
        styles = {
            "P": pstyle("P", "SongSC", 12, 20, TA_JUSTIFY, 0),
            "Info": pstyle("Info", "SongSC", 10.5, 15, TA_CENTER, 0, textColor=colors.HexColor("#595959")),
            "Note": pstyle("Note", "SongSC", 10.5, 15, TA_LEFT, 0, textColor=colors.HexColor("#595959")),
            "Quote": pstyle("Quote", "SongSC", 12, 21, TA_LEFT, 0, 10, 10, left=14, right=14,
                            backColor=colors.HexColor("#F2F2F2"), border=0.5),
        }
        story = [
            Spacer(1, 3.2 * cm),
            Paragraph(escape("会员空间小程序提审审核说明"), ParagraphStyle(
                "CT", fontName="HeiSC", fontSize=18, leading=26, alignment=TA_CENTER, spaceAfter=14)),
            Paragraph(escape("精简版（后台版本描述／审核说明字段用）"), ParagraphStyle(
                "CS", fontName="SongSC", fontSize=12, leading=18, alignment=TA_CENTER, spaceAfter=8)),
            Paragraph("对应小程序版本：1.0.0　　编制日期：2026-12-09", styles["Info"]),
            Spacer(1, 1.4 * cm),
            Paragraph(escape(C.CONCISE), styles["Quote"]),
            Spacer(1, 0.8 * cm),
            Paragraph(escape(f"字数：{non_space_len(C.CONCISE)} 字（按非空白字符统计，标点计 1 字；内部预控不超过 200 字，非官方 version_desc 上限）。"), styles["Note"]),
            Spacer(1, 0.5 * cm),
            Paragraph(escape("使用说明：以上灰底文本可直接复制到微信公众平台后台的版本描述／审核说明输入框。"
                            "详细说明、测试账号与 UGC 机制见同目录《详细版》。"), styles["P"]),
        ]
        out_path = out_path or os.path.join(DOCS, "审核说明-精简版.pdf")
        doc = DocTpl(out_path)
        doc.multiBuild(story)
        return out_path


def cell_para(value, style):
    text = str(value)
    return Paragraph(escape(text).replace("\n", "<br/>"), style)


def pdf_blocks(kind, payload, styles):
    out = []
    if kind in ("h1", "h2"):
        out.append(Paragraph(escape(payload), styles[kind.upper()]))
    elif kind == "p":
        out.append(Paragraph(escape(payload), styles["P"]))
    elif kind == "lead":
        out.append(Paragraph("<b>%s</b>" % escape(payload), styles["P"]))
    elif kind == "caption":
        out.append(Paragraph(escape(payload), styles["Caption"]))
    elif kind == "table":
        cols = payload["cols"]
        rows = payload["rows"]
        data = [[Paragraph(escape(c), styles["HeadCell"]) for c in cols]]
        for row in rows:
            data.append([cell_para(v, styles["CellC"] if (i == 0 or cols[i] in {"序号", "组", "步骤", "上限", "实际", "结果", "验证码"}) else styles["Cell"])
                         for i, v in enumerate(row)])
        t = Table(data, colWidths=[w * cm for w in payload["widths"]], repeatRows=1, hAlign="CENTER")
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#7F7F7F")),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9D9D9")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        out.append(t)
        out.append(Spacer(1, 0.25 * cm))
    elif kind == "pagebreak":
        out.append(PageBreak())
    elif kind == "quote":
        out.append(Paragraph(escape(payload), styles["Quote"]))
        out.append(Spacer(1, 0.3 * cm))
    elif kind == "refs":
        for idx, (name, url) in enumerate(payload, start=1):
            out.append(Paragraph(f"[{idx}] {escape(name)}", styles["P"]))
            out.append(Paragraph(
                '链接：<link href="%s" color="blue">%s</link>' % (escape(url, {'"': "&quot;"}), escape(url)),
                ParagraphStyle("RefLink", parent=styles["P"], fontSize=9, leading=12,
                               leftIndent=24, firstLineIndent=0, textColor=colors.HexColor("#1F4E79"))))
            out.append(Spacer(1, 0.2 * cm))
    else:
        raise ValueError(f"未知块类型：{kind}")
    return out


# ---------------------------------------------------------------- XLSX

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def build_xlsx(out_path=None):
    wb = Workbook()
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9D9D9")
    title_font = Font(name="宋体", size=14, bold=True)
    head_font = Font(name="宋体", size=10.5, bold=True)
    body_font = Font(name="宋体", size=10.5)

    def sheet(title):
        ws = wb.create_sheet(title=title)
        ws.sheet_view.showGridLines = False
        return ws

    def write_table(ws, start_row, headers, rows, widths):
        for i, h in enumerate(headers, 1):
            c = ws.cell(row=start_row, column=i, value=h)
            c.font = head_font
            c.fill = header_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
        for r, row in enumerate(rows, start_row + 1):
            for i, v in enumerate(row, 1):
                c = ws.cell(row=r, column=i, value=v)
                c.font = body_font
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                c.border = border
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)

    # 1 提审填写
    ws = sheet("提审填写")
    ws["A1"] = "会员空间小程序 1.0.0 提审信息速查"
    ws["A1"].font = title_font
    ws.merge_cells("A1:C1")
    ws["A2"] = "全部主体与数据为虚构；不含客户名称与真实个人信息。"
    ws["A2"].font = Font(name="宋体", size=9, color="595959")
    ws.merge_cells("A2:C2")
    write_table(ws, 4, ["字段", "填写内容", "说明"], [list(r) for r in C.SUBMIT_FIELDS], [24, 46, 40])
    # 追加精简版
    row = ws.max_row + 2
    ws.cell(row=row, column=1, value=f"精简版全文（{non_space_len(C.CONCISE)}字）").font = head_font
    ws.cell(row=row, column=1).fill = header_fill
    ws.cell(row=row, column=1).border = border
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    row += 1
    c = ws.cell(row=row, column=1, value=C.CONCISE)
    c.font = body_font
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    ws.row_dimensions[row].height = 70
    row += 2
    ws.cell(row=row, column=1, value="首次提审：审核备注（feedback_info）留空；测试账号填后台「测试账号」栏，不要写入备注。服务类目为阻断项，提审前回填。").font = Font(name="宋体", size=9, color="C00000")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)

    # 2 测试账号与体验
    ws = sheet("测试账号与体验")
    ws["A1"] = "审核测试账号（公开文档不展示完整凭据）"
    ws["A1"].font = title_font
    write_table(ws, 3, ["账号代号", "配置位置", "身份", "用途", "提审前确认"], [list(r) for r in C.TEST_ACCOUNTS], [18, 22, 36, 32, 24])
    note_row = ws.max_row + 2
    ws.cell(row=note_row, column=1, value="完整手机号、密码与固定验证码不写入本表；提审时由开发在后台「测试账号」栏配置，提交前真机验证。首次提审不要把账号写入 feedback_info。").font = Font(name="宋体", size=9, color="C00000")
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=5)
    start = note_row + 3
    ws.cell(row=start, column=1, value="审核体验步骤").font = title_font
    write_table(ws, start + 1, ["步骤", "操作", "页面路径", "预期结果"], [list(r) for r in C.EXPERIENCE], [8, 34, 46, 40])

    # 3 页面路径
    ws = sheet("页面路径")
    ws["A1"] = "页面清单与登录要求"
    ws["A1"].font = title_font
    write_table(ws, 3, ["序号", "页面", "路径", "登录要求", "功能说明", "路径核验"], [list(r) for r in C.PAGES], [6, 16, 32, 20, 30, 22])
    start = ws.max_row + 3
    ws.cell(row=start, column=1, value="从首页到达各功能").font = title_font
    write_table(ws, start + 1, ["功能", "入口与点击路径", "落地页面"], [list(r) for r in C.ACCESS], [18, 56, 38])
    start = ws.max_row + 3
    ws.cell(row=start, column=1, value="5 组功能页面与页面清单映射").font = title_font
    write_table(ws, start + 1, ["组", "功能组", "页面序号", "说明"], [list(r) for r in C.GROUP_MAP], [8, 30, 24, 50])

    # 4 UGC 声明
    ws = sheet("UGC声明")
    ws["A1"] = "UGC 信息安全声明填写"
    ws["A1"].font = title_font
    write_table(ws, 3, ["字段", "填写值", "说明"], [
        ["scene", "1,4", "1 用户资料；4 文本"],
        ["method", "1,3", "1 内容安全接口；3 人工审核"],
        ["has_audit_team", "1", "设有审核团队"],
        ["other_scene_desc", "不填写", "未选择其他场景"],
        ["audit_desc", C.UGC_DESC, "184 字，上限 256"],
    ], [22, 70, 30])
    ws.row_dimensions[8].height = 90

    # 5 字数校验
    ws = sheet("字数校验")
    ws["A1"] = "字段字数校验（非空白字符；200 字为内部预控，非官方 version_desc 上限）"
    ws["A1"].font = title_font
    write_table(ws, 3, ["字段", "上限", "实际", "统计口径", "结果"], [list(r) for r in C.WORD_LIMITS], [34, 8, 8, 34, 8])
    row = ws.max_row + 2
    ws.cell(row=row, column=1, value=f"复审备注模板（{non_space_len(C.FEEDBACK)}字，仅驳回后使用）").font = head_font
    ws.cell(row=row, column=1).fill = header_fill
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    row += 1
    c = ws.cell(row=row, column=1, value=C.FEEDBACK)
    c.font = body_font
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    ws.row_dimensions[row].height = 55

    # 6 提审前核验
    ws = sheet("提审前核验")
    ws["A1"] = "提审前事实核验清单（阻断项未完成不得提交）"
    ws["A1"].font = title_font
    write_table(ws, 3, ["核验项", "文档中的表述", "核验方法", "责任方", "状态"], [list(r) for r in C.FACT_CHECKS], [24, 40, 44, 18, 12])
    note_row = ws.max_row + 2
    ws.cell(row=note_row, column=1, value="本稿不声称下列事项已与上线版本核验一致；核验后同步更新表1、表2、表11、表12 与速查表，删除「待核对/阻断项」标记后再生成提审版。").font = Font(name="宋体", size=9, color="C00000")
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=5)

    # 删除默认空表
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]
    for sh in wb.worksheets:
        sh.page_setup.orientation = "landscape"
        sh.page_setup.fitToWidth = 1
        sh.sheet_properties.pageSetUpPr.fitToPage = True

    out_path = out_path or os.path.join(DOCS, "提审信息速查表.xlsx")
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    print("concise chars:", non_space_len(C.CONCISE))
    print("ugc chars:", non_space_len(C.UGC_DESC))
    print("feedback chars:", non_space_len(C.FEEDBACK))
    txt_path = os.path.join(DOCS, "审核说明-精简版.txt")
    with open(txt_path, "w", encoding="utf-8") as fh:
        fh.write(C.CONCISE + "\n")
    paths = [
        build_docx(True), build_docx(False),
        build_pdf(True), build_pdf(False),
        build_xlsx(), txt_path,
    ]
    for p in paths:
        print("built:", p, os.path.getsize(p), "bytes")

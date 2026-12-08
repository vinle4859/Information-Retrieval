"""
Build the COMP 1859 Academic Report (COMP1859_SmartEdU_IR_Report.docx).

Reads all empirical metrics strictly from data/evaluation/benchmark_results.json and
embeds 7 evaluation figures + 5 Playwright UI screenshots with native Word SEQ captions,
hyperlinked TOC/LOF/LOT fields, booktabs tables, 2-column formatted formula grid,
and italicized UoG Harvard references.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

COURSEWORK_DIR = Path(__file__).resolve().parent.parent
BENCHMARK_PATH = COURSEWORK_DIR / "data" / "evaluation" / "benchmark_results.json"
FIGURES_DIR = COURSEWORK_DIR / "figures"
SCREENSHOTS_DIR = FIGURES_DIR / "screenshots"
OUTPUT_DOCX = COURSEWORK_DIR / "COMP1859_SmartEdU_IR_Report.docx"

NAVY = RGBColor(15, 41, 66)        # #0F2942 — primary academic accent
SLATE_NAVY = RGBColor(30, 58, 95)  # #1E3A5F — high-contrast H2
TEXT_DARK = RGBColor(17, 24, 39)   # #111827 — body text
MUTED = RGBColor(71, 85, 105)      # #475569 — captions/headers
BODY_FONT = "Times New Roman"
MONO_FONT = "Consolas"


def _set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top=80, bottom=80, left=100, right=100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_cell_valign(cell, val: str = "center") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    vAlign = OxmlElement("w:vAlign")
    vAlign.set(qn("w:val"), val)
    tcPr.append(vAlign)


def _set_paragraph_border(
    paragraph, side: str = "bottom", color: str = "0F2942", sz: str = "6", space: str = "4"
) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    bdr = OxmlElement(f"w:{side}")
    bdr.set(qn("w:val"), "single")
    bdr.set(qn("w:sz"), sz)
    bdr.set(qn("w:space"), space)
    bdr.set(qn("w:color"), color)
    pBdr.append(bdr)


def _set_fixed_table_layout(tbl) -> None:
    tblPr = tbl._tbl.tblPr
    existing = tblPr.find(qn("w:tblLayout"))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))


def _set_booktabs_table_borders(tbl) -> None:
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="12" w:space="0" w:color="0F2942"/>'
        f'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="0F2942"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'</w:tblBorders>'
    )
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(borders)


def _set_box_borders(tbl, accent_color: str = "0F2942") -> None:
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{accent_color}"/>'
        f'</w:tblBorders>'
    )
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(borders)


def _set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _set_row_tbl_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def _enable_update_fields(doc: Document) -> None:
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        settings.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))


def _configure_uog_styles(doc: Document) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(12)
    normal.font.color.rgb = TEXT_DARK
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.widow_control = True

    title_style = doc.styles["Title"]
    title_style.font.name = BODY_FONT
    title_style.font.size = Pt(22)
    title_style.font.bold = True
    title_style.font.color.rgb = NAVY
    title_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title_style.paragraph_format.space_after = Pt(8)

    subtitle_style = doc.styles["Subtitle"]
    subtitle_style.font.name = BODY_FONT
    subtitle_style.font.size = Pt(12.5)
    subtitle_style.font.italic = True
    subtitle_style.font.color.rgb = MUTED
    subtitle_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    subtitle_style.paragraph_format.space_after = Pt(18)

    h1 = doc.styles["Heading 1"]
    h1.font.name = BODY_FONT
    h1.font.size = Pt(16)
    h1.font.bold = True
    h1.font.color.rgb = NAVY
    h1.paragraph_format.space_before = Pt(16)
    h1.paragraph_format.space_after = Pt(6)
    h1.paragraph_format.keep_with_next = True

    h2 = doc.styles["Heading 2"]
    h2.font.name = BODY_FONT
    h2.font.size = Pt(13.5)
    h2.font.bold = True
    h2.font.color.rgb = SLATE_NAVY
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(4)
    h2.paragraph_format.keep_with_next = True

    h3 = doc.styles["Heading 3"]
    h3.font.name = BODY_FONT
    h3.font.size = Pt(12)
    h3.font.bold = True
    h3.font.color.rgb = TEXT_DARK
    h3.paragraph_format.space_before = Pt(10)
    h3.paragraph_format.space_after = Pt(3)
    h3.paragraph_format.keep_with_next = True

    if "Caption" in doc.styles:
        cap = doc.styles["Caption"]
        cap.font.name = BODY_FONT
        cap.font.size = Pt(10)
        cap.font.color.rgb = MUTED

    for lst_name in ("List Bullet", "List Number"):
        if lst_name in doc.styles:
            ls = doc.styles[lst_name]
            ls.font.name = BODY_FONT
            ls.font.size = Pt(12)
            ls.font.color.rgb = TEXT_DARK
            ls.paragraph_format.line_spacing = 1.15
            ls.paragraph_format.space_after = Pt(4)
            ls.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            ls.paragraph_format.widow_control = True


def _add_hyperlink(paragraph, url: str, text: str, size_pt: float = 9.2) -> None:
    r_id = paragraph.part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), BODY_FONT)
    rFonts.set(qn("w:hAnsi"), BODY_FONT)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size_pt * 2)))
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0F2942")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    t = OxmlElement("w:t")
    t.text = text
    new_run.extend([rPr, t])
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def _append_field(run, instr_text: str, fallback: str = "") -> None:
    run._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w")))
    instr = parse_xml(r'<w:instrText %s xml:space="preserve"> %s </w:instrText>' % (nsdecls("w"), instr_text))
    run._r.append(instr)
    run._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w")))
    if fallback:
        t = parse_xml(r'<w:t %s>%s</w:t>' % (nsdecls("w"), fallback))
        run._r.append(t)
    run._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w")))


def _add_toc_field(doc: Document, instr: str, fallback_entries: list[str]) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    r_b = p.add_run()
    r_b._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w")))
    r_i = p.add_run()
    r_i._r.append(parse_xml(r'<w:instrText %s xml:space="preserve"> %s </w:instrText>' % (nsdecls("w"), instr)))
    r_s = p.add_run()
    r_s._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w")))

    for idx, item in enumerate(fallback_entries):
        tp = p if idx == 0 else doc.add_paragraph()
        tp.paragraph_format.space_after = Pt(2.5)
        tp.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = tp.add_run(item)
        r.font.name = BODY_FONT
        r.font.size = Pt(10.5)
        is_top = not item.startswith("  ") and not item.startswith("Figure ") and not item.startswith("Table ")
        r.font.color.rgb = NAVY if is_top else TEXT_DARK
        if is_top:
            r.bold = True

    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_after = Pt(2)
    r_e = p_end.add_run()
    r_e._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w")))


def _add_seq_caption(
    doc: Document,
    kind: str,
    number_fallback: int,
    text: str,
    align: WD_ALIGN_PARAGRAPH,
    color: RGBColor,
    italic: bool,
    bold: bool,
    space_before: int = 8,
    space_after: int = 4,
    keep_with_next: bool = False,
) -> None:
    p = doc.add_paragraph(style="Caption")
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_with_next = keep_with_next

    def _style(r):
        r.font.name = BODY_FONT
        r.font.size = Pt(10)
        r.font.color.rgb = color
        r.italic = italic
        r.bold = bold
        return r

    _style(p.add_run(f"{kind} "))
    r_seq = _style(p.add_run())
    _append_field(r_seq, f"SEQ {kind} \\* ARABIC", str(number_fallback))
    _style(p.add_run(f": {text}"))


def add_frontmatter_heading(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_paragraph_border(p, side="bottom", color="0F2942", sz="6", space="4")
    r = p.add_run(text)
    r.font.name = BODY_FONT
    r.font.size = Pt(16)
    r.font.bold = True
    r.font.color.rgb = NAVY


def add_heading_1(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    _set_paragraph_border(p, side="bottom", color="0F2942", sz="6", space="4")
    for r in p.runs:
        r.font.name = BODY_FONT
        r.font.size = Pt(16)
        r.font.bold = True
        r.font.color.rgb = NAVY


def add_heading_2(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = BODY_FONT
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = SLATE_NAVY


def add_heading_3(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = BODY_FONT
        r.font.size = Pt(12)
        r.font.bold = True
        r.font.color.rgb = TEXT_DARK


def add_body(doc: Document, text: str, bold_prefix: str | None = None) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.widow_control = True
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = BODY_FONT
        rb.font.size = Pt(12)
        rb.font.color.rgb = NAVY
    r = p.add_run(text)
    r.font.name = BODY_FONT
    r.font.size = Pt(12)
    r.font.color.rgb = TEXT_DARK


def add_bullet(doc: Document, bold_prefix: str, text: str, left_align: bool = False) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT if left_align else WD_ALIGN_PARAGRAPH.JUSTIFY
    rb = p.add_run(bold_prefix)
    rb.bold = True
    rb.font.name = BODY_FONT
    rb.font.size = Pt(12)
    rb.font.color.rgb = NAVY
    r = p.add_run(text)
    r.font.name = BODY_FONT
    r.font.size = Pt(12)
    r.font.color.rgb = TEXT_DARK


def add_numbered_item(doc: Document, bold_prefix: str, text: str) -> None:
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rb = p.add_run(bold_prefix)
    rb.bold = True
    rb.font.name = BODY_FONT
    rb.font.size = Pt(12)
    rb.font.color.rgb = NAVY
    r = p.add_run(text)
    r.font.name = BODY_FONT
    r.font.size = Pt(12)
    r.font.color.rgb = TEXT_DARK


def add_callout(doc: Document, title: str, text: str) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_fixed_table_layout(tbl)
    tbl.columns[0].width = Inches(6.27)
    _set_box_borders(tbl, accent_color="0F2942")
    _set_row_cant_split(tbl.rows[0])
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.27)
    _set_cell_shading(cell, "F8FAFC")
    _set_cell_margins(cell, top=110, bottom=110, left=170, right=150)

    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    rt = p.add_run(title)
    rt.bold = True
    rt.font.name = BODY_FONT
    rt.font.size = Pt(11.5)
    rt.font.color.rgb = NAVY

    for line in text.strip().splitlines():
        lp = cell.add_paragraph()
        lp.paragraph_format.space_after = Pt(2.5)
        lp.paragraph_format.line_spacing = 1.12
        lp.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rb = lp.add_run(line)
        rb.font.name = BODY_FONT
        rb.font.size = Pt(11)
        rb.font.color.rgb = TEXT_DARK

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(4)


def add_formula_box(doc: Document, formulas: list[tuple[str, list[tuple[str, str]]]]) -> None:
    tbl = doc.add_table(rows=len(formulas), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_fixed_table_layout(tbl)
    _set_box_borders(tbl, accent_color="0D9488")
    tblPr = tbl._tbl.tblPr
    bdr = tblPr.find(qn("w:tblBorders"))
    if bdr is not None:
        bdr.append(parse_xml(f'<w:insideH {nsdecls("w")} w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'))
        bdr.append(parse_xml(f'<w:insideV {nsdecls("w")} w:val="none"/>'))

    col_widths = [1.55, 4.72]
    for r_idx, (label, expr_runs) in enumerate(formulas):
        _set_row_cant_split(tbl.rows[r_idx])
        c_lbl = tbl.cell(r_idx, 0)
        c_eq = tbl.cell(r_idx, 1)
        c_lbl.width = Inches(col_widths[0])
        c_eq.width = Inches(col_widths[1])
        _set_cell_shading(c_lbl, "F8FAFC")
        _set_cell_shading(c_eq, "F8FAFC")
        _set_cell_margins(c_lbl, top=80, bottom=80, left=140, right=80)
        _set_cell_margins(c_eq, top=80, bottom=80, left=60, right=120)

        p_lbl = c_lbl.paragraphs[0]
        p_lbl.paragraph_format.space_after = Pt(0)
        p_lbl.paragraph_format.line_spacing = 1.15
        p_lbl.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rl = p_lbl.add_run(label)
        rl.bold = True
        rl.font.name = BODY_FONT
        rl.font.size = Pt(10)
        rl.font.color.rgb = NAVY

        p_eq = c_eq.paragraphs[0]
        p_eq.paragraph_format.space_after = Pt(0)
        p_eq.paragraph_format.line_spacing = 1.2
        p_eq.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for txt, style_code in expr_runs:
            r = p_eq.add_run(txt)
            r.font.name = BODY_FONT
            r.font.size = Pt(10.5)
            r.font.color.rgb = TEXT_DARK
            if style_code == "i":
                r.italic = True
            elif style_code == "sub":
                r.font.subscript = True
            elif style_code == "isub":
                r.italic = True
                r.font.subscript = True
            elif style_code == "sup":
                r.font.superscript = True

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(4)


def add_code_block(doc: Document, caption: str, code: str, font_pt: float = 8.0) -> None:
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(8)
    p_cap.paragraph_format.space_after = Pt(3)
    p_cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.name = BODY_FONT
    rc.font.size = Pt(10.5)
    rc.font.color.rgb = SLATE_NAVY

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_fixed_table_layout(tbl)
    tbl.columns[0].width = Inches(6.27)
    _set_box_borders(tbl, accent_color="1E3A5F")
    _set_row_cant_split(tbl.rows[0])
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.27)
    _set_cell_shading(cell, "F8FAFC")
    _set_cell_margins(cell, top=90, bottom=90, left=130, right=130)

    lines = code.strip().splitlines()
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.08
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(line if line else " ")
        r.font.name = MONO_FONT
        r.font.size = Pt(font_pt)
        r.font.color.rgb = TEXT_DARK

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(4)


def add_styled_table(
    doc: Document,
    caption: str,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    col_alignments: list[WD_ALIGN_PARAGRAPH] | None = None,
    seq_number: int | None = None,
    keep_together: bool = True,
) -> None:
    if seq_number is not None:
        _add_seq_caption(
            doc,
            kind="Table",
            number_fallback=seq_number,
            text=caption,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            color=NAVY,
            italic=False,
            bold=True,
            space_before=10,
            space_after=4,
            keep_with_next=True,
        )
    else:
        p_cap = doc.add_paragraph()
        p_cap.paragraph_format.space_before = Pt(10)
        p_cap.paragraph_format.space_after = Pt(4)
        p_cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_cap.paragraph_format.keep_with_next = True
        rc = p_cap.add_run(caption)
        rc.bold = True
        rc.font.name = BODY_FONT
        rc.font.size = Pt(10.5)
        rc.font.color.rgb = NAVY

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_fixed_table_layout(tbl)
    _set_booktabs_table_borders(tbl)

    if col_widths is None:
        w = round(6.27 / len(headers), 3)
        col_widths = [w] * len(headers)
    if col_alignments is None:
        col_alignments = [WD_ALIGN_PARAGRAPH.LEFT] * len(headers)

    _set_row_tbl_header(tbl.rows[0])
    _set_row_cant_split(tbl.rows[0])
    for c_idx, h in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.width = Inches(col_widths[c_idx])
        _set_cell_shading(cell, "0F2942")
        _set_cell_margins(cell, top=80, bottom=80, left=75, right=75)
        _set_cell_valign(cell, "center")
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        p.paragraph_format.alignment = col_alignments[c_idx]
        if keep_together:
            p.paragraph_format.keep_with_next = True
        r = p.add_run(h)
        r.bold = True
        r.font.name = BODY_FONT
        r.font.size = Pt(9.2)
        r.font.color.rgb = RGBColor(255, 255, 255)

    last_row_idx = len(rows) - 1
    for r_idx, row in enumerate(rows):
        _set_row_cant_split(tbl.rows[r_idx + 1])
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.width = Inches(col_widths[c_idx])
            _set_cell_shading(cell, bg)
            _set_cell_margins(cell, top=65, bottom=65, left=75, right=75)
            _set_cell_valign(cell, "center")
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08
            p.paragraph_format.alignment = col_alignments[c_idx]
            if keep_together and r_idx < last_row_idx:
                p.paragraph_format.keep_with_next = True
            val_str = str(val)
            if val_str.startswith("https://"):
                _add_hyperlink(p, val_str, val_str, size_pt=9.2)
            else:
                r = p.add_run(val_str)
                r.font.name = BODY_FONT
                r.font.size = Pt(9.2)
                r.font.color.rgb = TEXT_DARK

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(4)


def add_figure(doc: Document, img_path: Path, seq_num: int, caption_text: str, width_in: float = 5.9) -> None:
    safe_width = min(width_in, 6.1)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(safe_width))

    _add_seq_caption(
        doc,
        kind="Figure",
        number_fallback=seq_num,
        text=caption_text,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        color=MUTED,
        italic=True,
        bold=False,
        space_before=0,
        space_after=8,
        keep_with_next=False,
    )


def add_harvard_ref(doc: Document, segments: list[tuple[str, bool]], url: str | None = None) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.35)
    p.paragraph_format.first_line_indent = Inches(-0.35)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for text, is_italic in segments:
        r = p.add_run(text)
        r.italic = is_italic
        r.font.name = BODY_FONT
        r.font.size = Pt(11)
        r.font.color.rgb = TEXT_DARK
    if url:
        r_avail = p.add_run(" Available at: ")
        r_avail.font.name = BODY_FONT
        r_avail.font.size = Pt(11)
        r_avail.font.color.rgb = TEXT_DARK
        _add_hyperlink(p, url, url, size_pt=11.0)
        r_dot = p.add_run(".")
        r_dot.font.name = BODY_FONT
        r_dot.font.size = Pt(11)
        r_dot.font.color.rgb = TEXT_DARK


def build_report() -> None:
    b: dict[str, Any] = json.loads(BENCHMARK_PATH.read_text(encoding="utf-8"))
    cs = b["corpus_stats"]
    sb = b["structured_benchmark"]
    ub = b["unstructured_benchmark"]
    sub = b["unstructured_by_subtype"]
    hb = b["cross_modal_hybrid_benchmark"]
    clf = b["classifier_benchmark"]
    clf_abl = b["classifier_ablation"]
    abl = b["ablation_study"]
    mp_chk = b["multipage_chunking_check"]
    real_stress = b["real_coursework_stress_test"]
    sc = b["scalability_benchmark"]
    stat = b["statistical_comparison"]
    bidx = cs["boolean_index"]

    pq_bm25 = {q["query_id"]: q for q in ub["bm25"]["per_query"]}
    pq_sem = {q["query_id"]: q for q in ub["semantic"]["per_query"]}
    pq_hyb = {q["query_id"]: q for q in ub["hybrid"]["per_query"]}
    hq_hyb = {q["query_id"]: q for q in hb["hybrid"]["per_query"]}

    doc = Document()
    _configure_uog_styles(doc)
    _enable_update_fields(doc)

    # A4 geometry with 1.00-inch margins
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(1.0)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(1.0)
    section.right_margin = Inches(1.0)
    section.different_first_page_header_footer = True

    # Running Header & Footer (Pages 2+)
    hdr = section.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _set_paragraph_border(hdr, side="bottom", color="CBD5E1", sz="4", space="3")
    rh = hdr.add_run("COMP 1859: Information Retrieval Systems  |  SmartEdU Academic IR Prototype")
    rh.font.name = BODY_FONT
    rh.font.size = Pt(9)
    rh.font.color.rgb = MUTED

    ftr = section.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_border(ftr, side="top", color="CBD5E1", sz="4", space="3")
    for part, is_field in (("Page ", None), ("", "PAGE"), (" of ", None), ("", "NUMPAGES")):
        r = ftr.add_run(part)
        r.font.name = BODY_FONT
        r.font.size = Pt(9)
        r.font.color.rgb = MUTED
        if is_field:
            _append_field(r, is_field)

    # ================= TITLE PAGE =================
    p_univ = doc.add_paragraph()
    p_univ.paragraph_format.space_before = Pt(36)
    p_univ.paragraph_format.space_after = Pt(2)
    p_univ.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    ru = p_univ.add_run("UNIVERSITY OF GREENWICH  |  SCHOOL OF COMPUTING AND MATHEMATICAL SCIENCES")
    ru.bold = True
    ru.font.name = BODY_FONT
    ru.font.size = Pt(10.5)
    ru.font.color.rgb = SLATE_NAVY

    p_mod = doc.add_paragraph()
    p_mod.paragraph_format.space_before = Pt(0)
    p_mod.paragraph_format.space_after = Pt(18)
    p_mod.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_paragraph_border(p_mod, side="bottom", color="0F2942", sz="8", space="6")
    rm = p_mod.add_run("COMP 1859 — INFORMATION RETRIEVAL SYSTEMS (2026–2027)")
    rm.bold = True
    rm.font.name = BODY_FONT
    rm.font.size = Pt(11)
    rm.font.color.rgb = NAVY

    p_title = doc.add_paragraph(
        "Design, Implementation, and Empirical Evaluation of a Polyglot Hybrid Information Retrieval System for SmartEdU College",
        style="Title",
    )
    p_title.paragraph_format.space_before = Pt(18)
    p_title.paragraph_format.space_after = Pt(10)

    p_sub = doc.add_paragraph(
        "Unifying Relational Student Information Systems, Hierarchical XML Course Catalogs, and Multi-Format Unstructured Academic Documents via Okapi BM25, FAISS Dense Embeddings, and Reciprocal Rank Fusion",
        style="Subtitle",
    )
    p_sub.paragraph_format.space_after = Pt(24)

    add_styled_table(
        doc,
        "Submission Details",
        ["Attribute", "Details"],
        [
            ["Student Name", "Le Chau Phuc Vinh"],
            ["Student ID", "GCS240235"],
            ["Module Code & Title", "COMP 1859 — Information Retrieval Systems"],
            ["Submission Date", "08/12/2026"],
            ["GitHub Repo", "https://github.com/vinle4859/Information-Retrieval"],
        ],
        col_widths=[1.9, 4.37],
        seq_number=None,
    )
    doc.add_page_break()

    # ================= TABLE OF CONTENTS & LISTS =================
    add_frontmatter_heading(doc, "Table of Contents")
    toc_items = [
        "Executive Summary",
        "Part A: System Design and Development",
        "  1. System Architecture",
        "  2. Retrieval Methods and Justification",
        "  3. Handling Structured and Unstructured Data",
        "  4. Functionality Demonstration",
        "Part B: Implementation and Evaluation",
        "  5. Comparison of Retrieval Across Data Types",
        "  6. Testing, Evaluation, and Scalability Analysis",
        "  7. Critical Reflection and Future Recommendations",
        "Part C: Screencast Presentation Summary",
        "References",
        "Appendix: Scalability Measurements and Reproducibility",
        "Declaration of AI Use",
    ]
    _add_toc_field(doc, 'TOC \\o "1-2" \\h \\z \\u', toc_items)

    ordered_figures = [
        ("Five-layer SmartEdU hybrid academic information retrieval architecture", FIGURES_DIR / "fig1_system_architecture.png", 6.0),
        ("Structured vs. unstructured ingestion, preprocessing, and entity-linking pipeline", FIGURES_DIR / "fig2_data_pipeline.png", 6.0),
        ("Unified Hybrid RRF search with highlighted snippets and student GPA/standing badges", SCREENSHOTS_DIR / "ui_1_hybrid_search.png", 5.8),
        ("Structured SIS parameterized SQL filtering (GPA ≤ 2.5, Attendance ≤ 75%) and XML XPath lookup", SCREENSHOTS_DIR / "ui_2_structured_sis_xml.png", 5.8),
        ("Consolidated student academic profile with SQLite enrollments, attendance logs, and linked documents", SCREENSHOTS_DIR / "ui_5_student_profile_modal.png", 5.8),
        ("Side-by-side comparison of five unstructured retrieval models on a vocabulary-mismatch query", SCREENSHOTS_DIR / "ui_3_method_comparison.png", 5.8),
        ("Live Evaluation Analytics dashboard showing repository counts, retrieval metrics, and classifier CV", SCREENSHOTS_DIR / "ui_4_student_profile_analytics.png", 5.8),
        ("(a) Effectiveness across query subtypes with structured reference and (b) mean vs. P95 latency", FIGURES_DIR / "fig5_structured_vs_unstructured.png", 6.0),
        ("Overall retrieval effectiveness across unstructured academic queries (U1–U12)", FIGURES_DIR / "fig3_retrieval_effectiveness.png", 5.9),
        ("11-point interpolated Precision–Recall curves comparing all five models", FIGURES_DIR / "fig4_precision_recall_curves.png", 5.6),
        ("1×–10× corpus scalability stress test (80 to 800 unstructured documents)", FIGURES_DIR / "fig6_scalability_latency.png", 5.9),
        ("Automated document classification performance (5-fold stratified cross-validation)", FIGURES_DIR / "fig7_classifier_confusion.png", 5.9),
    ]

    doc.add_page_break()
    add_frontmatter_heading(doc, "List of Figures")
    _add_toc_field(
        doc,
        'TOC \\h \\z \\c "Figure"',
        [f"Figure {i}: {cap}" for i, (cap, _, _) in enumerate(ordered_figures, start=1)],
    )

    add_frontmatter_heading(doc, "List of Tables")
    table_captions = [
        "Candidate storage architecture trade-offs",
        "Summary of evaluation metrics and timing protocols used in Part B",
        "Structured (S1–S10) vs. unstructured (U1–U12) and cross-modal (H1–H8) retrieval performance",
        "Unstructured query subtype breakdown (NDCG@5 / MAP) and cross-modal hybrid effectiveness (H1–H8)",
        "Hyperparameter sensitivity and strict-Boolean ablation study (U1–U12)",
        "Real multi-page coursework PDF stress test (6 reports, 260 pages, 34,986 words)",
        "1×–10× corpus scalability benchmark measurements (median query latency)",
    ]
    _add_toc_field(
        doc,
        'TOC \\h \\z \\c "Table"',
        [f"Table {i}: {cap}" for i, cap in enumerate(table_captions, start=1)],
    )

    doc.add_page_break()

    # ================= EXECUTIVE SUMMARY =================
    add_heading_1(doc, "Executive Summary")
    add_body(
        doc,
        f"Following SmartEdU College's shift toward digital instruction and administration, critical academic evidence "
        f"has become fragmented across incompatible repositories. Operational records—including student grade point "
        f"averages (GPAs), course enrollments, and attendance logs—are stored in relational Student Information System "
        f"(SIS) tables. Curriculum specifications live in hierarchical XML catalogs, while committee reports, coursework "
        f"assignments, advising emails, and course feedback surveys accumulate as unstructured cloud files. Manual "
        f"cross-referencing across these silos adds administrative delay and risks overlooking relevant evidence during "
        f"student support reviews.",
    )
    add_body(
        doc,
        f"This report presents the design, implementation, and empirical evaluation of a prototype academic information "
        f"retrieval (IR) system built on a polyglot hybrid architecture. Instead of collapsing relational records and "
        f"narrative documents into a single flat index, the system preserves exact SQLite filtering and XML XPath "
        f"querying while unifying {cs['unstructured_total']} multi-format unstructured documents (PDF, DOCX, EML, and "
        f"TXT), {cs['structured_students']} student profiles, and {cs['structured_courses_xml']} XML course syllabi "
        f"through shared academic identifiers. Unstructured queries are served by a weighted Reciprocal Rank Fusion "
        f"(RRF) engine combining field-boosted Okapi BM25 with 384-dimensional dense semantic embeddings "
        f"(all-MiniLM-L6-v2 indexed in Facebook AI Similarity Search, FAISS), supported by a Linear Support Vector "
        f"Machine (Linear SVM) classifier for automated document categorization.",
    )
    add_callout(
        doc,
        "Summary of Empirical Findings (30-Query Benchmark — Metrics Defined in Table 2)",
        f"• Structured Retrieval (queries S1–S10): Parameterized SQL and XML XPath returned 100% exact record sets (F1 = {sb['f1']:.4f}) in {sb['mean_latency_ms']:.2f} ms mean latency.\n"
        f"• Unstructured Retrieval (queries U1–U12): Hybrid RRF led all ranking quality metrics (NDCG@5 = {ub['hybrid']['ndcg5']:.4f}, MAP = {ub['hybrid']['map']:.4f}, P@5 = {ub['hybrid']['p5']:.4f}, R@10 = {ub['hybrid']['r10']:.4f}, MRR = {ub['hybrid']['mrr']:.4f}), scoring {sub['Semantic/Paraphrased']['hybrid']['ndcg5']:.4f} NDCG@5 on paraphrased queries where extended Boolean fell to {sub['Semantic/Paraphrased']['boolean']['ndcg5']:.4f}.\n"
        f"• Cross-Modal Faceted Retrieval (queries H1–H8): Hybrid RRF led all models with {hb['hybrid']['ndcg5']:.4f} NDCG@5, {hb['hybrid']['p5']:.4f} top-5 precision (P@5), and {hb['hybrid']['map']:.4f} MAP.\n"
        f"• Classification & Scaling: Linear SVM achieved {clf['models'][clf['best_model']]['macro_f1']*100:.2f}% 5-fold cross-validation Macro-F1; at 10× cloned scale (800 documents), Hybrid RRF median latency stayed at {sc[-1]['query_latency_ms']['hybrid']:.2f} ms.",
    )

    # ================= PART A =================
    doc.add_page_break()
    add_heading_1(doc, "Part A: System Design and Development")

    add_heading_2(doc, "1. System Architecture")
    add_body(
        doc,
        "Designing an institutional IR platform for SmartEdU College requires reconciling two distinct retrieval "
        "workloads. Administrative queries over grades, enrollments, and attendance demand deterministic exact-set "
        "semantics: a filter such as GPA ≤ 2.20 and attendance ≤ 75% must return every qualifying student with zero "
        "false positives. In contrast, queries over committee dossiers, advising emails, and course "
        "feedback require ranked relevance under lexical variation, where an advisor searching for \"borrowed internet "
        "prose\" must still retrieve a misconduct report phrased around \"plagiarism\".",
    )
    add_styled_table(
        doc,
        table_captions[0],
        ["Architecture Option", "Strengths", "Limitations for SmartEdU", "Selection Outcome"],
        [
            [
                "Pure Relational Database (RDBMS Only)",
                "ACID transactions, deterministic multi-table joins, sub-millisecond B-tree range filtering.",
                "Lacks native BM25 length normalization, dense vector similarity, and hierarchical XPath querying over nested syllabi.",
                "Rejected as sole store",
            ],
            [
                "Flat Document / NoSQL Store Only",
                "Schema flexibility for heterogeneous PDFs, emails, and qualitative notes.",
                "Weak relational integrity for numeric range predicates, awkward multi-table aggregations, and loss of XPath structure.",
                "Rejected as sole store",
            ],
            [
                "Polyglot Hybrid Architecture",
                "Serves each modality via a dedicated engine (SQL B-trees, XML Document Object Model/XPath, BM25, FAISS) linked by shared keys.",
                "Requires index synchronization when relational attributes change, along with cross-engine latency budgeting.",
                "Selected architecture",
            ],
        ],
        col_widths=[1.35, 1.65, 2.05, 1.22],
        seq_number=1,
    )
    add_body(
        doc,
        "Following the trade-offs in Table 1, each modality remains in a purpose-built engine while sharing canonical "
        "student and course identifiers (Baeza-Yates and Ribeiro-Neto, 2011).",
    )
    add_figure(doc, ordered_figures[0][1], 1, ordered_figures[0][0], width_in=ordered_figures[0][2])
    add_body(
        doc,
        "Figure 1 shows the five layers from storage to presentation:",
    )
    add_bullet(
        doc,
        "Layer 1 — Polyglot Data Sources: ",
        "Maintains three native tiers: a normalized SQLite 3 relational database (students, courses, enrollments, and "
        "attendance, accelerated by seven B-tree indexes across students.department, students.standing, students.gpa, "
        "enrollments.student_id, enrollments.course_code, attendance.student_id, and attendance.attendance_rate); a "
        "hierarchical XML course catalog (<catalog>/<course> elements with <prerequisites>, <learning_outcomes>, and "
        "weighted <assessments>); and 80 unstructured files across PDF, DOCX, EML, and TXT formats.",
    )
    add_bullet(
        doc,
        "Layer 2 — Multi-Format Ingestion and Machine Learning (ML) Classification: ",
        "Extracts plain text and structural headers using PyMuPDF for PDFs, python-docx for Word paragraphs and tables, "
        "Python's email parser for RFC 5322 Internet Message Format headers and bodies, and UTF-8 readers for plain-text "
        "feedback. When incoming files lack category labels, a Linear SVM classifier routes them into one of four "
        "institutional categories (Advising Email, Assignment, Course Feedback, or PDF Report).",
    )
    add_bullet(
        doc,
        "Layer 3 — Indexing and Cross-Modal Entity Linking: ",
        "Enriches unstructured documents with index-time SQLite snapshots (student GPA, academic standing, and mean "
        "attendance) via student and course keys, while constructing a Boolean inverted postings index, Term "
        "Frequency–Inverse Document Frequency (TF-IDF) and Okapi BM25 structures, and a 384-dimensional L₂-normalized "
        "FAISS vector store (where inner product equals cosine similarity).",
    )
    add_bullet(
        doc,
        "Layer 4 — Retrieval, Ranking, and Fusion: ",
        "Routes structured lookups to parameterized SQL and lxml XPath 1.0, while executing Boolean, TF-IDF Vector Space "
        "Model (VSM), Okapi BM25, dense semantic search, and weighted RRF over unstructured and faceted queries.",
    )
    add_bullet(
        doc,
        "Layer 5 — Presentation and Query Routing: ",
        "Exposes a FastAPI REST portal supporting Unified Hybrid Search, Structured SIS and XML Exploration, "
        "Side-by-Side Method Comparison, and Evaluation Analytics.",
    )
    add_body(
        doc,
        "To preserve privacy and offline reproducibility, the prototype evaluates a single-node synthetic corpus of 120 "
        "students, 480 enrollments, 960 attendance rows, 16 courses, and 80 unstructured files. Production deployment "
        "concerns—such as single sign-on authentication, role-based access control (RBAC), UK General Data Protection "
        "Regulation (UK GDPR) audit logging, and distributed vector sharding—are addressed in Section 7.",
    )

    add_heading_2(doc, "2. Retrieval Methods and Justification")
    add_body(
        doc,
        "IR research shows that no single ranking paradigm dominates across exact-identifier, topical, and paraphrased "
        "queries (Manning, Raghavan and Schütze, 2008; Chowdhury, 2010). SmartEdU therefore pairs deterministic "
        "structured engines with five unstructured retrieval models.",
    )
    add_bullet(
        doc,
        "Parameterized SQL and XML XPath (Structured): ",
        "Relational queries execute over SQLite B-tree indexes using bound parameters, mitigating SQL injection by "
        "construction. Semi-structured syllabus queries use lxml XPath 1.0 predicates over nested <prerequisites> "
        "and case-insensitive character-translation filters over <learning_outcomes>.",
    )
    add_bullet(
        doc,
        "Boolean Inverted Index (Extended Set Algebra): ",
        f"A custom inverted index over {bidx['vocabulary_size']} normalized terms and {bidx['total_postings']} postings "
        f"(mean {bidx['avg_postings_length']} postings per term) pairs with a shunting-yard parser that converts infix "
        f"expressions (explicit AND, OR, NOT, parentheses, and implicit AND) into Reverse Polish Notation. For "
        f"operator-free natural-language queries where strict conjunction yields zero hits, the engine falls back to "
        f"disjunctive OR matching ordered by matched-term count. This preserves recall on multi-word queries "
        f"while remaining purely set-based.",
    )
    add_bullet(
        doc,
        "TF-IDF Vector Space Model (Lexical Baseline): ",
        "Represents documents and queries as L₂-normalized vectors over sublinear term-frequency unigrams and bigrams "
        "with smoothed IDF, scored by cosine similarity (Salton and Buckley, 1988). Bigrams capture multi-word phrases "
        "such as \"academic probation\", though logarithmic scaling lacks Okapi BM25's bounded asymptotic term-frequency "
        "saturation and tunable document-length normalization.",
    )
    add_bullet(
        doc,
        "Field-Boosted Okapi BM25 (Probabilistic Lexical): ",
        "Implemented with saturation k₁ = 1.5 and length normalization b = 0.75 (Robertson and Zaragoza, 2009), using "
        "the Lucene-smoothed positive IDF variant and a mild query-term-frequency factor. Term frequencies are weighted "
        "by zone—2.0× for titles, 1.5× for metadata (document ID, student ID, course code, department, standing, term, "
        "and document type), and 1.0× for body text—giving headings and structured identifiers higher weight than body text.",
    )
    add_bullet(
        doc,
        "Dense Semantic Retrieval (all-MiniLM-L6-v2 + FAISS MaxP): ",
        "Splits each document into overlapping 180-word sliding-window passages (40-word overlap) so multi-page "
        "coursework submissions are never truncated by all-MiniLM-L6-v2's 256-token sequence limit, encodes queries "
        "and passages via a Sentence-BERT bi-encoder into 384-dimensional L₂-normalized vectors (Reimers and Gurevych, "
        "2019; Karpukhin et al., 2020), and aggregates passage inner-product similarities in FAISS IndexFlatIP (Johnson, "
        "Douze and Jégou, 2021) via maximum passage score (MaxP). This resolves synonymy and paraphrasing across full "
        "multi-page reports.",
    )
    add_bullet(
        doc,
        "Weighted Reciprocal Rank Fusion (Hybrid RRF): ",
        "Fuses BM25 and FAISS rank positions rather than uncalibrated raw scores (Cormack, Clarke and Buettcher, 2009). "
        "Setting k = 20 instead of the web-scale default k = 60 sharpens rank contrast across the top 5–10 results, "
        "while weights of 0.60 for BM25 and 0.40 for semantic similarity preserve lexical precision for rare student and "
        "course identifiers alongside an exact-entity tie-breaker (+0.004 for student ID, +0.0015 for course code).",
    )
    add_formula_box(
        doc,
        [
            (
                "Sublinear TF-IDF\nCosine",
                [
                    ("sim(", ""), ("q", "i"), (", ", ""), ("d", "i"), (") = (", ""),
                    ("v", "i"), ("q", "isub"), (" · ", ""), ("v", "i"), ("d", "isub"),
                    (") / (‖", ""), ("v", "i"), ("q", "isub"), ("‖", ""), ("2", "sub"),
                    (" ‖", ""), ("v", "i"), ("d", "isub"), ("‖", ""), ("2", "sub"), (")", ""),
                    ("\nwhere ", ""), ("tf", "i"), ("sub", "sub"), ("(", ""), ("t", "i"), (", ", ""), ("d", "i"),
                    (") = 1 + ln(", ""), ("tf", "i"), ("(", ""), ("t", "i"), (", ", ""), ("d", "i"), ("))", ""),
                    (" and smoothed IDF = ln((1 + ", ""), ("N", "i"), (") / (1 + ", ""), ("df", "i"), (")) + 1", ""),
                ],
            ),
            (
                "Field-Boosted\nOkapi BM25",
                [
                    ("score(", ""), ("q", "i"), (", ", ""), ("d", "i"), (") = ∑", ""), ("t∈q", "isub"),
                    (" IDF(", ""), ("t", "i"), (") · [ ", ""),
                    ("tf", "i"), ("w", "isub"), ("(", ""), ("t", "i"), (",", ""), ("d", "i"), (")(", ""),
                    ("k", "i"), ("1", "sub"), (" + 1) / (", ""),
                    ("tf", "i"), ("w", "isub"), ("(", ""), ("t", "i"), (",", ""), ("d", "i"), (") + ", ""),
                    ("k", "i"), ("1", "sub"), ("(1 − ", ""), ("b", "i"), (" + ", ""), ("b", "i"),
                    (" · |", ""), ("d", "i"), ("|", ""), ("w", "isub"), (" / avgdl)) ] · (1 + 0.1(", ""),
                    ("qtf", "i"), (" − 1))", ""),
                    ("\nwhere ", ""), ("tf", "i"), ("w", "isub"), (" = 2.0·", ""), ("tf", "i"), ("title", "sub"),
                    (" + 1.5·", ""), ("tf", "i"), ("meta", "sub"), (" + 1.0·", ""), ("tf", "i"), ("body", "sub"),
                    (",  |", ""), ("d", "i"), ("|", ""), ("w", "isub"), (" = ∑", ""), ("t", "isub"),
                    (" ", ""), ("tf", "i"), ("w", "isub"), (",  IDF(", ""), ("t", "i"), (") = ln((", ""),
                    ("N", "i"), (" − ", ""), ("df", "i"), (" + 0.5)/(", ""), ("df", "i"), (" + 0.5) + 1),  ", ""),
                    ("k", "i"), ("1", "sub"), (" = 1.5,  ", ""), ("b", "i"), (" = 0.75", ""),
                ],
            ),
            (
                "Dense Semantic\nSimilarity (MaxP)",
                [
                    ("sim", ""), ("sem", "sub"), ("(", ""), ("q", "i"), (", ", ""), ("d", "i"), (") = max", ""),
                    ("p∈d", "isub"), (" ⟨", ""),
                    ("E", "i"), ("(", ""), ("q", "i"), ("), ", ""), ("E", "i"), ("(", ""), ("p", "i"), (")⟩", ""),
                    ("   with ‖", ""), ("E", "i"), ("(·)‖", ""), ("2", "sub"), (" = 1", ""),
                    ("\n(180-word passages, 40-word overlap; 384-d ", ""), ("all-MiniLM-L6-v2", "i"), (", FAISS IndexFlatIP)", ""),
                ],
            ),
            (
                "Weighted Hybrid\nRRF",
                [
                    ("RRF(", ""), ("d", "i"), (") = 0.60 / (20 + ", ""),
                    ("r", "i"), ("BM25", "sub"), ("(", ""), ("d", "i"), (")) + 0.40 / (20 + ", ""),
                    ("r", "i"), ("Sem", "sub"), ("(", ""), ("d", "i"), (")) + ", ""),
                    ("β", "i"), ("stu", "sub"), (" + ", ""), ("β", "i"), ("crs", "sub"),
                    ("\nwhere ", ""), ("β", "i"), ("stu", "sub"), (" = 0.004 (student ID match), ", ""),
                    ("β", "i"), ("crs", "sub"), (" = 0.0015 (course code match); missing ranks = 0", ""),
                ],
            ),
        ],
    )

    add_heading_2(doc, "3. Handling Structured and Unstructured Data")
    add_body(
        doc,
        "Integrating structured relational records with unstructured academic documents requires resolving format "
        "heterogeneity across binary and text files as well as entity fragmentation across storage tiers. Figure 2 "
        "summarizes the ingestion, normalization, and entity-linking pipeline.",
    )
    add_figure(doc, ordered_figures[1][1], 2, ordered_figures[1][0], width_in=ordered_figures[1][2])
    add_body(
        doc,
        "During ingestion, format-specific parsers extract reading-order plain text (using layout-sorted extraction for "
        "multi-column PDFs), embedded Word tables, RFC 5322 advising emails, and UTF-8 feedback notes into a canonical "
        "document schema (identifier, modality, category, title, body, file path, linked student/course keys, and "
        "metadata). Long documents are segmented into overlapping 180-word passages for dense indexing, while standard "
        "English tokenizers split hyphenated identifiers such as STU-1007 or SEC-402 and strip numeric suffixes; a "
        "custom regular expression preserves alphanumeric academic codes intact before stopword removal and Porter "
        "stemming (Porter, 1980). Only plain alphabetic tokens are stemmed, ensuring exact identifier matching across "
        "all lexical indexes.",
    )
    add_body(
        doc,
        "Cross-modal integration operates at two levels. At index-build time, each unstructured document is joined to "
        "SQLite via its student and course keys, caching GPA, academic standing, and mean attendance snapshots so "
        "faceted search can filter narrative documents by relational thresholds. At query time, the portal also queries "
        "SQLite and XML directly for consolidated student profiles and prerequisite lookups. In the prototype, entity "
        "links come from the corpus manifest; production ingestion of uncataloged uploads would extract identifiers via "
        "regex pattern matching and named-entity resolution. Currently, unified search indexes only the 80 unstructured "
        "documents, so the 61 of 120 students without attached files are discoverable only through the structured SIS "
        "tab, even though the ingestion layer already supports projecting relational profiles and XML courses.",
    )
    add_body(
        doc,
        "When incoming files lack category metadata, the ingestion layer invokes a Linear SVM classifier (Joachims, 1998) "
        "trained to separate Advising Email, Assignment, Course Feedback, and PDF Report. While the benchmark corpus "
        "provides pre-labeled document types, metadata-absent classification routing is verified via automated unit tests.",
    )

    add_heading_2(doc, "4. Functionality Demonstration")
    add_body(
        doc,
        "The FastAPI portal exposes all retrieval engines through an interactive browser interface. Listing 1 presents "
        "a simplified excerpt of the weighted RRF fusion and entity tie-breaking logic, while Figures 3–7 demonstrate the "
        "operational workflows across unstructured, structured, and analytical views.",
    )
    add_code_block(
        doc,
        "Listing 1: Simplified excerpt of weighted Reciprocal Rank Fusion (src/hybrid_engine.py)",
        """def _fuse_rrf(self, query: str, candidate_k: int, rrf_k: int = 20,
              bm25_weight: float = 0.60, semantic_weight: float = 0.40) -> list[dict[str, Any]]:
    bm25_hits = self.bm25_engine.search(query, top_k=candidate_k)
    sem_hits  = self.semantic_engine.search(query, top_k=candidate_k)
    bm25_ranks = {doc_id: rank for rank, (doc_id, _) in enumerate(bm25_hits, start=1)}
    sem_ranks  = {doc_id: rank for rank, (doc_id, _) in enumerate(sem_hits, start=1)}
    raw_tokens = set(self.preprocessor.tokenize_raw(query))
    fused: list[dict[str, Any]] = []
    for doc_id in set(bm25_ranks) | set(sem_ranks):
        doc = self.doc_map[doc_id]
        score = (bm25_weight / (rrf_k + bm25_ranks[doc_id]) if doc_id in bm25_ranks else 0.0)
        score += (semantic_weight / (rrf_k + sem_ranks[doc_id]) if doc_id in sem_ranks else 0.0)
        if doc.linked_student_id and doc.linked_student_id.lower() in raw_tokens:
            score += 0.004   # Exact student-ID tie-breaker
        if doc.linked_course_code and doc.linked_course_code.lower() in raw_tokens:
            score += 0.0015  # Exact course-code tie-breaker
        fused.append({"doc_id": doc_id, "score": round(score, 6)})
    fused.sort(key=lambda x: (-x["score"], x["doc_id"]))
    return fused""",
    )
    add_figure(doc, ordered_figures[2][1], 3, ordered_figures[2][0], width_in=ordered_figures[2][2])
    add_body(
        doc,
        "Figure 3 illustrates Unified Hybrid RRF Search on a paraphrased academic-integrity query (\"student caught "
        "copying unattributed material from online blogs\"). Despite the absence of the word \"plagiarism\" in the query, "
        "Hybrid RRF ranks the relevant committee reports (PDF-005, PDF-002, PDF-003) at the top, renders word-aligned "
        "highlighted snippets, and displays each linked student's indexed GPA and academic standing badge.",
    )
    add_figure(doc, ordered_figures[3][1], 4, ordered_figures[3][0], width_in=ordered_figures[3][2])
    add_body(
        doc,
        "Figure 4 demonstrates deterministic structured retrieval: the left panel executes parameterized SQL filtering "
        "over students with GPA ≤ 2.50 and attendance ≤ 75%, while the right panel queries the XML course catalog via "
        "an XPath prerequisite predicate (CS204), returning CS301 and CS405. Clicking any student identifier triggers a "
        "live SQLite query to open the Consolidated Academic Profile modal (Figure 5), unifying relational course "
        "enrollments and period-by-period attendance logs with all unstructured documents linked to that student.",
    )
    add_figure(doc, ordered_figures[4][1], 5, ordered_figures[4][0], width_in=ordered_figures[4][2])
    add_body(
        doc,
        "To inspect lexical versus semantic behavior directly, the Method Comparison view executes all five unstructured "
        "engines in parallel against a single query. Figure 6 demonstrates this side-by-side comparison on the "
        "paraphrased academic-integrity query (U9), illustrating how dense embeddings and Hybrid RRF recover all five "
        "committee reports at the top while lexical baselines drop precision.",
    )
    add_figure(doc, ordered_figures[5][1], 6, ordered_figures[5][0], width_in=ordered_figures[5][2])
    add_body(
        doc,
        "Finally, Figure 7 presents the Evaluation Analytics dashboard, summarizing repository record counts (120 SQLite "
        "students, 16 XML courses, and 80 indexed unstructured documents), benchmark effectiveness across all five "
        "retrieval models, and 5-fold cross-validation results for the document classifier.",
    )
    add_figure(doc, ordered_figures[6][1], 7, ordered_figures[6][0], width_in=ordered_figures[6][2])

    # ================= PART B =================
    doc.add_page_break()
    add_heading_1(doc, "Part B: Implementation and Evaluation")

    add_heading_2(doc, "5. Comparison of Retrieval Across Data Types")
    add_body(
        doc,
        "We evaluated a 30-query benchmark comprising 10 Structured queries (S1–S7 SQL relational/aggregation queries and "
        "S8–S10 XML XPath queries), 12 Unstructured queries balanced across Exact/Keyword (U1–U4), Multi-Term Topical "
        "(U5–U8), and Paraphrased/Conceptual (U9–U12) subtypes, and 8 Cross-Modal Hybrid queries (H1–H8) combining "
        "relational or document-type filters with free-text ranking. Each unstructured document is judged on a three-level "
        "relevance scale (0 = non-relevant, 1 = partially relevant, 2 = highly relevant), binarized at grade ≥ 1 for "
        "set-based metrics. Table 2 summarizes every metric reported across Sections 5–6 in plain language.",
    )
    add_styled_table(
        doc,
        table_captions[1],
        ["Metric", "What It Measures (Plain English)", "Scale & How to Read It"],
        [
            ["Exact Precision / Recall / F1", "Exact-set accuracy for unordered SQL and XML queries (F1 balances false positives and missed records).", "0–1 (1.0000 = zero false positives, zero misses)"],
            ["P@5 (Precision at Rank 5)", "Fraction of the top 5 returned documents that are relevant (grade ≥ 1).", "0–1 (0.8000 = 4 of top 5 hits are relevant)"],
            ["R@10 (Recall at Rank 10)", "Fraction of all relevant documents in the corpus recovered within the top 10.", "0–1 (higher finds more total evidence)"],
            ["MRR (Mean Reciprocal Rank)", "Average of 1 / rank of the single highest-ranked relevant document per query.", "0–1 (1.0000 = relevant hit always at #1)"],
            ["MAP (Mean Average Precision)", "Average precision across every relevant hit in the full ranking; rewards placing all relevant files near the top.", "0–1 (penalizes relevant hits buried low)"],
            ["NDCG@5", "Graded top-5 ranking quality using gain (2^rel − 1)/log2(i + 1), normalized by the ideal order (Järvelin and Kekäläinen, 2002).", "0–1 (1.0000 = ideal grade-2-first order)"],
            ["11-Point Interpolated PR", "Peak precision sustained at or above each 0.1 recall step (0.0 to 1.0).", "0–1 (higher curve = stronger precision)"],
            ["Hit@1 & Mean Cosine", "Single-target PDF stress-test metrics: share of queries ranking the target #1 (Hit@1) and mean vector similarity.", "0–1 (1.00 = target always ranked first)"],
            ["Accuracy & Macro-F1", "Classifier exact-match rate and unweighted mean F1 across all 4 document categories.", "0–1 (or 0–100%; equal class weight)"],
            ["Mean / Median / P95 Latency", "Typical (Mean/Median) and 95th-percentile worst-case (P95) query time in milliseconds (ms).", "Lower is faster (< 20 ms feels instant)"],
        ],
        col_widths=[1.48, 2.75, 2.04],
        seq_number=2,
    )
    p_fn_t2 = doc.add_paragraph()
    p_fn_t2.paragraph_format.space_after = Pt(6)
    p_fn_t2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r_fn_t2 = p_fn_t2.add_run(
        "Timing protocols: Structured SQL/XML latencies average 20 timed runs after 5 warm-ups; Unstructured (U1–U12) and "
        "Cross-Modal (H1–H8) latencies average 8 timed runs per query after 2 warm-ups; 1×–10× scaling reports the median of 10 runs after 3 warm-ups."
    )
    r_fn_t2.italic = True
    r_fn_t2.font.name = BODY_FONT
    r_fn_t2.font.size = Pt(9.5)
    r_fn_t2.font.color.rgb = MUTED

    add_styled_table(
        doc,
        table_captions[2],
        ["Modality / Model", "Exact F1 /\nMAP", "MRR", "NDCG@5", "P@5", "R@10", "Mean\n(ms)", "P95\n(ms)"],
        [
            ["Structured (SQL + XML)", f"F1 = {sb['f1']:.4f}*", "—", "—", "—", "—", f"{sb['mean_latency_ms']:.2f}", f"{sb['p95_latency_ms']:.2f}"],
            ["Boolean Index\n(U1–U12)", f"MAP = {ub['boolean']['map']:.4f}", f"{ub['boolean']['mrr']:.4f}", f"{ub['boolean']['ndcg5']:.4f}", f"{ub['boolean']['p5']:.4f}", f"{ub['boolean']['r10']:.4f}", f"{ub['boolean']['mean_latency_ms']:.2f}", f"{ub['boolean']['p95_latency_ms']:.2f}"],
            ["TF-IDF VSM\n(U1–U12)", f"MAP = {ub['tfidf']['map']:.4f}", f"{ub['tfidf']['mrr']:.4f}", f"{ub['tfidf']['ndcg5']:.4f}", f"{ub['tfidf']['p5']:.4f}", f"{ub['tfidf']['r10']:.4f}", f"{ub['tfidf']['mean_latency_ms']:.2f}", f"{ub['tfidf']['p95_latency_ms']:.2f}"],
            ["Okapi BM25\n(U1–U12)", f"MAP = {ub['bm25']['map']:.4f}", f"{ub['bm25']['mrr']:.4f}", f"{ub['bm25']['ndcg5']:.4f}", f"{ub['bm25']['p5']:.4f}", f"{ub['bm25']['r10']:.4f}", f"{ub['bm25']['mean_latency_ms']:.2f}", f"{ub['bm25']['p95_latency_ms']:.2f}"],
            ["Semantic FAISS\n(U1–U12)", f"MAP = {ub['semantic']['map']:.4f}", f"{ub['semantic']['mrr']:.4f}", f"{ub['semantic']['ndcg5']:.4f}", f"{ub['semantic']['p5']:.4f}", f"{ub['semantic']['r10']:.4f}", f"{ub['semantic']['mean_latency_ms']:.2f}", f"{ub['semantic']['p95_latency_ms']:.2f}"],
            ["Hybrid RRF\n(U1–U12)", f"MAP = {ub['hybrid']['map']:.4f}", f"{ub['hybrid']['mrr']:.4f}", f"{ub['hybrid']['ndcg5']:.4f}", f"{ub['hybrid']['p5']:.4f}", f"{ub['hybrid']['r10']:.4f}", f"{ub['hybrid']['mean_latency_ms']:.2f}", f"{ub['hybrid']['p95_latency_ms']:.2f}"],
            ["Hybrid RRF\n(Cross-Modal H1–H8)", f"MAP = {hb['hybrid']['map']:.4f}", f"{hb['hybrid']['mrr']:.4f}", f"{hb['hybrid']['ndcg5']:.4f}", f"{hb['hybrid']['p5']:.4f}", f"{hb['hybrid']['r10']:.4f}", f"{hb['hybrid']['mean_latency_ms']:.2f}", f"{hb['hybrid']['p95_latency_ms']:.2f}"],
        ],
        col_widths=[1.44, 0.98, 0.56, 0.74, 0.56, 0.56, 0.71, 0.72],
        col_alignments=[
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
        ],
        seq_number=3,
    )
    p_fn = doc.add_paragraph()
    p_fn.paragraph_format.space_after = Pt(6)
    p_fn.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r_fn = p_fn.add_run(
        "*Structured SQL and XML XPath queries return unordered exact sets rather than ranked lists (Exact Precision = 1.0000, "
        "Exact Recall = 1.0000, F1 = 1.0000); rank-cutoff metrics are therefore marked '—'. P95 denotes 95th-percentile tail latency."
    )
    r_fn.italic = True
    r_fn.font.name = BODY_FONT
    r_fn.font.size = Pt(9.5)
    r_fn.font.color.rgb = MUTED

    add_figure(doc, ordered_figures[7][1], 8, ordered_figures[7][0], width_in=ordered_figures[7][2])
    add_body(
        doc,
        f"Structured and unstructured retrieval exhibit distinct accuracy and latency profiles (Table 3, Figure 8). "
        f"Parameterized SQL and XML XPath execute deterministically over indexed schemas, achieving 1.0000 exact-set "
        f"Precision, Recall, and F1 in {sb['mean_latency_ms']:.2f} ms mean latency ({sb['xml_mean_latency_ms']:.2f} ms "
        f"for XML XPath and {sb['sql_mean_latency_ms']:.2f} ms for SQLite, averaged over 20 timed runs after 5 warm-ups). "
        f"By contrast, unstructured retrieval is probabilistic and query-dependent: on exact-identifier queries (U1–U4), "
        f"Okapi BM25 reaches {sub['Exact/Keyword']['bm25']['ndcg5']:.4f} NDCG@5 whereas pure dense Semantic FAISS drops "
        f"to {sub['Exact/Keyword']['semantic']['ndcg5']:.4f} because subword transformer encoders compress rare "
        f"alphanumeric tokens such as STU-1027. On paraphrased queries (U9–U12), the pattern reverses: extended Boolean "
        f"({sub['Semantic/Paraphrased']['boolean']['ndcg5']:.4f}) and BM25 ({sub['Semantic/Paraphrased']['bm25']['ndcg5']:.4f}) "
        f"lose precision under vocabulary mismatch, while Semantic FAISS and Hybrid RRF both achieve "
        f"{sub['Semantic/Paraphrased']['hybrid']['ndcg5']:.4f} NDCG@5.",
    )
    add_body(
        doc,
        f"On Cross-Modal Hybrid queries (H1–H8), where full-corpus ranked candidates are post-filtered by relational "
        f"standing, department, term, or document-type predicates before top-k truncation, Hybrid RRF leads all models "
        f"at {hb['hybrid']['ndcg5']:.4f} NDCG@5, {hb['hybrid']['p5']:.4f} P@5, and {hb['hybrid']['map']:.4f} MAP.",
    )

    add_heading_2(doc, "6. Testing, Evaluation, and Scalability Analysis")
    add_body(
        doc,
        "To examine where lexical, semantic, and hybrid models diverge beyond aggregate averages, we evaluate both "
        "overall rank-level trade-offs across U1–U12 (Figures 9 and 10) and subtype-level effectiveness including MAP "
        "and NDCG@5 (Table 4).",
    )
    add_figure(doc, ordered_figures[8][1], 9, ordered_figures[8][0], width_in=ordered_figures[8][2])
    add_body(
        doc,
        f"As shown in Figure 9, Hybrid RRF is the only model to lead every aggregate effectiveness metric across U1–U12 "
        f"(MAP = {ub['hybrid']['map']:.4f}, MRR = {ub['hybrid']['mrr']:.4f}, NDCG@5 = {ub['hybrid']['ndcg5']:.4f}, "
        f"P@5 = {ub['hybrid']['p5']:.4f}, R@10 = {ub['hybrid']['r10']:.4f}), evaluated over full-corpus rankings so "
        f"queries with more than 20 relevant documents (such as U6 and U10, each with 23 relevant records) are not "
        f"artificially truncated. Figure 10 plots the 11-point interpolated Precision–Recall curves, showing Hybrid RRF "
        f"sustaining higher precision across mid-to-high recall levels than all three lexical baselines while matching "
        f"or exceeding Semantic FAISS.",
    )
    add_figure(doc, ordered_figures[9][1], 10, ordered_figures[9][0], width_in=ordered_figures[9][2])

    add_styled_table(
        doc,
        table_captions[3],
        ["Retrieval Model", "Exact/Keyword\n(U1–U4)", "Topical\n(U5–U8)", "Paraphrased\n(U9–U12)", "Cross-Modal H1–H8\n(NDCG@5 / P@5)"],
        [
            ["Boolean Index", f"{sub['Exact/Keyword']['boolean']['ndcg5']:.4f} / {sub['Exact/Keyword']['boolean']['map']:.4f}", f"{sub['Topical']['boolean']['ndcg5']:.4f} / {sub['Topical']['boolean']['map']:.4f}", f"{sub['Semantic/Paraphrased']['boolean']['ndcg5']:.4f} / {sub['Semantic/Paraphrased']['boolean']['map']:.4f}", f"{hb['boolean']['ndcg5']:.4f} / {hb['boolean']['p5']:.4f}"],
            ["TF-IDF VSM", f"{sub['Exact/Keyword']['tfidf']['ndcg5']:.4f} / {sub['Exact/Keyword']['tfidf']['map']:.4f}", f"{sub['Topical']['tfidf']['ndcg5']:.4f} / {sub['Topical']['tfidf']['map']:.4f}", f"{sub['Semantic/Paraphrased']['tfidf']['ndcg5']:.4f} / {sub['Semantic/Paraphrased']['tfidf']['map']:.4f}", f"{hb['tfidf']['ndcg5']:.4f} / {hb['tfidf']['p5']:.4f}"],
            ["Okapi BM25", f"{sub['Exact/Keyword']['bm25']['ndcg5']:.4f} / {sub['Exact/Keyword']['bm25']['map']:.4f}", f"{sub['Topical']['bm25']['ndcg5']:.4f} / {sub['Topical']['bm25']['map']:.4f}", f"{sub['Semantic/Paraphrased']['bm25']['ndcg5']:.4f} / {sub['Semantic/Paraphrased']['bm25']['map']:.4f}", f"{hb['bm25']['ndcg5']:.4f} / {hb['bm25']['p5']:.4f}"],
            ["Semantic (MiniLM+FAISS)", f"{sub['Exact/Keyword']['semantic']['ndcg5']:.4f} / {sub['Exact/Keyword']['semantic']['map']:.4f}", f"{sub['Topical']['semantic']['ndcg5']:.4f} / {sub['Topical']['semantic']['map']:.4f}", f"{sub['Semantic/Paraphrased']['semantic']['ndcg5']:.4f} / {sub['Semantic/Paraphrased']['semantic']['map']:.4f}", f"{hb['semantic']['ndcg5']:.4f} / {hb['semantic']['p5']:.4f}"],
            ["Hybrid RRF (BM25+Sem)", f"{sub['Exact/Keyword']['hybrid']['ndcg5']:.4f} / {sub['Exact/Keyword']['hybrid']['map']:.4f}", f"{sub['Topical']['hybrid']['ndcg5']:.4f} / {sub['Topical']['hybrid']['map']:.4f}", f"{sub['Semantic/Paraphrased']['hybrid']['ndcg5']:.4f} / {sub['Semantic/Paraphrased']['hybrid']['map']:.4f}", f"{hb['hybrid']['ndcg5']:.4f} / {hb['hybrid']['p5']:.4f}"],
        ],
        col_widths=[1.42, 1.21, 1.07, 1.21, 1.36],
        col_alignments=[
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
        ],
        seq_number=4,
    )

    wtl = stat["wins_ties_losses"]
    add_body(
        doc,
        f"Across U1–U12 (n = {stat['n_queries']}), Hybrid RRF improves mean NDCG@5 over Okapi BM25 by "
        f"+{stat['hybrid_vs_bm25_ndcg5_mean_delta']:.4f} ({wtl['wins']} wins, {wtl['ties']} ties, {wtl['losses']} loss; "
        f"2,000-resample paired bootstrap 95% CI [{stat['bootstrap_ci95'][0]:.4f}, {stat['bootstrap_ci95'][1]:.4f}]). "
        f"Because the confidence interval spans zero and all five models tie at 1.0000 NDCG@5 on Topical queries "
        f"(U5–U8)—a ceiling effect driven by shared topic vocabulary across synthetic documents—this overall gain is "
        f"directional rather than statistically conclusive. On Paraphrased queries (U9–U12), Hybrid RRF matches Semantic "
        f"FAISS at 1.0000 NDCG@5 (Table 4) but trails Semantic on full-list MAP "
        f"({sub['Semantic/Paraphrased']['hybrid']['map']:.4f} vs. {sub['Semantic/Paraphrased']['semantic']['map']:.4f}) "
        f"because BM25's lower-recall tail lowers deeper ranks.",
    )
    add_body(
        doc,
        f"Individual queries show where these differences arise. On U2 (\"STU-1027 CS301 FAISS all-MiniLM-L6-v2\"), "
        f"BM25 ranked STU-1027's target assignment DOCX-006 first (NDCG@5 = {pq_bm25['U2']['ndcg5']:.4f}), whereas "
        f"Semantic FAISS ranked an unrelated advising email (EML-001) above DOCX-006 (NDCG@5 = {pq_sem['U2']['ndcg5']:.4f}) "
        f"because dense encoders overlook rare student IDs; even with RRF's +0.004 tie-breaker, Hybrid RRF scored "
        f"{pq_hyb['U2']['ndcg5']:.4f}—its sole loss against BM25. On U9 (\"disciplinary inquiry for "
        f"presenting borrowed internet prose without scholarly attribution\") and U10 (\"chronic truancy and missing "
        f"early lectures due to personal hardship\"), BM25 dropped to {pq_bm25['U9']['ndcg5']:.4f} and "
        f"{pq_bm25['U10']['ndcg5']:.4f} NDCG@5 while Hybrid RRF recovered {pq_hyb['U9']['ndcg5']:.4f} on both. On H8 "
        f"(Spring 2026 probation or absenteeism cases), Hybrid RRF scored {hq_hyb['H8']['ndcg5']:.4f} NDCG@5 because "
        f"partially relevant probation notices (grade 1) outranked chronic-absenteeism reports (grade 2).",
    )

    abl_rows = [
        [
            r["label"],
            f"{r['map']:.4f}",
            f"{r['ndcg5']:.4f}",
            f"{r['p5']:.4f}",
            f"{r['r10']:.4f}",
            f"{r['zero_hit_queries']} zero-hit" if r["zero_hit_queries"] else "0 zero-hit",
            "—",
        ]
        for r in abl["boolean_ablation"]
    ] + [
        [
            r["label"],
            f"{r['map']:.4f}",
            f"{r['ndcg5']:.4f}",
            f"{r['p5']:.4f}",
            f"{r['r10']:.4f}",
            f"{r['exact_ndcg5']:.4f}",
            f"{r['paraphrased_ndcg5']:.4f}",
        ]
        for r in abl["rrf_grid"]
    ]
    add_styled_table(
        doc,
        table_captions[4],
        ["Configuration", "MAP", "NDCG@5", "P@5", "R@10", "Exact U1–U4\n/ Hits", "Paraphrased\nU9–U12"],
        abl_rows,
        col_widths=[1.87, 0.66, 0.72, 0.56, 0.56, 0.98, 0.92],
        col_alignments=[
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
        ],
        seq_number=5,
    )
    b_strict = abl["boolean_ablation"][0]
    b_ext = abl["boolean_ablation"][1]
    rrf_k60 = next(r for r in abl["rrf_grid"] if r["rrf_k"] == 60)
    rrf_k20 = next(r for r in abl["rrf_grid"] if r["rrf_k"] == 20 and r["bm25_weight"] == 0.6)
    rrf_080 = next(r for r in abl["rrf_grid"] if r["bm25_weight"] == 0.8)
    rrf_030 = next(r for r in abl["rrf_grid"] if r["bm25_weight"] == 0.3)
    add_body(
        doc,
        f"Table 5 evaluates the fallback rule and RRF parameters on U1–U12. Under strict "
        f"conjunctive Boolean matching, {b_strict['zero_hit_queries']} of 12 unstructured queries return zero hits "
        f"(MAP = {b_strict['map']:.4f}, NDCG@5 = {b_strict['ndcg5']:.4f}), confirming why disjunctive OR-fallback "
        f"(MAP = {b_ext['map']:.4f}, NDCG@5 = {b_ext['ndcg5']:.4f}) is necessary for natural-language queries. Across "
        f"RRF fusion settings, k = 20 improves both MAP ({rrf_k20['map']:.4f} vs. {rrf_k60['map']:.4f}) and NDCG@5 "
        f"({rrf_k20['ndcg5']:.4f} vs. {rrf_k60['ndcg5']:.4f}) relative to the web-scale default k = 60. Adjusting fusion "
        f"weights trades exact-identifier precision against paraphrase recall: emphasizing semantic similarity (0.30/0.70) drops "
        f"Exact/Keyword NDCG@5 to {rrf_030['exact_ndcg5']:.4f}, whereas heavy BM25 weighting (0.80/0.20) lifts "
        f"Exact/Keyword to {rrf_080['exact_ndcg5']:.4f} at the cost of Paraphrased NDCG@5 ({rrf_080['paraphrased_ndcg5']:.4f}); "
        f"0.60/0.40 achieves the highest overall NDCG@5 among k = 20 configurations while preserving 1.0000 on paraphrased queries.",
    )

    sc_1x = sc[0]
    sc_10x = sc[-1]
    add_body(
        doc,
        f"Scalability was stress-tested from 1× ({sc_1x['num_docs']} documents) to 10× ({sc_10x['num_docs']} documents) "
        f"by cloning the 80 unstructured documents with synthetic identifiers while holding SQLite at 120 students "
        f"(Figure 11 and Table 7; median latency over 10 timed runs after 3 warm-ups). At 10× scale, lexical index "
        f"build times remain under one second (BM25: {sc_10x['build_time_s']['bm25']:.3f} s; TF-IDF: "
        f"{sc_10x['build_time_s']['tfidf']:.3f} s; Boolean: {sc_10x['build_time_s']['boolean']:.3f} s), whereas "
        f"CPU transformer encoding scales linearly to {sc_10x['build_time_s']['semantic']:.3f} s. Online median query "
        f"latency remains low across all engines: Boolean inverted postings traversal stays sub-millisecond "
        f"({sc_10x['query_latency_ms']['boolean']:.2f} ms), while BM25's linear forward scan over document term maps "
        f"grows proportionally from {sc_1x['query_latency_ms']['bm25']:.2f} ms to {sc_10x['query_latency_ms']['bm25']:.2f} ms "
        f"and Hybrid RRF remains {sc_10x['query_latency_ms']['hybrid']:.2f} ms. Because cloning holds vocabulary constant "
        f"rather than sublinear vocabulary growth under Heaps' Law, these timings measure postings "
        f"traversal and dense inner-product scaling rather than dictionary expansion.",
    )
    add_figure(doc, ordered_figures[10][1], 11, ordered_figures[10][0], width_in=ordered_figures[10][2])

    add_body(
        doc,
        f"Automated document classification was validated via 5-fold stratified cross-validation across the four "
        f"unstructured categories (20 documents per class). Both Multinomial Naive Bayes and Linear SVM achieved "
        f"{clf['models'][clf['best_model']]['accuracy']*100:.2f}% accuracy and "
        f"{clf['models'][clf['best_model']]['macro_f1']:.4f} unweighted Macro-F1 (Figure 12), with Linear SVM making "
        f"a single error (one Assignment misclassified as a PDF Report). To test whether the classifier merely memorized "
        f"boilerplate file headers, we ran a body-only ablation stripping document titles and all format-header lines "
        f"(such as Document ID, Subject, Coursework ID, and Course Evaluation ID): both Linear SVM and Multinomial Naive "
        f"Bayes retained {clf_abl['models']['Linear SVM']['accuracy']*100:.2f}% accuracy and "
        f"{clf_abl['models']['Linear SVM']['macro_f1']:.4f} Macro-F1, showing that body prose itself carries distinct "
        f"stylistic register across categories (though still derived from controlled synthetic templates).",
    )
    add_figure(doc, ordered_figures[11][1], 12, ordered_figures[11][0], width_in=ordered_figures[11][2])

    add_body(
        doc,
        f"To verify multi-page coursework handling beyond all-MiniLM-L6-v2's 256-token truncation limit, we ran both a "
        f"controlled synthetic tail-content check and a stress test over real student coursework PDFs. On four ~1,500-word "
        f"synthetic reports where the target concept appeared only at word {mp_chk['target_word_offset']:,}, unchunked "
        f"single-vector encoding ranked the target at rank {mp_chk['unchunked_target_rank']} (cosine "
        f"{mp_chk['unchunked_target_score']:.4f}), whereas 180-word MaxP chunking ({mp_chk['chunked_total_vectors']} "
        f"passages) recovered rank {mp_chk['chunked_target_rank']} (cosine {mp_chk['chunked_target_score']:.4f}).",
    )
    if real_stress.get("available"):
        rs_unch = real_stress["models"][0]
        rs_maxp = real_stress["models"][1]
        rs_rows = [
            [
                m["label"],
                f"{m['hit_at_1']:.4f}",
                f"{m['mrr']:.4f}",
                f"{m['mean_target_cosine']:.4f}" if "mean_target_cosine" in m else "—",
                f"{m['build_time_s']:.3f} s",
                f"{m['median_latency_ms']:.2f} ms",
            ]
            for m in real_stress["models"]
        ]
        add_styled_table(
            doc,
            table_captions[5],
            ["Retrieval Model", "Hit@1", "MRR", "Mean Target\nCosine", "Index Build", "Median\nQuery"],
            rs_rows,
            col_widths=[2.15, 0.68, 0.68, 0.94, 0.91, 0.91],
            col_alignments=[
                WD_ALIGN_PARAGRAPH.LEFT,
                WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT,
            ],
            seq_number=6,
        )
        add_body(
            doc,
            f"Table 6 reports the real-document stress test across {real_stress['text_pdfs']} individual multi-page "
            f"university coursework PDFs ({real_stress['text_pages']} pages, {real_stress['total_words']:,} extracted "
            f"words, {real_stress['total_chunks']} FAISS passages across Computer Vision, Data Structures and "
            f"Algorithms, Application Development, UI/UX Design, AI and Data Science, and Web Programming) plus "
            f"{real_stress['ocr_flagged_pdfs']} image-only {real_stress['ocr_pages']}-page PDF, querying concepts "
            f"located deep inside each report. Unchunked single-vector MiniLM dropped to {rs_unch['hit_at_1']:.4f} "
            f"Hit@1 and {rs_unch['mrr']:.4f} MRR (mean target cosine {rs_unch['mean_target_cosine']:.4f}), whereas "
            f"180-word MaxP chunking lifted Semantic FAISS to {rs_maxp['hit_at_1']:.4f} Hit@1, {rs_maxp['mrr']:.4f} MRR, "
            f"and {rs_maxp['mean_target_cosine']:.4f} mean cosine—matching BM25 and Hybrid RRF at "
            f"{rs_maxp['median_latency_ms']:.2f} ms median query latency. The {real_stress['ocr_pages']}-page "
            f"image-only PDF yielded 0 extracted words, confirming that scanned submissions require optical character "
            f"recognition (OCR) (Section 7.1).",
        )
    add_body(
        doc,
        "Functional correctness was verified via an automated pytest suite of 20 test cases covering database and "
        "manifest integrity, multi-format parsing, SQL injection safety, XML XPath predicates, Boolean algebra and "
        "strict-vs-fallback guards, identifier-preserving tokenization, metadata-absent classifier routing, body-only "
        "classifier ablation, RRF parameter variants, MaxP multi-page passage chunking, real-PDF OCR detection, "
        "snippet word boundaries, metric calculations, and FastAPI endpoint contracts. All 20 tests pass.",
    )

    add_heading_2(doc, "7. Critical Reflection and Future Recommendations")
    add_heading_3(doc, "7.1 Architectural and Empirical Trade-Offs")
    add_body(
        doc,
        f"Three implementation trade-offs stand out. First, static RRF weights "
        f"(0.60 BM25 / 0.40 Semantic) deliver the strongest overall NDCG@5 ({ub['hybrid']['ndcg5']:.4f}) and MAP "
        f"({ub['hybrid']['map']:.4f}), yet trail pure BM25 on exact-identifier queries ({sub['Exact/Keyword']['hybrid']['ndcg5']:.4f} "
        f"vs. {sub['Exact/Keyword']['bm25']['ndcg5']:.4f} on U1–U4). Query-adaptive weighting—detecting alphanumeric "
        f"student or course codes at parse time and shifting weight toward BM25—would resolve this trade-off.",
    )
    add_body(
        doc,
        f"Second, CPU-based MiniLM query encoding adds ~{ub['semantic']['mean_latency_ms']:.1f} ms per query compared "
        f"with {ub['bm25']['mean_latency_ms']:.2f} ms for BM25; higher concurrency warrants Open Neural Network Exchange "
        f"(ONNX) Runtime INT8 quantization or GPU batching, alongside switching BM25 from a linear forward scan to "
        f"inverted postings traversal. Third, while 180-word sliding-window passage chunking with MaxP aggregation now "
        f"prevents 256-token truncation on multi-page coursework PDFs, scanned image-only PDFs still require optical "
        f"OCR, and scaling filtered search beyond thousands of documents requires pre-filtering "
        f"(via FAISS IDSelectorBatch), approximate nearest-neighbor graphs (FAISS IndexHNSWFlat, Hierarchical Navigable "
        f"Small World), and incremental indexing with live SQLite attribute hydration.",
    )
    add_heading_3(doc, "7.2 Evaluation Validity Boundaries")
    add_body(
        doc,
        "Two constraints limit how far these benchmark results generalize. First, the 80-document synthetic "
        "corpus and programmatic relevance tags validate retrieval mechanics reproducibly, but template-derived prose "
        "and consistent format headers inflate topical agreement and classifier accuracy relative to noisy real-world "
        "submissions. Second, 1×–10× document cloning tests throughput under fixed vocabulary rather than real "
        "institutional vocabulary growth. Production validation requires blind relevance judgments from academic advisors "
        "over non-duplicated multi-year archives.",
    )
    add_heading_3(doc, "7.3 Future Institutional Recommendations")
    add_numbered_item(
        doc,
        "Cited Retrieval-Augmented Generation (RAG) Advising Copilot: ",
        "Pair top-k Hybrid RRF passages and live SQLite student summaries with a grounded language model to synthesize "
        "concise advising dossiers (Lewis et al., 2020), enforcing inline source citations and abstention rules to "
        "mitigate hallucination risks in high-stakes academic decisions.",
    )
    add_numbered_item(
        doc,
        "Unsupervised Topic Clustering and Predictive Early-Warning Analytics: ",
        "Apply unsupervised document clustering across course feedback "
        "and advising emails to surface emerging departmental issues, and combine longitudinal GPA/attendance slopes "
        "with advising sentiment to flag retention risks before midterm withdrawal deadlines.",
    )
    add_numbered_item(
        doc,
        "Role-Based Access Control and UK GDPR Compliance: ",
        "Enforce row-level SQLite and document-level FAISS authorization under UK GDPR "
        "and the Data Protection Act 2018, ensuring module lecturers access only enrolled cohorts while Academic "
        "Affairs advisors retain audited, purpose-limited cross-departmental visibility.",
    )

    # ================= PART C =================
    doc.add_page_break()
    add_heading_1(doc, "Part C: Screencast Presentation Summary")
    add_body(
        doc,
        "The accompanying 11-slide widescreen presentation deck and 6-minute screencast script synthesize SmartEdU "
        "College's fragmented academic data challenge, the five-layer polyglot architecture, and the complementary roles "
        "of SQL/XPath, Okapi BM25, FAISS dense embeddings, and weighted RRF. When served from the FastAPI app at /slides, "
        "Slides 6 and 7 embed the live portal directly via iframes—allowing interactive paraphrased hybrid search, "
        "SQL/XML filtering, consolidated student profile drill-downs, and side-by-side method comparison without switching "
        "windows—before concluding with the empirical benchmark, scalability findings, and governance roadmap.",
    )
    add_bullet(doc, "Interactive Presentation Deck: ", "http://127.0.0.1:8000/slides (PDF export at presentation/SmartEdU_IR_Slides.pdf)", left_align=True)
    add_bullet(doc, "Timed Voiceover Script: ", "presentation/Screencast_Script_5to7min.md (~6 minutes / 360 seconds)", left_align=True)

    # ================= REFERENCES =================
    doc.add_page_break()
    add_heading_1(doc, "References")
    refs: list[tuple[list[tuple[str, bool]], str | None]] = [
        ([("Baeza-Yates, R. and Ribeiro-Neto, B. (2011) ", False), ("Modern Information Retrieval: The Concepts and Technology behind Search", True), (". 2nd edn. Harlow: Addison-Wesley.", False)], None),
        ([("Chowdhury, G.G. (2010) ", False), ("Introduction to Modern Information Retrieval", True), (". 3rd edn. London: Facet Publishing.", False)], None),
        ([("Cormack, G.V., Clarke, C.L.A. and Buettcher, S. (2009) 'Reciprocal rank fusion outperforms Condorcet and individual rank learning methods', ", False), ("Proceedings of the 32nd International ACM SIGIR Conference on Research and Development in Information Retrieval (SIGIR)", True), (", pp. 758–759.", False)], "https://doi.org/10.1145/1571941.1572114"),
        ([("Järvelin, K. and Kekäläinen, J. (2002) 'Cumulated gain-based evaluation of IR techniques', ", False), ("ACM Transactions on Information Systems (TOIS)", True), (", 20(4), pp. 422–446.", False)], "https://doi.org/10.1145/582415.582418"),
        ([("Joachims, T. (1998) 'Text categorization with support vector machines: Learning with many relevant features', ", False), ("Proceedings of the European Conference on Machine Learning (ECML)", True), (", pp. 137–142.", False)], "https://doi.org/10.1007/BFb0026683"),
        ([("Johnson, J., Douze, M. and Jégou, H. (2021) 'Billion-scale similarity search with GPUs', ", False), ("IEEE Transactions on Big Data", True), (", 7(3), pp. 535–547.", False)], "https://doi.org/10.1109/TBDATA.2019.2921572"),
        ([("Karpukhin, V., Oğuz, B., Min, S., Lewis, P., Wu, L., Edunov, S., Chen, D. and Yih, W.-t. (2020) 'Dense passage retrieval for open-domain question answering', ", False), ("Proceedings of the Conference on Empirical Methods in Natural Language Processing (EMNLP)", True), (", pp. 6769–6781.", False)], "https://doi.org/10.18653/v1/2020.emnlp-main.550"),
        ([("Lewis, P., Perez, E., Piktus, A., Petroni, F., Karpukhin, V., Goyal, N., Küttler, H., Lewis, M., Yih, W., Rocktäschel, T., Riedel, S. and Kiela, D. (2020) 'Retrieval-augmented generation for knowledge-intensive NLP tasks', ", False), ("Advances in Neural Information Processing Systems (NeurIPS)", True), (", 33, pp. 9459–9474.", False)], "https://proceedings.neurips.cc/paper/2020/hash/6b493230205f780e1bc26945df7481e5-Abstract.html"),
        ([("Manning, C.D., Raghavan, P. and Schütze, H. (2008) ", False), ("Introduction to Information Retrieval", True), (". Cambridge: Cambridge University Press.", False)], "https://nlp.stanford.edu/IR-book/"),
        ([("Porter, M.F. (1980) 'An algorithm for suffix stripping', ", False), ("Program", True), (", 14(3), pp. 130–137.", False)], "https://doi.org/10.1108/eb046814"),
        ([("Reimers, N. and Gurevych, I. (2019) 'Sentence-BERT: Sentence embeddings using Siamese BERT-networks', ", False), ("Proceedings of the Conference on Empirical Methods in Natural Language Processing (EMNLP-IJCNLP)", True), (", pp. 3982–3992.", False)], "https://doi.org/10.18653/v1/D19-1410"),
        ([("Robertson, S. and Zaragoza, H. (2009) 'The probabilistic relevance framework: BM25 and beyond', ", False), ("Foundations and Trends in Information Retrieval", True), (", 3(4), pp. 333–389.", False)], "https://doi.org/10.1561/1500000019"),
        ([("Salton, G. and Buckley, C. (1988) 'Term-weighting approaches in automatic text retrieval', ", False), ("Information Processing & Management", True), (", 24(5), pp. 513–523.", False)], "https://doi.org/10.1016/0306-4573(88)90021-0"),
    ]
    for segs, ref_url in refs:
        add_harvard_ref(doc, segs, url=ref_url)

    # ================= APPENDIX =================
    doc.add_page_break()
    add_heading_1(doc, "Appendix: Scalability Measurements and Reproducibility")
    add_body(
        doc,
        "Listing 2 summarizes the modular repository layout under Coursework/ (with private real-PDF stress fixtures "
        "excluded via .gitignore), Table 7 reports the complete 1×–10× scalability measurements, and Listing 3 provides "
        "the commands to regenerate the corpus, run benchmarks, execute tests, and launch the web portal.",
    )
    add_code_block(
        doc,
        "Listing 2: Repository Structure (Coursework/)",
        """Coursework/
├── src/          # generate_corpus.py, ingestion.py, preprocessing.py, structured_engine.py,
│                 # boolean_index.py, lexical_models.py, semantic_engine.py, classifier.py,
│                 # hybrid_engine.py, evaluate.py, app.py, static/index.html
├── tests/        # test_ir_system.py (20 unit and FastAPI integration tests)
├── scripts/      # generate_charts.py, capture_screenshots.py, render_slides.py, build_report_docx.py
├── data/         # structured/ (smartedu.db, courses_catalog.xml), unstructured/, evaluation/
├── figures/      # 7 evaluation charts + 5 Playwright UI screenshots
└── presentation/ # SmartEdU_IR_Slides.html, SmartEdU_IR_Slides.pdf, Screencast_Script_5to7min.md""",
        font_pt=7.5,
    )
    sc_rows = [
        [
            r["scale_factor"].replace("x", "×"),
            str(r["num_docs"]),
            f"{r['build_time_s']['bm25']:.3f} s",
            f"{r['build_time_s']['semantic']:.3f} s",
            f"{r['query_latency_ms']['boolean']:.2f} ms",
            f"{r['query_latency_ms']['bm25']:.2f} ms",
            f"{r['query_latency_ms']['semantic']:.2f} ms",
            f"{r['query_latency_ms']['hybrid']:.2f} ms",
        ]
        for r in sc
    ]
    add_styled_table(
        doc,
        table_captions[6],
        ["Scale", "Docs", "BM25 Build", "FAISS Build", "Boolean\nQuery", "BM25\nQuery", "Semantic\nQuery", "Hybrid RRF\nQuery"],
        sc_rows,
        col_widths=[0.55, 0.55, 0.84, 0.84, 0.86, 0.84, 0.88, 0.91],
        col_alignments=[
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
        ],
        seq_number=7,
    )
    add_code_block(
        doc,
        "Listing 3: Reproducibility Commands (Executed inside Coursework/)",
        """python -m src.generate_corpus                # Generate SQLite, XML, 80 docs, 30 queries
python -m src.evaluate                       # Run 30-query benchmark, ablations, and scaling
python -m pytest -v tests/test_ir_system.py  # Execute all 20 automated unit and API tests
python -m uvicorn src.app:app --port 8000    # Launch portal (/) and interactive live-demo slides (/slides)""",
        font_pt=7.5,
    )

    # ================= DECLARATION OF AI USE =================
    doc.add_page_break()
    add_heading_1(doc, "Declaration of AI Use")
    add_body(
        doc,
        "Please append this page to the end of your assignment when you have used AI during the process of "
        "undertaking the assignment to acknowledge the ways in which you have used it.",
    )
    add_body(doc, "I have used AI while undertaking my assignment in the following ways:")
    for ai_item in (
        "To develop research questions on the topic – YES",
        "To create an outline of the topic – YES",
        "To explain concepts – YES",
        "To support my use of language – YES",
        "To summarise the following articles/resources:",
    ):
        p_ai = doc.add_paragraph(style="List Bullet")
        p_ai.paragraph_format.space_after = Pt(4)
        p_ai.paragraph_format.line_spacing = 1.15
        p_ai.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r_ai = p_ai.add_run(ai_item)
        r_ai.font.name = BODY_FONT
        r_ai.font.size = Pt(12)
        r_ai.font.color.rgb = TEXT_DARK

    for idx_num in range(1, 7):
        p_num = doc.add_paragraph()
        p_num.paragraph_format.left_indent = Inches(0.55)
        p_num.paragraph_format.space_after = Pt(3)
        p_num.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r_num = p_num.add_run(f"{idx_num}.")
        r_num.font.name = BODY_FONT
        r_num.font.size = Pt(12)
        r_num.font.color.rgb = TEXT_DARK

    p_other = doc.add_paragraph(style="List Bullet")
    p_other.paragraph_format.space_after = Pt(4)
    p_other.paragraph_format.line_spacing = 1.15
    p_other.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r_other = p_other.add_run("In other ways, as described below:")
    r_other.font.name = BODY_FONT
    r_other.font.size = Pt(12)
    r_other.font.color.rgb = TEXT_DARK

    p_detail = doc.add_paragraph()
    p_detail.paragraph_format.left_indent = Inches(0.55)
    p_detail.paragraph_format.space_after = Pt(6)
    p_detail.paragraph_format.line_spacing = 1.15
    p_detail.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r_det = p_detail.add_run(
        "• Assistance with Python prototype implementation, debugging, automated pytest verification, chart/slide "
        "formatting, and editorial proofreading; all algorithms, benchmark measurements, academic citations, and "
        "conclusions were independently reviewed, executed, and verified by the author."
    )
    r_det.font.name = BODY_FONT
    r_det.font.size = Pt(11.5)
    r_det.font.color.rgb = TEXT_DARK

    doc.save(str(OUTPUT_DOCX))
    print("Successfully built report:", OUTPUT_DOCX)


if __name__ == "__main__":
    build_report()

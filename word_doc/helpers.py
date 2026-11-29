"""
Helper functions for XML styling
"""

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt

import word_doc.colors as COLORS


class A5PageDimensions:
    WIDTH_MM = 148
    HEIGHT_MM = 210
    TOP_MARGIN_MM = 18
    BOTTOM_MARGIN_MM = 18
    LEFT_MARGIN_MM = 10
    RIGHT_MARGIN_MM = 10


class HardcoverCoverDimensions:
    # Page sizes and front trim coordinates from the printer's separate cover templates.
    PANEL_PAGE_WIDTH_IN = 7.426771
    SPINE_PAGE_WIDTH_IN = 0.74
    PAGE_HEIGHT_IN = 9.867716
    FRONT_TRIM_WIDTH_IN = 5.83
    FRONT_TRIM_HEIGHT_IN = 8.27
    SPINE_TRIM_HEIGHT_IN = 8.27
    FRONT_TRIM_LEFT_IN = (PANEL_PAGE_WIDTH_IN - FRONT_TRIM_WIDTH_IN) / 2
    FRONT_TRIM_TOP_IN = (PAGE_HEIGHT_IN - FRONT_TRIM_HEIGHT_IN) / 2
    FRONT_TRIM_RIGHT_IN = FRONT_TRIM_LEFT_IN + FRONT_TRIM_WIDTH_IN
    FRONT_TRIM_BOTTOM_IN = FRONT_TRIM_TOP_IN + FRONT_TRIM_HEIGHT_IN
    FRONT_EDGE_FEATHER_IN = 0.25


def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_table_width(table, width_mm):
    tbl_width = table._tbl.tblPr.find(qn("w:tblW"))
    if tbl_width is None:
        tbl_width = OxmlElement("w:tblW")
        table._tbl.tblPr.append(tbl_width)
    tbl_width.set(qn("w:w"), str(Mm(width_mm).twips))
    tbl_width.set(qn("w:type"), "dxa")


def set_cell_margins(cell, top=140, bottom=140, left=180, right=180):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=COLORS.HEX_BORDER, sz="4", val="single"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f"""
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
        </w:tblBorders>
    """
    )
    tblPr.append(borders)


def set_cell_bottom_border_only(cell, color=COLORS.HEX_BORDER, sz="4"):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f"""
        <w:tcBorders {nsdecls("w")}>
            <w:top w:val="none"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
        </w:tcBorders>
    """
    )
    tcPr.append(borders)


def add_section_heading(doc, text, subtitle=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text.upper())
    run.font.name = "Calibri"
    run.font.size = Pt(10.5)
    run.font.bold = True
    run.font.color.rgb = COLORS.SAGE_DARK

    # Add subtle bottom border to heading paragraph
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f"""
        <w:pBdr {nsdecls("w")}>
            <w:bottom w:val="single" w:sz="6" w:space="3" w:color="{COLORS.HEX_GOLD_ACCENT}"/>
        </w:pBdr>
    """
    )
    pPr.append(pBdr)

    if subtitle:
        sub = doc.add_paragraph()
        sub.paragraph_format.space_before = Pt(2)
        sub.paragraph_format.space_after = Pt(6)
        sub.paragraph_format.keep_with_next = True
        r_sub = sub.add_run(subtitle)
        r_sub.font.name = "Georgia"
        r_sub.font.size = Pt(9.5)
        r_sub.font.italic = True
        r_sub.font.color.rgb = COLORS.MUTED_GRAY


def add_writing_lines(
    container, num_lines=3, line_spacing_pt=24, numbered=False, spacer=True, line_width_mm=None
):
    tbl = container.add_table(rows=num_lines, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    width_mm = A5PageDimensions.WIDTH_MM - 30 if line_width_mm is None else line_width_mm
    if line_width_mm is not None:
        set_table_width(tbl, width_mm)
    tbl.columns[0].width = Mm(width_mm)
    for line_number, row in enumerate(tbl.rows, start=1):
        row.height = Pt(line_spacing_pt)
        cell = row.cells[0]
        cell.width = Mm(width_mm)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
        set_cell_bottom_border_only(cell, color=COLORS.HEX_BORDER, sz="4")
        set_cell_margins(cell, top=0, bottom=15, left=40, right=40)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(f"{line_number}. " if numbered else "")
        r.font.size = Pt(10)

    if spacer:
        add_spacer_paragraph(container)


def add_spacer_paragraph(container, space_before_pt=0, space_after_pt=0, line_spacing_pt=8):
    # Spacer paragraph
    gap = container.add_paragraph()
    gap.paragraph_format.space_before = Pt(space_before_pt)
    gap.paragraph_format.space_after = Pt(space_after_pt)
    gap.paragraph_format.line_spacing = Pt(line_spacing_pt)

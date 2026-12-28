# -*- coding: utf-8 -*-
"""Build the final Word report for the numerical-computation assignment."""

from __future__ import annotations

import json
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from report_content import EXPERIMENTS, SECTION_TITLES


HERE = Path(__file__).resolve().parent
BASE = HERE.parent
CODE_DIR = BASE / "代码"
OUT_FILE = BASE / "06-数值计算-自动化2403-高子明.docx"
TOC_PAGES_FILE = HERE / "toc_pages.json"
LOGO_FILE = HERE / "assets" / "whut_logo.jpeg"

BODY_PT = 10.5
CODE_PT = 8.5
NAVY = RGBColor(0x1F, 0x38, 0x64)
BLACK = RGBColor(0x00, 0x00, 0x00)
DARK_GRAY = RGBColor(0x40, 0x40, 0x40)
MID_GRAY = RGBColor(0x59, 0x59, 0x59)
HEADER_FONT = "宋体"

CODE_BG = "F5F5F5"
CODE_BAR = "5B7DB1"
RULE_BLUE = "1F3864"

TEXT_WIDTH_CM = 21.0 - 2.54 * 2

PPR_AFTER_PBDR = (
    "w:shd",
    "w:tabs",
    "w:suppressAutoHyphens",
    "w:kinsoku",
    "w:wordWrap",
    "w:overflowPunct",
    "w:topLinePunct",
    "w:autoSpaceDE",
    "w:autoSpaceDN",
    "w:bidi",
    "w:adjustRightInd",
    "w:snapToGrid",
    "w:spacing",
    "w:ind",
    "w:contextualSpacing",
    "w:mirrorIndents",
    "w:suppressOverlap",
    "w:jc",
    "w:textDirection",
    "w:textAlignment",
    "w:textboxTightWrap",
    "w:outlineLvl",
    "w:divId",
    "w:cnfStyle",
    "w:rPr",
    "w:sectPr",
    "w:pPrChange",
)
PPR_AFTER_SHD = PPR_AFTER_PBDR[1:]

TBLPR_AFTER_BORDERS = (
    "w:shd",
    "w:tblLayout",
    "w:tblCellMar",
    "w:tblLook",
    "w:tblCaption",
    "w:tblDescription",
    "w:tblPrChange",
)
TCPR_AFTER_BORDERS = (
    "w:shd",
    "w:noWrap",
    "w:tcMar",
    "w:textDirection",
    "w:tcFitText",
    "w:vAlign",
    "w:hideMark",
    "w:headers",
    "w:cellIns",
    "w:cellDel",
    "w:cellMerge",
    "w:tcPrChange",
)


# ---------------------------------------------------------------------------
# Low-level OOXML helpers
# ---------------------------------------------------------------------------


def set_run_fonts(
    run,
    ascii_font: str = "Times New Roman",
    east_asia: str = "宋体",
    size: float = BODY_PT,
    bold: bool | None = None,
    color: RGBColor | None = None,
    italic: bool | None = None,
):
    run.font.name = ascii_font
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), ascii_font)
    rfonts.set(qn("w:hAnsi"), ascii_font)
    rfonts.set(qn("w:eastAsia"), east_asia)
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def set_character_spacing(run, twips: int):
    rpr = run._element.get_or_add_rPr()
    existing = rpr.find(qn("w:spacing"))
    if existing is not None:
        rpr.remove(existing)
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:val"), str(twips))
    rpr.insert_element_before(
        spacing,
        "w:w",
        "w:kern",
        "w:position",
        "w:sz",
        "w:szCs",
        "w:highlight",
        "w:u",
        "w:effect",
        "w:bdr",
        "w:shd",
        "w:fitText",
        "w:vertAlign",
        "w:rtl",
        "w:cs",
        "w:em",
        "w:lang",
        "w:eastAsianLayout",
        "w:specVanish",
        "w:oMath",
    )


def add_paragraph_bottom_border(
    paragraph,
    size: int = 8,
    color: str = RULE_BLUE,
    space: int = 4,
):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        ppr.insert_element_before(pbdr, *PPR_AFTER_PBDR)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)


def add_paragraph_left_border(
    paragraph,
    size: int = 18,
    color: str = CODE_BAR,
    space: int = 8,
):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        ppr.insert_element_before(pbdr, *PPR_AFTER_PBDR)
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), str(size))
    left.set(qn("w:space"), str(space))
    left.set(qn("w:color"), color)
    pbdr.append(left)


def add_relative_tab(paragraph, alignment: str = "center"):
    """Add a margin-relative tab (w:ptab), as used by the sample footer."""
    run = paragraph.add_run()
    ptab = OxmlElement("w:ptab")
    ptab.set(qn("w:relativeTo"), "margin")
    ptab.set(qn("w:alignment"), alignment)
    ptab.set(qn("w:leader"), "none")
    run._r.append(ptab)
    return run


def add_paragraph_box_border(
    paragraph,
    size: int = 4,
    color: str = "BFBFBF",
    space: int = 4,
):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        ppr.insert_element_before(pbdr, *PPR_AFTER_PBDR)
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), str(space))
        el.set(qn("w:color"), color)
        pbdr.append(el)


def set_paragraph_shading(paragraph, fill: str):
    ppr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    ppr.insert_element_before(shd, *PPR_AFTER_SHD)


def clear_table_borders(table):
    tblpr = table._tbl.tblPr
    existing = tblpr.find(qn("w:tblBorders"))
    if existing is not None:
        tblpr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tblpr.insert_element_before(borders, *TBLPR_AFTER_BORDERS)


def set_table_box_border(table, size: int = 4, color: str = "000000"):
    tblpr = table._tbl.tblPr
    existing = tblpr.find(qn("w:tblBorders"))
    if existing is not None:
        tblpr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblpr.insert_element_before(borders, *TBLPR_AFTER_BORDERS)


def set_cell_bottom_border(cell, size: int = 8, color: str = "000000"):
    tcpr = cell._tc.get_or_add_tcPr()
    borders = tcpr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcpr.insert_element_before(borders, *TCPR_AFTER_BORDERS)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "0")
    bottom.set(qn("w:color"), color)
    borders.append(bottom)


# ---------------------------------------------------------------------------
# Rich text with lightweight math markup
# ---------------------------------------------------------------------------


def normalize_math(text: str) -> str:
    """Turn simple ASCII math into Word sub/superscript markup.

    Only prose/formula strings pass through here; MATLAB commands and source
    code are never modified.
    """
    text = text.replace("_∞", "_{∞}")
    # e^(-x), 2^(-x), B_J^3, x^2, O(h^2), C^2[a,b], 10^34
    text = re.sub(r"\^\(([^()]*)\)", r"^{\1}", text)
    text = re.sub(r"\^([A-Za-z0-9]+)", r"^{\1}", text)
    # x_0, x_k, x_i^{(k+1)}, a_ij, B_GS, N_max.
    # The look-behind protects identifiers such as gauss_seidel and newton_interp.
    text = re.sub(
        r"(?<![A-Za-zα-ωΑ-Ω])([A-Za-zα-ωΑ-Ω])_([A-Za-z0-9]+)",
        r"\1_{\2}",
        text,
    )
    return text


TOKEN_RE = re.compile(r"(\*\*.*?\*\*|_\{[^{}]*\}|\^\{[^{}]*\})", re.S)


def add_rich_text(
    paragraph,
    text: str,
    *,
    size: float = BODY_PT,
    bold: bool = False,
    color: RGBColor | None = BLACK,
    ascii_font: str = "Times New Roman",
    east_asia: str = "宋体",
):
    text = normalize_math(text)

    def emit(chunk: str, chunk_bold: bool):
        pos = 0
        for match in TOKEN_RE.finditer(chunk):
            if match.start() > pos:
                run = paragraph.add_run(chunk[pos : match.start()])
                set_run_fonts(
                    run, ascii_font, east_asia, size, chunk_bold, color
                )
            token = match.group(0)
            if token.startswith("**") and token.endswith("**"):
                inner = token[2:-2]
                # Recursively parse the bold segment so math inside it still
                # receives sub/superscript formatting.
                emit(inner, True)
            elif token.startswith("_{"):
                run = paragraph.add_run(token[2:-1])
                set_run_fonts(
                    run, ascii_font, east_asia, size, chunk_bold, color
                )
                run.font.subscript = True
            elif token.startswith("^{"):
                run = paragraph.add_run(token[2:-1])
                set_run_fonts(
                    run, ascii_font, east_asia, size, chunk_bold, color
                )
                run.font.superscript = True
            pos = match.end()
        if pos < len(chunk):
            run = paragraph.add_run(chunk[pos:])
            set_run_fonts(run, ascii_font, east_asia, size, chunk_bold, color)

    emit(text, bold)


# ---------------------------------------------------------------------------
# Paragraph helpers
# ---------------------------------------------------------------------------


def add_body_paragraph(doc, text: str, *, indent: bool = True, after: float = 0):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(after)
    pf.first_line_indent = Pt(21) if indent else Pt(0)
    pf.keep_together = False
    add_rich_text(p, text)
    return p


def add_formula(doc, text: str):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.line_spacing = 1.2
    pf.space_before = Pt(3)
    pf.space_after = Pt(3)
    pf.first_line_indent = Pt(0)
    pf.keep_together = True
    add_rich_text(p, text)
    return p


def add_blocks(doc, blocks):
    for kind, text in blocks:
        if kind == "p":
            add_body_paragraph(doc, text)
        elif kind == "formula":
            add_formula(doc, text)
        else:
            raise ValueError(f"Unknown block kind: {kind}")


def add_labeled_paragraph(
    doc,
    label: str,
    text: str,
    *,
    space_before: float = 4,
    space_after: float = 2,
    keep_with_next: bool = False,
    line_spacing: float = 1.4,
    first_line_indent: float = 0,
):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing = line_spacing
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.first_line_indent = Pt(first_line_indent)
    pf.keep_with_next = keep_with_next
    r = p.add_run(label)
    set_run_fonts(r, "Times New Roman", "宋体", BODY_PT, True, BLACK)
    add_rich_text(p, text)
    return p


def add_code_block(doc, lines, keep_with_next: bool = False):
    if isinstance(lines, str):
        lines = lines.splitlines()
    lines = [line.rstrip("\r\n") for line in lines]
    if not lines:
        lines = [""]
    for idx, line in enumerate(lines):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = Cm(0.35)
        pf.right_indent = Cm(0.1)
        pf.first_line_indent = Cm(0)
        pf.space_before = Pt(4) if idx == 0 else Pt(0)
        pf.space_after = Pt(6) if idx == len(lines) - 1 else Pt(0)
        pf.line_spacing = 1.0
        pf.keep_together = True
        pf.keep_with_next = keep_with_next
        pf.widow_control = False
        add_paragraph_box_border(p)
        set_paragraph_shading(p, CODE_BG)
        r = p.add_run(line if line else " ")
        set_run_fonts(
            r, "Consolas", "宋体", CODE_PT, False, RGBColor(0x1F, 0x23, 0x28)
        )


def add_field(
    paragraph,
    instruction: str,
    placeholder: str,
    *,
    size: float = 9,
    bold: bool = False,
    color: RGBColor = MID_GRAY,
    ascii_font: str = "Times New Roman",
    east_asia: str = "宋体",
):
    run = paragraph.add_run()
    set_run_fonts(
        run, ascii_font, east_asia, size, bold, color
    )
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    result = OxmlElement("w:t")
    result.text = str(placeholder)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(separate)
    run._r.append(result)
    run._r.append(end)


def add_bookmark(paragraph, name: str, bookmark_id: int):
    p = paragraph._p
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bookmark_id))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bookmark_id))
    insert_at = 1 if p.pPr is not None else 0
    p.insert(insert_at, start)
    p.append(end)


def add_pageref(
    paragraph,
    bookmark: str,
    cached_page,
    *,
    size: float,
    bold: bool,
    color: RGBColor,
):
    def styled_run():
        r = paragraph.add_run()
        set_run_fonts(r, "Times New Roman", "宋体", size, bold, color)
        return r

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")
    styled_run()._r.append(begin)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" PAGEREF {bookmark} "
    styled_run()._r.append(instr)
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    styled_run()._r.append(separate)
    result = styled_run()
    result.text = str(cached_page)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    styled_run()._r.append(end)


def bookmark_h1(idx: int) -> str:
    return f"bmExp{idx + 1}"


def bookmark_h2(idx: int, sec_idx: int) -> str:
    return f"bmExp{idx + 1}Sec{sec_idx + 1}"


# ---------------------------------------------------------------------------
# Document setup and special pages
# ---------------------------------------------------------------------------


def enable_update_fields(doc):
    settings = doc.settings.element
    existing = settings.find(qn("w:updateFields"))
    if existing is not None:
        settings.remove(existing)
    update_fields = OxmlElement("w:updateFields")
    update_fields.set(qn("w:val"), "true")
    try:
        settings.insert_element_before(update_fields, "w:compat")
    except ValueError:
        settings.append(update_fields)


# ---------------------------------------------------------------------------
# Styles, section and headers
# ---------------------------------------------------------------------------


def configure_styles(doc):
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(BODY_PT)
    normal.font.color.rgb = BLACK
    nrpr = normal._element.get_or_add_rPr()
    nrpr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.5

    heading_specs = {
        "Heading 1": (16, 0, 14),
        "Heading 2": (12, 14, 6),
        "Heading 3": (12, 12, 4),
    }
    for name, (size, before, after) in heading_specs.items():
        st = doc.styles[name]
        st.font.name = "Times New Roman"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.italic = False
        st.font.color.rgb = BLACK
        rpr = st._element.get_or_add_rPr()
        rpr.rFonts.set(qn("w:eastAsia"), "黑体")
        pf = st.paragraph_format
        pf.first_line_indent = Pt(0)
        pf.left_indent = Pt(0)
        pf.right_indent = Pt(0)
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = 1.2
        pf.keep_with_next = True
        pf.keep_together = True
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT


def configure_page(section):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.54)
    section.right_margin = Cm(2.54)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(1.25)
    section.different_first_page_header_footer = False


def configure_header(section):
    """Formal centered header with a thin rule, following the control/robot reports."""
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.text = ""
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(0)
    hp.paragraph_format.first_line_indent = Pt(0)
    r = hp.add_run("武汉理工大学《数值计算A》实验报告")
    set_run_fonts(r, "Times New Roman", "宋体", 9, False, MID_GRAY)
    add_paragraph_bottom_border(hp, size=4, color="808080", space=3)


def configure_empty_header(section):
    header = section.header
    header.is_linked_to_previous = False
    for p in header.paragraphs:
        p.text = ""


def configure_footer_page(section):
    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)
    fp.paragraph_format.first_line_indent = Pt(0)
    add_field(fp, "PAGE", "1", size=9, color=MID_GRAY)


def configure_empty_first_page(section):
    """Hide the header/footer on the cover."""
    section.different_first_page_header_footer = True
    section.first_page_header.is_linked_to_previous = False
    section.first_page_footer.is_linked_to_previous = False
    for p in section.first_page_header.paragraphs:
        p.text = ""
    for p in section.first_page_footer.paragraphs:
        p.text = ""


def add_cover(doc):
    # Formal black-and-white university cover, following the control-practice
    # and robotics reports in the user's course folders.
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(14)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = Pt(1)

    # Student-ID box at the top-left.
    id_table = doc.add_table(rows=1, cols=2)
    id_table.alignment = WD_TABLE_ALIGNMENT.LEFT
    id_table.autofit = False
    set_table_box_border(id_table, size=4, color="000000")
    id_widths = [Cm(2.0), Cm(4.8)]
    for col, width in zip(id_table.columns, id_widths):
        col.width = width
    id_row = id_table.rows[0]
    id_row.height = Cm(0.72)
    id_row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    for cell, width in zip(id_row.cells, id_widths):
        cell.width = width
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    lp = id_row.cells[0].paragraphs[0]
    lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    lp.paragraph_format.first_line_indent = Pt(0)
    lp.paragraph_format.space_before = Pt(0)
    lp.paragraph_format.space_after = Pt(0)
    lr = lp.add_run("学号：")
    set_run_fonts(lr, "Times New Roman", "黑体", 12, False, BLACK)
    vp = id_row.cells[1].paragraphs[0]
    vp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    vp.paragraph_format.first_line_indent = Pt(0)
    vp.paragraph_format.space_before = Pt(0)
    vp.paragraph_format.space_after = Pt(0)
    vr = vp.add_run("1024003765")
    set_run_fonts(vr, "Times New Roman", "宋体", 14, False, BLACK)

    # University calligraphy logo.
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(40)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    p.add_run().add_picture(str(LOGO_FILE), width=Cm(11.75))

    # Report title.
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run("数值计算实验")
    set_run_fonts(r, "Times New Roman", "宋体", 42, False, BLACK)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(140)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = Pt(1)

    rows = [
        ("课　　程：", "数值计算A"),
        ("学　　院：", "人工智能学院"),
        ("专　　业：", "自动化"),
        ("班　　级：", "自动化2403"),
        ("姓　　名：", "高子明"),
        ("指导老师：", "高秉建"),
    ]
    table = doc.add_table(rows=len(rows), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    clear_table_borders(table)
    widths = [Cm(3.2), Cm(7.0)]
    for col, width in zip(table.columns, widths):
        col.width = width
    for i, (label, value) in enumerate(rows):
        row = table.rows[i]
        row.height = Cm(1.0)
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        cells = row.cells
        for cell, width in zip(cells, widths):
            cell.width = width
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        lp = cells[0].paragraphs[0]
        lp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        lp.paragraph_format.first_line_indent = Pt(0)
        lp.paragraph_format.space_before = Pt(0)
        lp.paragraph_format.space_after = Pt(0)
        lr = lp.add_run(label)
        set_run_fonts(lr, "Times New Roman", "宋体", 14, False, BLACK)

        vp = cells[1].paragraphs[0]
        vp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        vp.paragraph_format.first_line_indent = Pt(0)
        vp.paragraph_format.space_before = Pt(0)
        vp.paragraph_format.space_after = Pt(0)
        vr = vp.add_run(value)
        set_run_fonts(vr, "Times New Roman", "宋体", 14, False, BLACK)
        set_cell_bottom_border(cells[1], size=4, color="000000")

    # Date line, matching the formal cover style.
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(90)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    for text, underline, font in (
        ("2026", True, "Times New Roman"),
        (" 年 ", False, "宋体"),
        ("12", True, "Times New Roman"),
        (" 月 ", False, "宋体"),
        ("28", True, "Times New Roman"),
        (" 日", False, "宋体"),
    ):
        r = p.add_run(text)
        set_run_fonts(r, font, "宋体", 14, False, BLACK)
        r.underline = underline


def load_toc_pages():
    if TOC_PAGES_FILE.exists():
        data = json.loads(TOC_PAGES_FILE.read_text(encoding="utf-8"))
        if isinstance(data, list) and len(data) == len(EXPERIMENTS):
            return data
    return None


def add_toc(doc, toc_pages):
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(20)
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.keep_with_next = True
    r = p.add_run("目录")
    set_run_fonts(r, "Times New Roman", "黑体", 16, True, BLACK)

    for idx, exp in enumerate(EXPERIMENTS):
        if toc_pages:
            entry = toc_pages[idx]
            title_page = entry["title"]
            section_pages = entry["sections"]
        else:
            title_page = "0"
            section_pages = ["0", "0", "0"]

        # Level-1 entry.
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = Pt(0)
        pf.left_indent = Cm(0)
        pf.space_before = Pt(7)
        pf.space_after = Pt(2)
        pf.line_spacing = 1.1
        pf.tab_stops.add_tab_stop(
            Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS
        )
        pf.keep_with_next = True
        r = p.add_run(exp["title"])
        set_run_fonts(r, "Times New Roman", "黑体", 12, True, BLACK)
        r = p.add_run("\t")
        set_run_fonts(r, "Times New Roman", "黑体", 12, True, BLACK)
        add_pageref(
            p,
            bookmark_h1(idx),
            title_page,
            size=12,
            bold=True,
            color=BLACK,
        )

        # Level-2 entries.
        for sec_idx, (sec_title, page) in enumerate(zip(SECTION_TITLES, section_pages)):
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.first_line_indent = Pt(0)
            pf.left_indent = Cm(0.85)
            pf.space_before = Pt(0)
            pf.space_after = Pt(1)
            pf.line_spacing = 1.1
            pf.tab_stops.add_tab_stop(
                Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS
            )
            r = p.add_run(sec_title)
            set_run_fonts(r, "Times New Roman", "宋体", 10.5, False, BLACK)
            r = p.add_run("\t")
            set_run_fonts(r, "Times New Roman", "宋体", 10.5, False, BLACK)
            add_pageref(
                p,
                bookmark_h2(idx, sec_idx),
                page,
                size=10.5,
                bold=False,
                color=BLACK,
            )


# ---------------------------------------------------------------------------
# Main content
# ---------------------------------------------------------------------------


def add_experiment(doc, exp, idx):
    h1 = doc.add_paragraph(style="Heading 1")
    h1.paragraph_format.page_break_before = idx > 0
    h1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = h1.add_run(exp["title"])
    set_run_fonts(r, "Times New Roman", "黑体", 16, True, BLACK)
    add_bookmark(h1, bookmark_h1(idx), 1000 + idx * 10)

    # 1. Mathematical principle.
    h2 = doc.add_paragraph(style="Heading 2")
    r = h2.add_run(SECTION_TITLES[0])
    set_run_fonts(r, "Times New Roman", "黑体", 12, True, BLACK)
    add_bookmark(h2, bookmark_h2(idx, 0), 1000 + idx * 10 + 1)
    add_blocks(doc, exp["principle"])

    # 2. MATLAB source program.
    h2 = doc.add_paragraph(style="Heading 2")
    r = h2.add_run(SECTION_TITLES[1])
    set_run_fonts(r, "Times New Roman", "黑体", 12, True, BLACK)
    add_bookmark(h2, bookmark_h2(idx, 1), 1000 + idx * 10 + 2)
    add_body_paragraph(doc, exp["intro"])
    source = (CODE_DIR / exp["file"]).read_text(encoding="utf-8-sig")
    add_code_block(doc, source.splitlines())
    add_labeled_paragraph(
        doc,
        exp["usage_label"],
        exp["usage"],
        space_before=2,
        space_after=2,
    )

    # 3. Examples.
    h2 = doc.add_paragraph(style="Heading 2")
    r = h2.add_run(SECTION_TITLES[2])
    set_run_fonts(r, "Times New Roman", "黑体", 12, True, BLACK)
    add_bookmark(h2, bookmark_h2(idx, 2), 1000 + idx * 10 + 3)

    for ex in exp["examples"]:
        h3 = doc.add_paragraph(style="Heading 3")
        r = h3.add_run(ex["title"])
        set_run_fonts(r, "Times New Roman", "黑体", 12, True, BLACK)

        problem = ex["problem"]
        keep_group = bool(ex.get("keep_group", False))
        add_labeled_paragraph(
            doc,
            "题目：",
            problem[0],
            space_before=2,
            space_after=2,
            keep_with_next=True,
        )
        for extra in problem[1:]:
            p = add_body_paragraph(doc, extra)
            if keep_group:
                p.paragraph_format.keep_with_next = True

        add_labeled_paragraph(
            doc,
            "Matlab 窗口命令：",
            "",
            space_before=4,
            space_after=1,
            keep_with_next=True,
        )
        add_code_block(doc, ex["commands"], keep_with_next=keep_group)

        answer = ex["answer"]
        first_kind, first_text = answer[0]
        if first_kind == "p":
            add_labeled_paragraph(
                doc,
                "answer：",
                first_text,
                space_before=2,
                space_after=2,
                line_spacing=1.45,
            )
        elif first_kind == "formula":
            add_labeled_paragraph(
                doc,
                "answer：",
                "",
                space_before=2,
                space_after=0,
            )
            add_formula(doc, first_text)
        else:
            raise ValueError(first_kind)
        for kind, text in answer[1:]:
            if kind == "p":
                add_body_paragraph(doc, text)
            elif kind == "formula":
                add_formula(doc, text)

        analysis = ex.get("analysis")
        if analysis:
            add_labeled_paragraph(
                doc,
                "说明：",
                analysis,
                space_before=3,
                space_after=2,
                line_spacing=1.45,
            )


def build():
    doc = Document()
    configure_styles(doc)
    section = doc.sections[0]
    configure_page(section)
    configure_empty_header(section)
    configure_footer_page(section)
    configure_empty_first_page(section)

    # Ensure document core properties are sensible.
    doc.core_properties.title = "数值计算实验"
    doc.core_properties.subject = "武汉理工大学《数值计算A》大作业"
    doc.core_properties.author = "高子明"
    doc.core_properties.keywords = "数值计算; Matlab; 不动点迭代; Newton; Jacobi; Gauss-Seidel; Lagrange; 复合梯形; 复合Simpson"
    doc.core_properties.comments = ""

    add_cover(doc)
    toc_pages = load_toc_pages()
    add_toc(doc, toc_pages)
    content_section = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_page(content_section)
    configure_header(content_section)
    configure_footer_page(content_section)
    for idx, exp in enumerate(EXPERIMENTS):
        add_experiment(doc, exp, idx)
    enable_update_fields(doc)

    OUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_FILE)
    print(f"Wrote {OUT_FILE} ({OUT_FILE.stat().st_size} bytes)")
    print("TOC pages:", "resolved" if toc_pages else "placeholder")


if __name__ == "__main__":
    build()

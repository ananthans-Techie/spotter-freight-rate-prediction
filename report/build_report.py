"""Build report/Freight_Rate_Report.docx as a formal black-and-white Standard Project Report
using Times New Roman throughout.

    python report/build_report.py

Reads validation tables from outputs/report_tables.json and embeds the existing figures
from outputs/figures/ plus scorer_results/candidate_december.png (verbatim from score.py).
After running, open in Word (or LibreOffice) to update TOC/PAGEREF fields and export PDF.
"""
from __future__ import annotations

import json
import struct
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor, Twips

ROOT = Path(__file__).resolve().parents[1]
T = json.loads((ROOT / "outputs" / "report_tables.json").read_text(encoding="utf-8"))
FIG_DIR = ROOT / "outputs" / "figures"
SCORER_PNG = ROOT / "scorer_results" / "candidate_december.png"
OUT_DOCX = ROOT / "report" / "Freight_Rate_Report.docx"

FONT_NAME = "Times New Roman"
BLACK_HEX = "000000"
WHITE_HEX = "FFFFFF"
BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# A4 dimensions in twips (210 mm x 297 mm)
PAGE_W = 11906
PAGE_H = 16838
MARGIN_LR = 1260   # 0.875 in (~22.2 mm)
MARGIN_TOP = 1152  # 0.80 in
MARGIN_BOT = 1080  # 0.75 in
CW = PAGE_W - 2 * MARGIN_LR  # 9386 twips (~6.52 in)


# --------------------------------------------------------------------------- XML helpers
def set_run_font(run, size_pt: float = 10.5, bold: bool = False, italic: bool = False, color: RGBColor = BLACK):
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), FONT_NAME)
    for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rFonts.get(qn(theme_attr)) is not None:
            del rFonts.attrib[qn(theme_attr)]
    # Ensure complex-script size matches
    szCs = rPr.find(qn("w:szCs"))
    if szCs is None:
        szCs = OxmlElement("w:szCs")
        rPr.append(szCs)
    szCs.set(qn("w:val"), str(int(size_pt * 2)))
    color_el = rPr.find(qn("w:color"))
    if color_el is None:
        color_el = OxmlElement("w:color")
        rPr.append(color_el)
    hex_val = BLACK_HEX if color == BLACK else WHITE_HEX
    color_el.set(qn("w:val"), hex_val)
    if color_el.get(qn("w:themeColor")) is not None:
        del color_el.attrib[qn("w:themeColor")]
    return run


def set_style_font(style, size_pt: float, bold: bool = False, italic: bool = False, color: RGBColor = BLACK):
    style.font.name = FONT_NAME
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    style.font.italic = italic
    style.font.color.rgb = color
    rPr = style._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), FONT_NAME)
    for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rFonts.get(qn(theme_attr)) is not None:
            del rFonts.attrib[qn(theme_attr)]
    szCs = rPr.find(qn("w:szCs"))
    if szCs is None:
        szCs = OxmlElement("w:szCs")
        rPr.append(szCs)
    szCs.set(qn("w:val"), str(int(size_pt * 2)))
    color_el = rPr.find(qn("w:color"))
    if color_el is None:
        color_el = OxmlElement("w:color")
        rPr.append(color_el)
    color_el.set(qn("w:val"), BLACK_HEX if color == BLACK else WHITE_HEX)
    if color_el.get(qn("w:themeColor")) is not None:
        del color_el.attrib[qn("w:themeColor")]


def set_p_borders(p, top=None, bottom=None, left=None, right=None):
    """Each side is (val, sz, space) in OOXML units (e.g. ('single', 12, 4)), strictly black."""
    pPr = p._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        existing = pBdr.find(qn(f"w:{side}"))
        if existing is not None:
            pBdr.remove(existing)
        if spec is not None:
            val, sz, space = spec
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), str(space))
            el.set(qn("w:color"), BLACK_HEX)
            pBdr.append(el)


def set_p_shading(p, fill_hex: str = WHITE_HEX):
    pPr = p._p.get_or_add_pPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>')
    pPr.append(shd)


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>'))


def set_cell_borders(cell, top=("single", 4), bottom=("single", 4), left=("single", 4), right=("single", 4)):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(old)
    tcBorders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        if spec is None:
            el.set(qn("w:val"), "none")
        else:
            val, sz = spec
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), BLACK_HEX)
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_cell_margins(cell, top=70, bottom=70, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        tcMar.append(el)
    tcPr.append(tcMar)


def set_table_fixed(table, widths: list[int], total_w: int | None = None):
    if total_w is None:
        total_w = sum(widths)
    tblPr = table._tbl.tblPr
    for tag in ("w:tblW", "w:tblLayout", "w:tblBorders", "w:tblLook"):
        for old in tblPr.findall(qn(tag)):
            tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_w))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    tblBorders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/>'
        f'  <w:bottom w:val="none"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideH w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(tblBorders)

    tblInd = OxmlElement("w:tblInd")
    tblInd.set(qn("w:w"), "0")
    tblInd.set(qn("w:type"), "dxa")
    tblPr.append(tblInd)

    tblCellMar = parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        f'  <w:top w:w="0" w:type="dxa"/>'
        f'  <w:left w:w="0" w:type="dxa"/>'
        f'  <w:bottom w:w="0" w:type="dxa"/>'
        f'  <w:right w:w="0" w:type="dxa"/>'
        f'</w:tblCellMar>'
    )
    tblPr.append(tblCellMar)

    # Rebuild tblGrid accurately
    old_grid = table._tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        table._tbl.remove(old_grid)
    new_grid = OxmlElement("w:tblGrid")
    for w in widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        new_grid.append(gc)
    tblPr.addnext(new_grid)


def set_cell_width(cell, w_dxa: int):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcW")):
        tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(w_dxa))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)


def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


_bm_id = 0


def add_bookmark(p, name: str):
    global _bm_id
    _bm_id += 1
    bm_id = str(_bm_id)
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), bm_id)
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), bm_id)
    p._p.insert(0, start)
    p._p.append(end)


def append_field(p, field_instr: str, size_pt: float = 10.0, bold: bool = False, italic: bool = False, placeholder: str = "1"):
    """Insert a proper OOXML complex field (e.g., PAGE, NUMPAGES, PAGEREF bm_name)."""
    r_begin = p.add_run()
    set_run_font(r_begin, size_pt, bold, italic)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fld_begin)

    r_instr = p.add_run()
    set_run_font(r_instr, size_pt, bold, italic)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instr} "
    r_instr._r.append(instr)

    r_sep = p.add_run()
    set_run_font(r_sep, size_pt, bold, italic)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)

    r_val = p.add_run(placeholder)
    set_run_font(r_val, size_pt, bold, italic)

    r_end = p.add_run()
    set_run_font(r_end, size_pt, bold, italic)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)


def add_rich_runs(p, text: str, size_pt: float = 10.0, base_bold: bool = False, base_italic: bool = False, color: RGBColor = BLACK):
    """Supports **bold** and *italic* inline markup using Times New Roman exclusively."""
    import re
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            set_run_font(r, size_pt, bold=True, italic=base_italic, color=color)
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            set_run_font(r, size_pt, bold=base_bold, italic=True, color=color)
        else:
            r = p.add_run(tok)
            set_run_font(r, size_pt, bold=base_bold, italic=base_italic, color=color)


def png_size(path: Path) -> tuple[int, int]:
    data = path.read_bytes()
    return struct.unpack(">II", data[16:24])


def set_doc_update_fields(doc):
    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")


def set_bullet_numbering(doc):
    """Create a pure black Times New Roman bullet list definition."""
    numbering = doc.part.numbering_part.numbering_definitions._numbering
    # Remove any non-bullet confusion by adding abstractNumId=90 / numId=90
    abstract = parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="90">'
        f'  <w:multiLevelType w:val="singleLevel"/>'
        f'  <w:lvl w:ilvl="0">'
        f'    <w:start w:val="1"/>'
        f'    <w:numFmt w:val="bullet"/>'
        f'    <w:lvlText w:val="\u2022"/>'
        f'    <w:lvlJc w:val="left"/>'
        f'    <w:pPr><w:ind w:left="420" w:hanging="220"/></w:pPr>'
        f'    <w:rPr>'
        f'      <w:rFonts w:ascii="{FONT_NAME}" w:hAnsi="{FONT_NAME}" w:cs="{FONT_NAME}" w:eastAsia="{FONT_NAME}"/>'
        f'      <w:color w:val="{BLACK_HEX}"/>'
        f'    </w:rPr>'
        f'  </w:lvl>'
        f'</w:abstractNum>'
    )
    num = parse_xml(
        f'<w:num {nsdecls("w")} w:numId="90">'
        f'  <w:abstractNumId w:val="90"/>'
        f'</w:num>'
    )
    # Insert abstractNum before first w:num if any, else append
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        numbering.insert(list(numbering).index(first_num), abstract)
    else:
        numbering.append(abstract)
    numbering.append(num)


def attach_bullet(p, num_id: int = 90):
    pPr = p._p.get_or_add_pPr()
    numPr = parse_xml(
        f'<w:numPr {nsdecls("w")}>'
        f'  <w:ilvl w:val="0"/>'
        f'  <w:numId w:val="{num_id}"/>'
        f'</w:numPr>'
    )
    pPr.append(numPr)


# --------------------------------------------------------------------------- document builders
def main() -> None:
    doc = Document()

    # Core metadata
    doc.core_properties.title = "Freight Rate Prediction — Standard Project Report"
    doc.core_properties.author = "ananthans-Techie"
    doc.core_properties.subject = "Spotter Machine Learning Engineer Assessment"

    # Strip color theme dependencies by configuring Normal & Heading styles cleanly
    normal = doc.styles["Normal"]
    set_style_font(normal, 10.0, color=BLACK)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.18

    for name, size, space_before, space_after in (
        ("Heading 1", 13.5, 14, 6),
        ("Heading 2", 11.2, 10, 4),
    ):
        st = doc.styles[name]
        set_style_font(st, size, bold=True, color=BLACK)
        st.paragraph_format.space_before = Pt(space_before)
        st.paragraph_format.space_after = Pt(space_after)
        st.paragraph_format.keep_with_next = True

    set_bullet_numbering(doc)
    set_doc_update_fields(doc)

    # Clear default blank paragraph? Wait, python-docx starts empty. Configure section 0 (A4)
    sec = doc.sections[0]
    sec.page_width = Twips(PAGE_W)
    sec.page_height = Twips(PAGE_H)
    sec.left_margin = Twips(MARGIN_LR)
    sec.right_margin = Twips(MARGIN_LR)
    sec.top_margin = Twips(MARGIN_TOP)
    sec.bottom_margin = Twips(MARGIN_BOT)
    sec.header_distance = Twips(540)
    sec.footer_distance = Twips(540)
    sec.different_first_page_header_footer = True

    # Running Header (pages 2+) via 1x2 borderless table for exact left/right alignment
    hdr = sec.header
    hdr.paragraphs[0].text = ""
    hdr.paragraphs[0].paragraph_format.space_before = Pt(0)
    hdr.paragraphs[0].paragraph_format.space_after = Pt(0)
    set_run_font(hdr.paragraphs[0].add_run(""), 1.0)
    htbl = hdr.add_table(rows=1, cols=2, width=Twips(CW))
    htbl.autofit = False
    hw = [int(CW * 0.65), CW - int(CW * 0.65)]
    set_table_fixed(htbl, hw, CW)
    for ci, (txt, align, ital) in enumerate((
        ("Freight Rate Prediction — Standard Project Report", WD_ALIGN_PARAGRAPH.LEFT, True),
        ("Spotter ML Engineer Assessment", WD_ALIGN_PARAGRAPH.RIGHT, False),
    )):
        c = htbl.rows[0].cells[ci]
        set_cell_width(c, hw[ci])
        set_cell_shading(c, WHITE_HEX)
        set_cell_borders(c, top=None, bottom=("single", 6), left=None, right=None)
        set_cell_margins(c, top=0, bottom=55, left=0, right=0)
        cp = c.paragraphs[0]
        cp.alignment = align
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(0)
        set_run_font(cp.add_run(txt), 8.5, italic=ital)

    # Running Footer (pages 2+) via 1x2 borderless table for exact left/right alignment
    ftr = sec.footer
    ftr.paragraphs[0].text = ""
    ftr.paragraphs[0].paragraph_format.space_before = Pt(0)
    ftr.paragraphs[0].paragraph_format.space_after = Pt(0)
    set_run_font(ftr.paragraphs[0].add_run(""), 1.0)
    ftbl = ftr.add_table(rows=1, cols=2, width=Twips(CW))
    ftbl.autofit = False
    fw = [int(CW * 0.72), CW - int(CW * 0.72)]
    set_table_fixed(ftbl, fw, CW)
    fc0, fc1 = ftbl.rows[0].cells[0], ftbl.rows[0].cells[1]
    set_cell_width(fc0, fw[0])
    set_cell_width(fc1, fw[1])
    for c in (fc0, fc1):
        set_cell_shading(c, WHITE_HEX)
        set_cell_borders(c, top=("single", 6), bottom=None, left=None, right=None)
        set_cell_margins(c, top=55, bottom=0, left=0, right=0)
    fp0 = fc0.paragraphs[0]
    fp0.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fp0.paragraph_format.space_before = Pt(0)
    fp0.paragraph_format.space_after = Pt(0)
    set_run_font(fp0.add_run("Repository: ananthans-Techie/spotter-freight-rate-prediction"), 8.5)
    fp1 = fc1.paragraphs[0]
    fp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp1.paragraph_format.space_before = Pt(0)
    fp1.paragraph_format.space_after = Pt(0)
    set_run_font(fp1.add_run("Page "), 8.5)
    append_field(fp1, "PAGE", size_pt=8.5, placeholder="1")
    set_run_font(fp1.add_run(" of "), 8.5)
    append_field(fp1, "NUMPAGES", size_pt=8.5, placeholder="9")

    # First-page header/footer intentionally empty (clean cover page)
    sec.first_page_header.paragraphs[0].text = ""
    sec.first_page_footer.paragraphs[0].text = ""

    # ------------------------------------------------------------------ helper functions
    def P(text: str, *, size: float = 10.0, after: float = 5.5, before: float = 0.0, line: float = 1.18,
          align=WD_ALIGN_PARAGRAPH.JUSTIFY, keep_with_next: bool = False, bold: bool = False, italic: bool = False):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after = Pt(after)
        p.paragraph_format.line_spacing = line
        p.paragraph_format.keep_with_next = keep_with_next
        add_rich_runs(p, text, size_pt=size, base_bold=bold, base_italic=italic)
        return p

    def B(text: str, *, size: float = 9.8, after: float = 3.5, line: float = 1.16):
        p = doc.add_paragraph()
        attach_bullet(p)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(after)
        p.paragraph_format.line_spacing = line
        add_rich_runs(p, text, size_pt=size)
        return p

    def H1(text: str, bm: str, *, page_break: bool = False):
        if page_break:
            doc.add_page_break()
        p = doc.add_paragraph(style="Heading 1")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(9 if not page_break else 2)
        p.paragraph_format.space_after = Pt(4.5)
        p.paragraph_format.keep_with_next = True
        set_p_borders(p, bottom=("single", 12, 3))
        r = p.add_run(text)
        set_run_font(r, 13.0, bold=True)
        add_bookmark(p, bm)
        return p

    def H2(text: str, bm: str | None = None):
        p = doc.add_paragraph(style="Heading 2")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3.5)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        set_run_font(r, 11.0, bold=True)
        if bm:
            add_bookmark(p, bm)
        return p

    def table_caption(text: str, bm: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        add_rich_runs(p, text, size_pt=9.2, base_italic=False)
        add_bookmark(p, bm)
        return p

    def fig_block(img_path: Path, width_in: float, caption_text: str, bm: str, framed: bool = False):
        w_px, h_px = png_size(img_path)
        h_in = width_in * h_px / w_px
        pi = doc.add_paragraph()
        pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pi.paragraph_format.space_before = Pt(6)
        pi.paragraph_format.space_after = Pt(2.5)
        pi.paragraph_format.keep_with_next = True
        if framed:
            set_p_borders(pi, top=("single", 4, 4), bottom=("single", 4, 4), left=("single", 4, 4), right=("single", 4, 4))
        run = pi.add_run()
        run.add_picture(str(img_path), width=Inches(width_in), height=Inches(h_in))

        pc = doc.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.space_before = Pt(1)
        pc.paragraph_format.space_after = Pt(7)
        add_rich_runs(pc, caption_text, size_pt=8.8, base_italic=True)
        add_bookmark(pc, bm)

    def bw_table(headers: list[str], rows: list[list[str]], widths: list[int], *,
                 numeric_cols: set[int] | None = None, size: float = 8.6,
                 highlight_row: int | None = None, bold_first_col: bool = False,
                 header_black: bool = True, cell_pad: tuple[int, int, int, int] = (62, 62, 85, 85),
                 keep_table_together: bool = False):
        numeric_cols = numeric_cols or set()
        t = doc.add_table(rows=1 + len(rows), cols=len(headers))
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        t.autofit = False
        set_table_fixed(t, widths)

        # Header row
        hr = t.rows[0]
        set_row_header(hr)
        set_row_cant_split(hr)
        for ci, htext in enumerate(headers):
            c = hr.cells[ci]
            set_cell_width(c, widths[ci])
            set_cell_shading(c, BLACK_HEX if header_black else WHITE_HEX)
            set_cell_borders(c, top=("single", 8), bottom=("single", 10), left=("single", 4), right=("single", 4))
            set_cell_margins(c, *cell_pad)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cp = c.paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT if ci in numeric_cols else WD_ALIGN_PARAGRAPH.LEFT
            cp.paragraph_format.space_before = Pt(0)
            cp.paragraph_format.space_after = Pt(0)
            cp.paragraph_format.line_spacing = 1.08
            if keep_table_together:
                cp.paragraph_format.keep_with_next = True
            r = cp.add_run(htext)
            set_run_font(r, size, bold=True, color=WHITE if header_black else BLACK)

        # Body rows (strict white background, black text, bold + thick top/bottom border for highlighted row)
        for ri, rdata in enumerate(rows):
            row = t.rows[ri + 1]
            set_row_cant_split(row)
            is_hl = (highlight_row is not None and ri == highlight_row)
            is_last = (ri == len(rows) - 1)
            for ci, val in enumerate(rdata):
                c = row.cells[ci]
                set_cell_width(c, widths[ci])
                set_cell_shading(c, WHITE_HEX)
                top_b = ("single", 10) if is_hl else ("single", 4)
                bot_b = ("single", 10) if (is_hl or is_last) else ("single", 4)
                set_cell_borders(c, top=top_b, bottom=bot_b, left=("single", 4), right=("single", 4))
                set_cell_margins(c, *cell_pad)
                c.vertical_alignment = WD_ALIGN_VERTICAL.TOP if len(str(val)) > 40 else WD_ALIGN_VERTICAL.CENTER
                cp = c.paragraphs[0]
                cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT if ci in numeric_cols else WD_ALIGN_PARAGRAPH.LEFT
                cp.paragraph_format.space_before = Pt(0)
                cp.paragraph_format.space_after = Pt(0)
                cp.paragraph_format.line_spacing = 1.12
                if keep_table_together and not is_last:
                    cp.paragraph_format.keep_with_next = True
                add_rich_runs(cp, str(val), size_pt=size, base_bold=(is_hl or (bold_first_col and ci == 0)))
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(3)
        return t

    def callout_box(lines: list[str], *, title: str | None = None, size: float = 9.5):
        t = doc.add_table(rows=1, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        set_table_fixed(t, [CW])
        set_row_cant_split(t.rows[0])
        c = t.rows[0].cells[0]
        set_cell_width(c, CW)
        set_cell_shading(c, WHITE_HEX)
        set_cell_borders(c, top=("single", 6), bottom=("single", 6), left=("single", 24), right=("single", 6))
        set_cell_margins(c, top=100, bottom=100, left=160, right=140)
        first = True
        if title:
            pt = c.paragraphs[0]
            first = False
            pt.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pt.paragraph_format.space_before = Pt(0)
            pt.paragraph_format.space_after = Pt(4)
            pt.paragraph_format.line_spacing = 1.15
            r = pt.add_run(title)
            set_run_font(r, size, bold=True)
        for idx, line in enumerate(lines):
            cp = c.paragraphs[0] if first else c.add_paragraph()
            first = False
            cp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            cp.paragraph_format.space_before = Pt(0)
            cp.paragraph_format.space_after = Pt(0 if idx == len(lines) - 1 else 3.5)
            cp.paragraph_format.line_spacing = 1.16
            add_rich_runs(cp, line, size_pt=size)
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)

    def code_box(lines: list[str]):
        t = doc.add_table(rows=1, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        t.autofit = False
        set_table_fixed(t, [CW])
        set_row_cant_split(t.rows[0])
        c = t.rows[0].cells[0]
        set_cell_width(c, CW)
        set_cell_shading(c, WHITE_HEX)
        set_cell_borders(c, top=("single", 6), bottom=("single", 6), left=("single", 12), right=("single", 6))
        set_cell_margins(c, top=42, bottom=42, left=120, right=110)
        for i, line in enumerate(lines):
            cp = c.paragraphs[0] if i == 0 else c.add_paragraph()
            cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            cp.paragraph_format.space_before = Pt(0)
            cp.paragraph_format.space_after = Pt(0 if i == len(lines) - 1 else 0.8)
            cp.paragraph_format.line_spacing = 1.04
            r = cp.add_run(line)
            set_run_font(r, 8.2, bold=False)
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(1)

    def toc_line(label: str, bm: str, *, level: int = 1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Twips(0 if level == 1 else 360)
        p.paragraph_format.space_before = Pt(2.5 if level == 1 else 0.8)
        p.paragraph_format.space_after = Pt(2.0 if level == 1 else 0.8)
        p.paragraph_format.line_spacing = 1.12
        p.paragraph_format.tab_stops.add_tab_stop(Twips(CW), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        r = p.add_run(f"{label}\t")
        set_run_font(r, 9.8 if level == 1 else 9.2, bold=(level == 1))
        append_field(p, f"PAGEREF {bm} \\h", size_pt=(9.8 if level == 1 else 9.2), bold=(level == 1), placeholder="1")
        return p

    # ------------------------------------------------------------------ pull metrics from JSON
    cv = {r["model"].strip(): r for r in T["cv"]}
    FIN = cv["Final model"]
    NAIVE = cv["Naive: median rate/mile by equipment x distance band"]
    GB_Q = cv["LightGBM, raw features incl. quote_signal"]
    GB_NQ = cv["LightGBM, raw features, no quote_signal"]
    rnd = {r["model"]: r for r in T["random"]}
    cold = {r["model"]: r for r in T["cold"]}
    dec = T["december"]
    dec_base = dec["Final model"]
    M = T["model"]

    f1 = lambda x: f"{x:.1f}"
    f2 = lambda x: f"{x:.2f}"
    usd = lambda x: f"${round(x):,.0f}"
    pct_diff = lambda v: f"{(v / dec_base - 1) * 100:.1f}%"

    # ==================================================================
    # PAGE 1: FORMAL COVER PAGE
    # ==================================================================
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.space_before = Pt(24)
    p_top.paragraph_format.space_after = Pt(46)
    set_p_borders(p_top, top=("double", 18, 6))
    r_kicker = p_top.add_run("MACHINE LEARNING ENGINEER ASSESSMENT  |  STANDARD PROJECT REPORT")
    set_run_font(r_kicker, 9.5, bold=True)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(40)
    p_title.paragraph_format.space_after = Pt(14)
    r_t = p_title.add_run("Freight Rate Prediction")
    set_run_font(r_t, 30.0, bold=True)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(28)
    r_s = p_sub.add_run("Methodology, Time-Forward Validation, and Fixed December 2025 Forecast")
    set_run_font(r_s, 13.5, italic=True)

    p_rule = doc.add_paragraph()
    p_rule.paragraph_format.space_before = Pt(4)
    p_rule.paragraph_format.space_after = Pt(42)
    p_rule.paragraph_format.left_indent = Twips(1200)
    p_rule.paragraph_format.right_indent = Twips(1200)
    set_p_borders(p_rule, bottom=("single", 12, 1))

    # Executive Summary Snapshot line on cover
    p_scope = doc.add_paragraph()
    p_scope.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_scope.paragraph_format.space_before = Pt(0)
    p_scope.paragraph_format.space_after = Pt(36)
    p_scope.paragraph_format.line_spacing = 1.35
    add_rich_runs(
        p_scope,
        "Spotter Freight Rate Prediction Challenge\n"
        f"Development Set: {M['n_train_rows']:,} Labeled Loads (January – October 2025)\n"
        "Evaluation Set: 12,000 Unlabeled Loads (November – December 2025)",
        size_pt=11.0,
    )

    # Metadata box (strict B&W)
    meta_rows = [
        ["Document Title", "Freight Rate Prediction — Standard Project Report"],
        ["Prepared For", "Spotter (Machine Learning Engineer Assessment)"],
        ["Submitted By", "ananthans-Techie (ananthans.ds25@duk.ac.in)"],
        ["Source Repository", "https://github.com/ananthans-Techie/spotter-freight-rate-prediction"],
        ["Final Model", "Two-Stage Ridge Regression + Empirical-Bayes Lane Effects + Residual LightGBM"],
        ["Primary Metric", f"Forward-CV MAPE: {f2(FIN['MAPE_clean'])}% (clean rows, MAE {usd(FIN['MAE_clean'])})  |  {f2(FIN['MAPE_all'])}% (all rows, MAE {usd(FIN['MAE_all'])})"],
        ["December 2025 Chart", f"Fixed lane (Lexington to Fort Wayne, 360 mi, Dry Van, 32,000 lb): {usd(M['december_min'])} – {usd(M['december_max'])}"],
        ["Submission Files", "validation_predictions.csv (12,000 rows), Freight_Rate_Report.pdf/.docx, score.py chart"],
        ["Report Date", "December 22, 2026"],
    ]
    bw_table(["Project Attribute", "Details"], meta_rows, [2550, CW - 2550], size=9.5,
             bold_first_col=True, header_black=True, cell_pad=(72, 72, 110, 110), keep_table_together=True)

    # Cover footer rule
    p_cbot = doc.add_paragraph()
    p_cbot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cbot.paragraph_format.space_before = Pt(110)
    p_cbot.paragraph_format.space_after = Pt(0)
    set_p_borders(p_cbot, bottom=("double", 18, 6))
    r_cb = p_cbot.add_run("All predictions and charts are validated with the assessment-provided score.py script.")
    set_run_font(r_cb, 9.0, italic=True)

    # ==================================================================
    # PAGE 2: TABLE OF CONTENTS, LIST OF TABLES/FIGURES, ABSTRACT
    # ==================================================================
    doc.add_page_break()

    p_toc_h = doc.add_paragraph(style="Heading 1")
    p_toc_h.paragraph_format.space_before = Pt(2)
    p_toc_h.paragraph_format.space_after = Pt(8)
    set_p_borders(p_toc_h, bottom=("single", 12, 3))
    r = p_toc_h.add_run("Table of Contents")
    set_run_font(r, 13.5, bold=True)

    toc_entries = [
        ("1.  Executive Summary", "sec1", 1),
        ("2.  Data Exploration and Quality Analysis", "sec2", 1),
        ("2.1  Key Price Drivers", "sec2_1", 2),
        ("2.2  Data-Quality Issues and Mitigation Strategy", "sec2_2", 2),
        ("3.  Modeling Methodology and Rationale", "sec3", 1),
        ("3.1  Target Transformation and Extrapolation Rationale", "sec3_1", 2),
        ("3.2  Two-Stage Model Architecture", "sec3_2", 2),
        ("4.  Validation Design and Results", "sec4", 1),
        ("4.1  Rationale for Time-Forward Validation", "sec4_1", 2),
        ("4.2  Cross-Validation Protocol and Metrics", "sec4_2", 2),
        ("4.3  Forward Cross-Validation and Ablation Results", "sec4_3", 2),
        ("4.4  Cold-Start Generalization on Unseen Cities", "sec4_4", 2),
        ("5.  Final Predictions and Fixed December Forecast", "sec5", 1),
        ("5.1  Validation Output and Fixed December Chart", "sec5_1", 2),
        ("5.2  Sensitivity to Extrapolation Assumptions", "sec5_2", 2),
        ("6.  Limitations and Future Work", "sec6", 1),
        ("7.  Reproduction Instructions and Project Artifacts", "sec7", 1),
        ("8.  Conclusion", "sec8", 1),
    ]
    for label, bm, lvl in toc_entries:
        toc_line(label, bm, level=lvl)

    # List of Tables
    p_lot = doc.add_paragraph(style="Heading 2")
    p_lot.paragraph_format.space_before = Pt(14)
    p_lot.paragraph_format.space_after = Pt(4)
    set_p_borders(p_lot, bottom=("single", 6, 2))
    r = p_lot.add_run("List of Tables")
    set_run_font(r, 11.0, bold=True)

    for lbl, bm in [
        ("Table 1. At-a-glance project metrics summary", "tbl1"),
        ("Table 2. Data-quality audit, evidence, and remediation strategy", "tbl2"),
        ("Table 3. Shuffled 5-fold CV versus expanding-window forward CV", "tbl3"),
        ("Table 4. Forward-chaining CV and ablation results (mean of 3 folds)", "tbl4"),
        ("Table 5. Unseen-city cold-start evaluation (8 held-out cities, mean of 4 draws)", "tbl5"),
        ("Table 6. December 2025 mean predicted rate under alternative specifications", "tbl6"),
        ("Table 7. Repository layout and assessment deliverables", "tbl7"),
    ]:
        toc_line(lbl, bm, level=2)

    # List of Figures
    p_lof = doc.add_paragraph(style="Heading 2")
    p_lof.paragraph_format.space_before = Pt(12)
    p_lof.paragraph_format.space_after = Pt(4)
    set_p_borders(p_lof, bottom=("single", 6, 2))
    r = p_lof.add_run("List of Figures")
    set_run_font(r, 11.0, bold=True)

    for lbl, bm in [
        ("Figure 1. Daily correlation between quote_signal and log distance across regimes", "fig1"),
        ("Figure 2. Fold-3 predicted vs. actual rates and training residual distribution", "fig2"),
        ("Figure 3. Expanding-window time-forward cross-validation split design", "fig3"),
        ("Figure 4. Fixed December 2025 predicted load rate produced by score.py", "fig4"),
        ("Figure 5. Observed daily price level against model market terms (Jan – Dec 2025)", "fig5"),
    ]:
        toc_line(lbl, bm, level=2)

    # Abstract
    p_abs_h = doc.add_paragraph(style="Heading 2")
    p_abs_h.paragraph_format.space_before = Pt(16)
    p_abs_h.paragraph_format.space_after = Pt(5)
    set_p_borders(p_abs_h, bottom=("single", 6, 2))
    r = p_abs_h.add_run("Abstract")
    set_run_font(r, 11.0, bold=True)

    p_abs = doc.add_paragraph()
    p_abs.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_abs.paragraph_format.space_before = Pt(2)
    p_abs.paragraph_format.space_after = Pt(6)
    p_abs.paragraph_format.line_spacing = 1.22
    set_p_borders(p_abs, bottom=("single", 6, 6))
    add_rich_runs(
        p_abs,
        "This report documents an end-to-end machine learning solution to forecast freight load rates (posted_rate) "
        "for 12,000 unlabeled future loads dated 1 November to 31 December 2025 using 48,000 labeled development loads "
        "dated 1 January to 31 October 2025. Exploratory diagnostics uncovered two critical data pitfalls: a regime-switching "
        "quote_signal column that leaks the target in nine training months before turning to noise in August and in the "
        "validation window, and 677 randomly corrupted labels (1.41%) scaled by approximately 3.3x or 0.29x. Because "
        "the evaluation window lies strictly in the future, validation employs three expanding-window forward folds "
        "forecasting two unseen months ahead. The final model combines a regularised ridge regression on log(rate per mile) "
        "with explicit market, linear drift, and 30-day quarter-end surge terms, empirical-Bayes directed-lane shrinkage, "
        "a geographic nearest-neighbour fallback for unseen cities, and a time-free LightGBM residual learner. It achieves "
        f"{f2(FIN['MAPE_clean'])}% MAPE ({usd(FIN['MAE_clean'])} MAE) on clean rows and {f2(FIN['MAPE_all'])}% MAPE "
        f"({usd(FIN['MAE_all'])} MAE) across all rows including corrupted labels—reducing clean error by more than half "
        f"relative to both a median-rate baseline ({f2(NAIVE['MAPE_clean'])}%) and raw-feature LightGBM "
        f"({f2(GB_Q['MAPE_clean'])}% to {f2(GB_NQ['MAPE_clean'])}%).",
        size_pt=9.6,
    )

    # ==================================================================
    # SECTION 1: EXECUTIVE SUMMARY
    # ==================================================================
    H1("1. Executive Summary", "sec1", page_break=True)

    P(
        "**Objective.** Predict posted_rate for 12,000 future freight loads dated 1 November to 31 December 2025 "
        "(validation.csv, unlabeled) from 48,000 labeled development loads dated 1 January to 31 October 2025 "
        "(train_test.csv). Because the entire test window lies strictly after the training period, preventing temporal "
        "leakage and ensuring sound extrapolation governed every modeling, cleaning, and validation decision."
    )

    callout_box([
        f"**Headline Result.** Forecasting two unseen months ahead, the final model achieves **{f2(FIN['MAPE_clean'])}% MAPE "
        f"(MAE {usd(FIN['MAE_clean'])})** on clean rows, compared with {f2(NAIVE['MAPE_clean'])}% ({usd(NAIVE['MAE_clean'])}) "
        f"for a median-rate-per-mile baseline and {f2(GB_Q['MAPE_clean'])}% to {f2(GB_NQ['MAPE_clean'])}% for LightGBM "
        f"trained directly on raw columns. Including corrupted labels, performance is {f2(FIN['MAPE_all'])}% MAPE "
        f"(MAE {usd(FIN['MAE_all'])}).",
        "**Two Critical Data Issues.** quote_signal encodes the target in 9 of the 10 training months and turns to pure "
        "noise thereafter, so it was dropped. Additionally, 677 posted_rate values (1.41%) are randomly multiplied by "
        "roughly 3.3x or 0.29x and were removed from training only via trimmed refitting.",
        "**Primary Forecast Risk.** The December 2025 price level extrapolates a steady linear drift and a 30-day "
        "quarter-end surge. If those patterns ceased, the December average would be 1.3% lower without the surge, "
        "3.8% lower without drift, and 5.4% lower without both (Section 5.2).",
    ], title="Key Findings Summary")

    P(
        "**Model Overview.** The solution models log(rate per mile) in two stages. Stage 1 fits a ridge regression with "
        "cubic splines of log distance (interacted with equipment) and weight, origin/destination city effects with a "
        "geographic fallback for unseen cities, empirical-Bayes directed-lane effects, log(market_index), a linear time "
        "drift, and a linear quarter-end ramp. Stage 2 fits a time-free LightGBM regressor on the Stage-1 residuals. "
        "Final dollar predictions equal distance multiplied by the exponentiated prediction."
    )

    table_caption("**Table 1.** At-a-glance project metrics summary.", "tbl1")
    bw_table(
        ["Metric / Attribute", "Value", "Notes"],
        [
            ["Development Dataset (train_test.csv)", f"{M['n_train_rows']:,} rows", "1 Jan – 31 Oct 2025; labeled"],
            ["Final Evaluation Set (validation.csv)", "12,000 rows", "1 Nov – 31 Dec 2025; unlabeled"],
            ["Training Label Outliers Removed", f"{M['n_label_outliers_removed']} ({100*M['n_label_outliers_removed']/M['n_train_rows']:.2f}%)", "|log residual| > 0.25; ~3.3x or ~0.29x"],
            ["Clean Stage-1 Residual Sigma (log)", f"{M['clean_residual_sigma_log']:.4f} ({M['clean_residual_sigma_log']*100:.1f}%)", "47,323 clean training loads"],
            ["Lane Shrinkage Prior Strength (k)", f"{M['lane_shrinkage_k']:.2f} obs.", "Empirical-Bayes directed-lane pooling"],
            ["Forward-CV Clean MAPE / MAE", f"{f2(FIN['MAPE_clean'])}% / {usd(FIN['MAE_clean'])}", "Mean of 3 expanding-window folds"],
            ["Forward-CV All-Rows MAPE / MAE", f"{f2(FIN['MAPE_all'])}% / {usd(FIN['MAE_all'])}", "Includes corrupted labels in test folds"],
            ["Validation Prediction Summary", f"Mean {usd(M['validation_pred_mean'])}", f"Range {usd(M['validation_pred_min'])} – {usd(M['validation_pred_max'])}"],
            ["Fixed December 2025 Curve (score.py)", f"{usd(M['december_min'])} – {usd(M['december_max'])}", f"Average {usd(dec_base)} (+8.0% Dec 1 to Dec 31)"],
        ],
        [3250, 2550, CW - 5800],
        size=8.6,
        bold_first_col=True,
        keep_table_together=True,
    )

    # ==================================================================
    # SECTION 2: DATA EXPLORATION AND QUALITY ANALYSIS
    # ==================================================================
    H1("2. Data Exploration and Quality Analysis", "sec2")

    H2("2.1 Key Price Drivers", "sec2_1")
    B("**Distance and Equipment.** Rate per mile declines with haul length from roughly $2.87 on loads under 150 miles "
      "to $1.91 beyond 2,000 miles. At the median, Flatbed rates sit about 8% above Dry Van and Reefer about 13% above.")
    B("**Weight and Geography.** Heavier shipments command higher per-mile rates (approximately \u22125% below 10,000 lb to "
      "+3% above 45,000 lb relative to average). Origin and destination cities exhibit regional effects of roughly \u00b13% "
      "(Oklahoma City and Houston highest; Syracuse and Buffalo lowest), and directed lanes add roughly 1% further variation.")
    B("**Market Level and Seasonality.** After distance, calendar-linked market level is the dominant driver. Daily prices "
      "closely track market_index (including a weekly cycle peaking mid-week), drift upward by about 0.6% per month, and "
      "surge by up to approximately 4% over the final 30 days of each quarter (Figure 5).")
    B(f"**Low Irreducible Noise.** Once the corrupted labels are trimmed, the clean Stage-1 residual standard deviation "
      f"is {M['clean_residual_sigma_log']*100:.1f}% in log terms, placing primary modeling leverage on accurate temporal "
      "level forecasting.")

    H2("2.2 Data-Quality Issues and Mitigation Strategy", "sec2_2")
    P("Every preprocessing step applied at inference is strictly label-free and treats training, validation, and "
      "December chart inputs identically. Table 2 summarises all identified data issues and their remediation.",
      after=3, keep_with_next=True)

    table_caption("**Table 2.** Data-quality audit, supporting evidence, and remediation strategy.", "tbl2")
    bw_table(
        ["Issue", "Diagnostic Evidence", "Treatment"],
        [
            ["quote_signal leaks label, then becomes noise",
             "Jan–Mar, Jun, Sep: equals rate per mile (94% of loads within 2%). Apr–May, Jul, Oct: inverse of rate per mile (log correlation \u22120.975). Aug: noise (\u22120.03). Nov–Dec in validation.csv shares the exact August noise signature (Figure 1).",
             "**Dropped entirely.** Using it teaches a spurious relationship absent from the validation window."],
            ["Corrupted posted_rate (677 loads, 1.41%)",
             "Actual/predicted ratio is ~3.3x (340 loads) or ~0.29x (337 loads). All other loads fall within 8.6% of the fit, leaving empty gaps in 0.45x–0.92x and 1.09x–2.2x. Unpredictable from features (AUC 0.50); uniform across months and equipment (Figure 2).",
             "Removed from **training only** via iterative trimmed ridge refit (|log residual| > 0.25). Retained in all-rows validation metrics."],
            ["weight anomalies (292 neg., 300 missing, 1,204 capped)",
             "Validation counts: 145 negative, 165 missing, 301 at 47,500 lb. Negative magnitudes match the positive distribution (sign flips). Missing rows show +0.2% residual bias; capped rows sit smoothly on the weight curve.",
             "Apply absolute value, cap at 47,500 lb, and impute training median. No extra indicator features needed."],
            ["market_index missing (374 train; 249 validation)",
             "Highly stable within each day (within-day SD 0.025 vs. across-day SD 0.167).",
             "Imputed using the same-day mean market_index of observed loads (covariate-only, zero label usage)."],
            ["8 cities absent from training",
             "Allentown, Charlotte, Chicago, Jackson, Knoxville, Laredo, Norfolk, San Diego. 1,447 validation loads (12%) touch an unseen city; 1,461 (12%) occur on unseen lanes.",
             "Inverse-distance weighted blend of the 4 nearest known cities; unseen lanes receive zero lane effect. Validated in Section 4.4."],
            ["Duplicates, coordinates, and distance",
             "load_id values are unique; each city maps to one lat/lon pair; road distance averages ~1.19x great-circle distance with slight lane noise.",
             "No action required."],
        ],
        [2200, 4450, CW - 6650],
        size=8.2,
        bold_first_col=True,
        cell_pad=(55, 55, 78, 78),
    )

    fig_block(
        FIG_DIR / "fig2_quote_signal.png", 5.45,
        "Figure 1. Daily correlation between quote_signal and log distance. Because rate per mile falls with distance, "
        "a copy correlates negatively and its inverse positively. August and all of validation.csv exhibit pure noise.",
        "fig1",
    )
    fig_block(
        FIG_DIR / "fig4_errors.png", 5.55,
        "Figure 2. Left: Fold-3 predictions versus actual posted rates (clean loads lie tightly along the diagonal). "
        "Right: Training actual/predicted ratios illustrating the clean 0.29x / 3.3x label-corruption bands.",
        "fig2",
    )

    # ==================================================================
    # SECTION 3: MODELING METHODOLOGY AND RATIONALE
    # ==================================================================
    H1("3. Modeling Methodology and Rationale", "sec3")

    H2("3.1 Target Transformation and Extrapolation Rationale", "sec3_1")
    P(
        "The model targets log(posted_rate / distance) and converts back via distance × exp(prediction). Because freight "
        "pricing acts multiplicatively across distance, equipment type, geography, and market conditions, the logarithmic "
        "scale converts pricing into an additive structure that remains accurate from 70-mile regional loads through "
        "3,400-mile transcontinental hauls."
    )

    # Formal equation block
    eq_p = doc.add_paragraph()
    eq_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    eq_p.paragraph_format.space_before = Pt(5)
    eq_p.paragraph_format.space_after = Pt(7)
    set_p_borders(eq_p, top=("single", 4, 5), bottom=("single", 4, 5))
    add_rich_runs(
        eq_p,
        "**log(rate / distance)  =  A(load features)  +  B(market, calendar)  +  C(time-free residual structure)**",
        size_pt=9.8,
    )

    P(
        "**Why a regularised linear model leads.** The validation period begins the day after training ends, and the "
        "overall rate level shifts continuously over time. Gradient-boosted decision trees cannot extrapolate past the "
        "latest training split; their predictions flatten beyond the observed boundary. Empirically, raw-feature LightGBM "
        f"records {f2(GB_Q['MAPE_clean'])}% to {f2(GB_NQ['MAPE_clean'])}% MAPE in forward CV, whereas explicit parametric "
        f"market, drift, and quarter-end terms achieve {f2(FIN['MAPE_clean'])}%."
    )

    H2("3.2 Two-Stage Model Architecture", "sec3_2")
    B("**Stage 1 — Ridge Regression (parametric, extrapolates in time).** Fitted on log(rate per mile) with L2 penalty "
      "alpha = 1.0 using cubic splines of log distance (8 quantile knots, linear extrapolation) interacted with equipment "
      "indicators (Dry Van baseline, Flatbed, Reefer), cubic splines of cleaned weight (6 quantile knots), equipment × weight "
      "terms, origin and destination city indicators (soft-encoded via inverse-distance blends for unseen cities), "
      "log(market_index), linear time drift (months since 1 January 2025), and a linear ramp rising from 0 to 1 across "
      "the final 30 days of each quarter (ramp window selected via forward CV).")
    B(f"**Empirical-Bayes Directed-Lane Effects.** Computed on Stage-1 residuals across clean rows with pooled within-lane "
      f"noise variance and method-of-moments signal variance. Each observed lane effect is shrunk toward zero with prior "
      f"strength k = {M['lane_shrinkage_k']:.2f} observations; unseen lanes default to zero.")
    B("**Stage 2 — Residual LightGBM (non-linear, time-free).** Fitted to the Stage-1 plus lane residual using only "
      "time-free load attributes (distance, log distance, weight, equipment, pickup/delivery coordinates, coordinate "
      "deltas). Excluding calendar variables ensures Stage 2 never learns non-extrapolating temporal artifacts. Ablation "
      "shows Stage 2 adds almost nothing (0.001 percentage points in MAPE, or $0.07 MAE); it is retained as a low-risk "
      "safeguard for subtle non-linear geography effects.")
    B("**Iterative Outlier Trimming.** Because label corruption leaves a wide empty gap around the clean fit, Stage 1 "
      "runs up to three trimmed refit iterations keeping rows where |log residual| < 0.25. On the full training set, this "
      "removes exactly 677 corrupted rows (1.41%).")
    B("**Deliberately Excluded Features.** quote_signal (label leakage / noise regime switch), month or day-of-year "
      "(Nov–Dec never appear in training), and day-of-week dummies (hurt forward CV slightly because market_index "
      "already captures the weekly pricing cycle).")
    B("**Loss Symmetry.** Because label corruptions are nearly symmetric in log space (340 high vs. 337 low) and "
      "unpredictable from covariates, predicting the typical clean rate is optimal and no post-hoc outlier multiplier is applied.")

    # ==================================================================
    # SECTION 4: VALIDATION DESIGN AND RESULTS
    # ==================================================================
    H1("4. Validation Design and Results", "sec4")

    H2("4.1 Rationale for Time-Forward Validation", "sec4_1")
    P(
        "Because validation.csv occurs strictly after train_test.csv and daily market levels are strongly autocorrelated, "
        "shuffled K-fold cross-validation leaks adjacent future days into training. This dramatically overstates accuracy "
        "and rewards unstable features such as quote_signal. Table 3 contrasts a shuffled 5-fold run (reported solely as a "
        "diagnostic warning and never used for model selection) against expanding-window forward CV."
    )

    table_caption("**Table 3.** Shuffled 5-fold CV versus expanding-window forward CV (clean rows, MAPE %).", "tbl3")
    bw_table(
        ["Model", "Shuffled 5-Fold MAPE", "Forward-CV MAPE", "Optimism Factor"],
        [
            ["Final model (ridge + lane + residual LightGBM)",
             f"{f2(rnd['Final model']['MAPE'])}%", f"{f2(FIN['MAPE_clean'])}%",
             f"{FIN['MAPE_clean']/rnd['Final model']['MAPE']:.2f}x"],
            ["LightGBM, raw features incl. quote_signal",
             f"{f2(rnd['LightGBM, raw features incl. quote_signal']['MAPE'])}%", f"{f2(GB_Q['MAPE_clean'])}%",
             f"{GB_Q['MAPE_clean']/rnd['LightGBM, raw features incl. quote_signal']['MAPE']:.2f}x"],
            ["LightGBM, raw features, no quote_signal",
             f"{f2(rnd['LightGBM, raw features, no quote_signal']['MAPE'])}%", f"{f2(GB_NQ['MAPE_clean'])}%",
             f"{GB_NQ['MAPE_clean']/rnd['LightGBM, raw features, no quote_signal']['MAPE']:.2f}x"],
        ],
        [4350, 1800, 1650, CW - 7800],
        numeric_cols={1, 2, 3},
        size=8.6,
        highlight_row=0,
        keep_table_together=True,
    )

    fig_block(
        FIG_DIR / "fig1_split.png", 5.85,
        "Figure 3. Expanding-window forward-chaining split design. Each fold trains strictly on prior history and "
        "forecasts the next two unseen months, matching the two-month horizon of validation.csv.",
        "fig3",
    )

    H2("4.2 Cross-Validation Protocol and Metrics", "sec4_2")
    B("**Three Expanding-Window Folds.** Fold 1: train Jan–Jun, test Jul–Aug; Fold 2: train Jan–Jul, test Aug–Sep; "
      "Fold 3: train Jan–Aug, test Sep–Oct (closest analogue of Nov–Dec). All preprocessing, spline knots, city encodings, "
      "median imputation, outlier trimming, and lane shrinkage are refitted inside each fold.")
    B("**Regime Coverage.** Test windows span all three quote_signal regimes (Jul inverse, Aug noise, Sep copy, Oct inverse), "
      "ensuring any unstable feature is penalised.")
    B("**Dual Metric Reporting.** MAE, RMSE, MAPE, and MedAPE are computed on **clean rows** (excluding corrupted labels "
      "using a mask derived from that fold's fitted model, with no future leakage) to isolate model accuracy, and on "
      "**all rows** (including corrupted labels) to quantify the error floor under an uncleaned scorer.")

    H2("4.3 Forward Cross-Validation and Ablation Results", "sec4_3")
    abl_defs = [
        ("Naive: median rate/mile by equipment x distance band", "Baseline: median rate/mi (equip. x dist.)"),
        ("LightGBM, raw features incl. quote_signal", "LightGBM, raw features incl. quote_signal"),
        ("LightGBM, raw features, no quote_signal", "LightGBM, raw features, no quote_signal"),
        ("Final model", "Final model (ridge + lane + LightGBM)"),
        ("- no LightGBM stage 2", "  without LightGBM stage 2"),
        ("- no lane effects", "  without lane effects"),
        ("+ weekday dummies", "  plus weekday dummies"),
        ("- no quarter-end ramp", "  without quarter-end ramp"),
        ("- no drift term", "  without drift term"),
        ("- no ramp, no drift", "  without ramp and drift"),
    ]
    cv_rows = []
    for key, label in abl_defs:
        r = cv[key]
        cv_rows.append([
            label, usd(r["MAE_clean"]), usd(r["RMSE_clean"]),
            f"{f2(r['MAPE_clean'])}%", f"{f2(r['MedAPE_clean'])}%",
            f"{f2(r['2025-07..2025-08'])}%", f"{f2(r['2025-08..2025-09'])}%",
            f"{f2(r['2025-09..2025-10'])}%", f"{f2(r['MAPE_all'])}%",
        ])

    table_caption("**Table 4.** Expanding-window forward CV and ablation results, mean of 3 folds (clean rows except final column).", "tbl4")
    bw_table(
        ["Model", "MAE", "RMSE", "MAPE", "MdAPE", "Fold 1", "Fold 2", "Fold 3", "All-Row MAPE"],
        cv_rows,
        [2980, 680, 740, 760, 780, 720, 720, 720, CW - 8100],
        numeric_cols={1, 2, 3, 4, 5, 6, 7, 8},
        size=7.9,
        highlight_row=3,
        cell_pad=(52, 52, 62, 62),
        keep_table_together=True,
    )

    B(f"**Quarter-end ramp and drift are essential.** Removing the ramp increases clean MAPE from {f2(FIN['MAPE_clean'])}% "
      f"to {f2(cv['- no quarter-end ramp']['MAPE_clean'])}%; removing drift raises it to {f2(cv['- no drift term']['MAPE_clean'])}%; "
      f"removing both yields {f2(cv['- no ramp, no drift']['MAPE_clean'])}%.")
    B(f"**Out-of-sample surge validation.** In Fold 2 (trained only on Jan–Jul, having seen Q1 and Q2 ends only), the "
      f"model forecasts Aug–Sep (including the September surge) at {f2(FIN['2025-08..2025-09'])}% MAPE, versus "
      f"{f2(cv['- no quarter-end ramp']['2025-08..2025-09'])}% without the ramp.")
    B(f"**Secondary components.** Directed-lane shrinkage improves clean MAPE from {f2(cv['- no lane effects']['MAPE_clean'])}% "
      f"to {f2(FIN['MAPE_clean'])}%. Stage-2 LightGBM contributes 0.001 percentage points ({f2(cv['- no LightGBM stage 2']['MAPE_clean'])}% "
      f"vs. {f2(FIN['MAPE_clean'])}%, $0.07 MAE). Weekday dummies slightly degrade accuracy ({f2(cv['+ weekday dummies']['MAPE_clean'])}%) "
      "and were excluded.")

    H2("4.4 Cold-Start Generalization on Unseen Cities", "sec4_4")
    P(
        "Because 8 validation cities never appear in training (12% of validation loads), four random draws holding out "
        "8 cities were evaluated on Fold 3 (Sep–Oct). Table 5 shows that inverse-distance blending of the 4 nearest "
        "known cities recovers roughly 72% of the accuracy lost when a city is unseen."
    )
    c_seen = cold["Cities seen in training (upper bound)"]
    c_fb = cold["Unseen cities, geographic fallback (final)"]
    c_no = cold["Unseen cities, no fallback (city effect = 0)"]
    recov = 100.0 * (c_no["MAPE"] - c_fb["MAPE"]) / (c_no["MAPE"] - c_seen["MAPE"])

    table_caption("**Table 5.** Unseen-city cold-start evaluation (8 held-out cities in Fold 3, mean of 4 random draws).", "tbl5")
    bw_table(
        ["Configuration", "MAE ($)", "MAPE (%)", "Note"],
        [
            ["Cities seen in training (upper bound)", f"{c_seen['MAE']:.2f}", f"{f2(c_seen['MAPE'])}%", "Benchmark ceiling"],
            ["Unseen cities, 4-NN geographic fallback (final)", f"{c_fb['MAE']:.2f}", f"{f2(c_fb['MAPE'])}%", f"Recovers {recov:.0f}% of lost MAPE"],
            ["Unseen cities, no fallback (city effect = 0)", f"{c_no['MAE']:.2f}", f"{f2(c_no['MAPE'])}%", "Zero-prior baseline"],
        ],
        [3750, 1250, 1250, CW - 6250],
        numeric_cols={1, 2},
        size=8.6,
        highlight_row=1,
        keep_table_together=True,
    )

    # ==================================================================
    # SECTION 5: FINAL PREDICTIONS AND FIXED DECEMBER FORECAST
    # ==================================================================
    H1("5. Final Predictions and Fixed December Forecast", "sec5")

    H2("5.1 Validation Output and Fixed December Chart", "sec5_1")
    P(
        "The final model was refitted on all 48,000 development rows (47,323 clean loads retained after trimming 677 "
        "outliers). The submitted file validation_predictions.csv contains exactly 12,000 rows with columns "
        f"load_id,predicted_rate matching the template IDs (mean {usd(M['validation_pred_mean'])}, minimum "
        f"{usd(M['validation_pred_min'])}, maximum {usd(M['validation_pred_max'])}, zero nulls, zero duplicates). "
        "Both validation_predictions.csv and the 31 completed December rows pass the provided score.py validator unchanged, "
        "producing Figure 4."
    )

    fig_block(
        SCORER_PNG, 5.45,
        "Figure 4. Fixed December 2025 predicted load rate for Lexington to Fort Wayne, 360 miles, Dry Van, 32,000 lb "
        "(scorer_results/candidate_december.png, embedded verbatim as generated by score.py).",
        "fig4",
    )

    P(
        f"Predicted rates rise from {usd(M['december_min'])} on 1 December to {usd(M['december_max'])} on 31 December "
        f"(mean {usd(dec_base)}, an overall increase of 8.0%). The recurring weekly oscillation (~3% peak to trough, "
        "lowest Sunday–Monday and highest Wednesday–Thursday) originates from the weekday cycle embedded in market_index. "
        "Because december_chart_inputs.csv omits market_index, each December row receives the same-day mean market_index "
        "from validation.csv—the identical covariate-only daily level used for missing-value imputation."
    )

    fig_block(
        FIG_DIR / "fig3_price_level.png", 5.40,
        "Figure 5. Observed load-mix-adjusted daily price level versus Stage-1 market_index, linear drift, and "
        "quarter-end ramp terms from January through October 2025, extended into November–December (unlabeled).",
        "fig5",
    )

    H2("5.2 Sensitivity to Extrapolation Assumptions", "sec5_2")
    P(
        "Because November–December labels are unavailable, Table 6 quantifies how strongly the December forecast relies "
        "on the extrapolated drift and quarter-end surge terms. Every simplified variant performed substantially worse "
        "in forward cross-validation, justifying retention of both terms in the final model.",
        keep_with_next=True,
    )

    table_caption("**Table 6.** December 2025 mean predicted rate under alternative model specifications.", "tbl6")
    bw_table(
        ["December Model Specification", "Mean Predicted Rate", "vs. Final Model", "Forward-CV Clean MAPE"],
        [
            ["Final model (drift + 30-day quarter-end ramp)", usd(dec_base), "Baseline", f"{f2(FIN['MAPE_clean'])}%"],
            ["Without quarter-end ramp", usd(dec["no quarter-end ramp"]), pct_diff(dec["no quarter-end ramp"]), f"{f2(cv['- no quarter-end ramp']['MAPE_clean'])}%"],
            ["Without linear drift term", usd(dec["no drift term"]), pct_diff(dec["no drift term"]), f"{f2(cv['- no drift term']['MAPE_clean'])}%"],
            ["Without ramp and drift", usd(dec["no ramp, no drift"]), pct_diff(dec["no ramp, no drift"]), f"{f2(cv['- no ramp, no drift']['MAPE_clean'])}%"],
        ],
        [3650, 1950, 1650, CW - 7250],
        numeric_cols={1, 2, 3},
        size=8.6,
        highlight_row=0,
        keep_table_together=True,
    )

    # ==================================================================
    # SECTION 6: LIMITATIONS AND FUTURE WORK
    # ==================================================================
    H1("6. Limitations and Future Work", "sec6")
    B("**Unobserved Q4 Horizon.** Forward CV (~1.6% clean MAPE) provides the strongest empirical estimate, but Q4 has "
      "never been observed in training. The quarter-end surge was validated across Q1–Q3 only; if Q4 pricing diverges, "
      "the December mean carries a plausible downside of 1.3% to 5.4% (Table 6).", size=9.4, after=2.2, line=1.12)
    B("**quote_signal Status in Nov–Dec.** Its label-free correlation signature matches August, where labels confirm it "
      "is noise. If Spotter confirms quote_signal becomes a stable, legitimately available production quote in future "
      "months, it should be re-evaluated with strict temporal monitoring.", size=9.4, after=2.2, line=1.12)
    B(f"**Noise Floor from Corrupted Labels.** Roughly 59% of mean absolute error on all forward-CV rows stems from "
      f"the 1.4% corrupted labels. Any scorer evaluating uncleaned labels will observe a floor near {f1(FIN['MAPE_all'])}% "
      f"MAPE (~{usd(FIN['MAE_all'])} MAE) regardless of model quality.", size=9.4, after=2.2, line=1.12)
    B("**Subtle Monthly Residual Offsets.** Figure 5 shows small residual monthly offsets of roughly \u00b10.5% to \u00b11.0% "
      "(e.g., August slightly below and October slightly above the Stage-1 fit), consistent with per-fold biases of "
      "+1.45%, +0.53%, and \u22120.58%. Future iterations should test non-linear market_index transforms and alternate ramp shapes.", size=9.4, after=2.2, line=1.12)
    B("**Production Monitoring and Next Steps.** Retrain monthly as new labels arrive, monitor daily mean residuals as "
      "an early-warning indicator of market regime shifts, add 90%–95% prediction intervals derived from the 1.9% clean "
      "residual scale, and pin single-threaded LightGBM execution for bit-exact cross-platform reproducibility.", size=9.4, after=2.2, line=1.12)

    # ==================================================================
    # SECTION 7: REPRODUCTION INSTRUCTIONS AND PROJECT ARTIFACTS
    # ==================================================================
    H1("7. Reproduction Instructions and Project Artifacts", "sec7")
    P("Place the provided assessment CSV files (train_test.csv, validation.csv, validation_predictions_template.csv, "
      "and december_chart_inputs.csv) inside data/, then execute the following commands from the repository root:", after=4)

    code_box([
        "python -m venv .venv",
        ".venv\\Scripts\\activate                 # Linux/macOS: source .venv/bin/activate",
        "python -m pip install -r requirements.txt",
        "python src/train.py                      # writes validation_predictions.csv & fills december_chart_inputs.csv",
        "python score.py --predictions validation_predictions.csv --december-predictions data/december_chart_inputs.csv",
        "# Optional (without data/, verify committed outputs directly):",
        "python score.py --predictions validation_predictions.csv --december-predictions outputs/december_predictions.csv",
        "# Optional (regenerate validation tables, figures, and this report):",
        "python src/validate.py",
        "python src/make_figures.py",
        "python src/export_tables.py",
        "python report/build_report.py",
    ])

    table_caption("**Table 7.** Repository layout and key assessment deliverables.", "tbl7")
    bw_table(
        ["Path", "Description"],
        [
            ["src/freight/features.py", "Label-free data cleaning, same-day market_index imputation, and quarter_end_ramp feature"],
            ["src/freight/model.py", "Two-stage FreightRateModel (ridge, trimmed refit, 4-NN fallback, lane shrinkage, LightGBM)"],
            ["src/train.py", "Fits final model on 48,000 rows; writes validation_predictions.csv and December outputs"],
            ["src/validate.py", "Expanding-window forward CV, ablations, cold-start test, shuffled contrast, December sensitivity"],
            ["src/make_figures.py", "Generates Figures 1–3 and 5 under outputs/figures/"],
            ["src/export_tables.py", "Consolidates validation CSV outputs into outputs/report_tables.json"],
            ["score.py", "Assessment-provided validator and December chart generator"],
            ["validation_predictions.csv", "Final submission file (12,000 rows: load_id,predicted_rate)"],
            ["scorer_results/candidate_december.png", "Validated fixed December 2025 chart generated by score.py"],
            ["outputs/", "Validation CSVs, model_summary.json, report_tables.json, december_predictions.csv, figures"],
            ["report/build_report.py", "Rebuilds this black-and-white Times New Roman Standard Project Report (.docx)"],
            ["report/Freight_Rate_Report.pdf / .docx", "Final project report submitted for assessment review"],
        ],
        [3450, CW - 3450],
        size=7.9,
        bold_first_col=True,
        cell_pad=(24, 24, 68, 68),
        keep_table_together=True,
    )

    # ==================================================================
    # SECTION 8: CONCLUSION
    # ==================================================================
    H1("8. Conclusion", "sec8")
    P(
        "Through systematic exploratory analysis and leak-free time-forward validation, this project identified and "
        "neutralised two decisive data pitfalls—regime-switching target leakage in quote_signal and 1.41% randomly "
        "corrupted rate labels—while designing a pricing model tailored to temporal extrapolation. Combining a "
        "spline-based ridge regression with market_index, linear drift, a 30-day quarter-end ramp, empirical-Bayes "
        "lane pooling, geographic nearest-neighbour city fallback, and a time-free LightGBM residual model reduces "
        f"two-month-ahead clean error to **{f2(FIN['MAPE_clean'])}% MAPE ({usd(FIN['MAE_clean'])} MAE)**—outperforming "
        f"the median-rate baseline ({f2(NAIVE['MAPE_clean'])}%) and raw-feature LightGBM ({f2(GB_Q['MAPE_clean'])}%–"
        f"{f2(GB_NQ['MAPE_clean'])}%) by more than 55%. Both validation_predictions.csv and the fixed December 2025 "
        "forecast pass score.py cleanly, and all source code, validation tables, figures, and documentation are "
        "reproducibly hosted on GitHub.",
        size=9.3, line=1.11, after=3,
    )

    # Note on chart colors kept intact for accuracy (subtle footnote-style closing note)
    p_note = doc.add_paragraph()
    p_note.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_note.paragraph_format.space_before = Pt(4)
    p_note.paragraph_format.space_after = Pt(0)
    set_p_borders(p_note, top=("single", 4, 2))
    add_rich_runs(
        p_note,
        "*Formatting Note:* All document theme elements, typography (Times New Roman), callout boxes, dividers, "
        "headers, footers, and tables use strictly black and white. Embedded diagnostic plots and the score.py "
        "December chart (Figure 4) are preserved verbatim to maintain exact fidelity to the generated outputs.",
        size_pt=8.0,
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"wrote {OUT_DOCX}")


if __name__ == "__main__":
    main()

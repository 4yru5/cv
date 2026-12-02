#!/usr/bin/env python3
"""Build cv.docx (Word version) from cv.tex.

cv.tex stays the single source of truth. This script swaps the LaTeX-only
layout macros for simpler ones that pandoc understands, converts with pandoc,
then tidies the result with python-docx (fonts, margins, borderless tables,
right-aligned dates).

    pip install python-docx   # pandoc must also be installed
    python3 build_docx.py     # writes cv.docx
"""
import re
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "cv.tex"
OUT = ROOT / "cv.docx"

# Word-friendly replacements for the custom macros in cv.tex. Each key is the
# name of a \newcommand / \newenvironment; its whole definition is replaced.
OVERRIDES = {
    "resumeProjectHeading": r"\newcommand{\resumeProjectHeading}[2]{\item[] #1 | #2}",
    "midcell": r"\newcommand{\midcell}[1]{#1}",
    "awardsTableRow": r"\newcommand{\awardsTableRow}[6]{#1 & #2 & #3 & #4 & #5 & #6 \\}",
    "awardsTable": (
        r"\newcommand{\awardsTable}[1]{\begin{tabular}{llllll}"
        r"\textbf{Name} & \textbf{Placing} & \textbf{Type} & \textbf{Scope} & "
        r"\textbf{Awarder} & \textbf{Year} \\ #1 \end{tabular}}"
    ),
}


def replace_definition(tex: str, name: str, new: str) -> str:
    """Replace `\\newcommand{\\name}...{body}` (balanced braces) with `new`."""
    m = re.search(r"\\newcommand\{\\" + name + r"\}(\[\d\])?\s*\{", tex)
    if not m:
        raise SystemExit(f"build_docx: macro \\{name} not found in cv.tex")
    depth, i = 1, m.end()
    while depth:
        depth += {"{": 1, "}": -1}.get(tex[i], 0)
        i += 1
    return tex[: m.start()] + new + tex[i:]


def prepare_tex() -> str:
    tex = SRC.read_text()
    for name, new in OVERRIDES.items():
        tex = replace_definition(tex, name, new)
    # Writeups use an empty \item[] wrapper that becomes a doubled bullet.
    tex = tex.replace("\\item[]\n  \\begin{resumeItemList}", "\\begin{resumeItemList}")
    tex = re.sub(r"\\input\{glyphtounicode\}|\\pdfgentounicode=1", "", tex)
    tex = tex.replace("\\hline", "").replace("\\newpage", "")
    tex = tex.replace("$|$", "|")  # header separators (math would become an equation)
    return tex


def set_borders(table, show: bool) -> None:
    tbl_pr = table._tbl.tblPr
    for old in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single" if show and edge in ("top", "bottom", "insideH") else "nil")
        if show:
            el.set(qn("w:sz"), "4")
            el.set(qn("w:color"), "BFBFBF")
        borders.append(el)
    tbl_pr.append(borders)


# Word rejects files whose property elements are out of schema order.
ORDER = {
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize "
    "tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook",
    "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr "
    "suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct "
    "topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind "
    "contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment "
    "textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
}


def schema_order(el) -> None:
    order = ORDER[el.tag.split("}")[1]].split()
    rank = {qn(f"w:{t}"): i for i, t in enumerate(order)}
    kids = sorted(el, key=lambda c: rank.get(c.tag, len(order)))
    for c in kids:
        el.append(c)


def fix_widths(table, widths) -> None:
    """Fixed layout so Word honours the column widths instead of autofitting."""
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    for tag in ("w:tblW", "w:tblLayout"):
        for old in tbl_pr.findall(qn(tag)):
            tbl_pr.remove(old)
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(sum(int(w.twips) for w in widths)))
    tbl_w.set(qn("w:type"), "dxa")
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    for old in tbl_pr.findall(qn("w:tblInd")):  # pandoc indents tables inside lists
        tbl_pr.remove(old)
    tbl_pr.append(tbl_w)
    tbl_pr.append(layout)
    for col, w in zip(tbl.tblGrid.findall(qn("w:gridCol")), widths):
        col.set(qn("w:w"), str(int(w.twips)))
    for row in table.rows:
        for cell, w in zip(row.cells, widths):
            cell.width = w


def tidy(path: Path) -> None:
    doc = Document(path)

    for section in doc.sections:
        section.page_height, section.page_width = Cm(29.7), Cm(21.0)
        section.top_margin = section.bottom_margin = Cm(1.5)
        section.left_margin = section.right_margin = Cm(1.6)

    for style in doc.styles:
        if style.type != 1:  # paragraph styles only
            continue
        font = style.font
        font.name = "Calibri"
        rpr = style.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.append(rfonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rfonts.set(qn(attr), "Calibri")
        for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            rfonts.attrib.pop(qn(attr), None)
        font.color.rgb = RGBColor(0, 0, 0)
        pf = style.paragraph_format
        pf.space_before, pf.space_after = Pt(0), Pt(2)
        if style.name.startswith("Heading 1"):
            font.size, font.bold = Pt(13), True
            pf.space_before, pf.space_after = Pt(10), Pt(3)
        elif style.name == "Title":
            font.size, font.bold = Pt(22), True
        else:
            font.size = Pt(10)

    # Section headings get a rule underneath, like the PDF.
    for p in doc.paragraphs:
        if p.style.name.startswith("Heading 1"):
            p_pr = p._p.get_or_add_pPr()
            bdr = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "000000")):
                bottom.set(qn(k), v)
            bdr.append(bottom)
            p_pr.append(bdr)

    for table in doc.tables:
        awards = len(table.columns) == 6
        set_borders(table, show=awards)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        for row in table.rows:
            for idx, cell in enumerate(row.cells):
                for p in cell.paragraphs:
                    p.paragraph_format.space_after = Pt(0)
                    if not awards and idx == len(row.cells) - 1:
                        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    if awards:
                        for run in p.runs:
                            run.font.size = Pt(9)
        widths = (
            (Cm(4.6), Cm(3.6), Cm(2.9), Cm(1.6), Cm(3.6), Cm(1.5))
            if awards
            else (Cm(12.3), Cm(5.5))  # heading tables: company | dates
        )
        fix_widths(table, widths)

    # Name and contact line at the top: centred, name large.
    for i, p in enumerate(doc.paragraphs):
        if p.style.name.startswith("Heading"):
            break
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(4)
        if i == 0:  # name, then a line break, then the contact details
            for run in p.runs:
                if run._r.find(qn("w:br")) is not None:
                    break
                run.font.size, run.font.bold, run.font.small_caps = Pt(22), True, True

    for el in doc.element.body.iter(qn("w:tblPr"), qn("w:pPr")):
        schema_order(el)

    doc.save(path)


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        tex_path = Path(tmp) / "cv.tex"
        tex_path.write_text(prepare_tex())
        subprocess.run(
            ["pandoc", str(tex_path), "--from=latex", "--to=docx", "-o", str(OUT)],
            check=True,
        )
    tidy(OUT)
    print(f"wrote {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()

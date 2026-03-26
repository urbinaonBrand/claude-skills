"""
Professional DOCX document generator.

Produces consulting-grade Word documents with precise typography,
clear information hierarchy, and fully editable output.

Usage:
    from lib.docx_generator import create_document
    create_document(spec, output_path)

Spec format: see create_document() docstring.
"""

import json
import sys
from pathlib import Path

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml


# ---------------------------------------------------------------------------
# Typography defaults — consulting-grade specs
# ---------------------------------------------------------------------------

FONTS = {
    "heading": "Georgia",
    "body": "Calibri",
}

SIZES = {
    "title": Pt(24),
    "subtitle": Pt(14),
    "h2": Pt(18),
    "h3": Pt(14),
    "h4": Pt(12),
    "body": Pt(11),
    "caption": Pt(9),
    "table_body": Pt(10),
    "table_header": Pt(10),
    "footer": Pt(9),
}

COLORS = {
    "heading": RGBColor(0x1A, 0x1A, 0x1A),      # near-black
    "body": RGBColor(0x33, 0x33, 0x33),           # dark gray — easier on eyes than pure black
    "subtitle": RGBColor(0x55, 0x55, 0x55),       # medium gray
    "accent": RGBColor(0x2B, 0x57, 0x9A),         # professional blue
    "table_header_bg": RGBColor(0x2B, 0x57, 0x9A),
    "table_header_text": RGBColor(0xFF, 0xFF, 0xFF),
    "table_alt_row": RGBColor(0xF2, 0xF5, 0xFA),  # light blue-gray
    "table_border": RGBColor(0xBF, 0xBF, 0xBF),
    "rule_line": RGBColor(0xCC, 0xCC, 0xCC),
}

MARGINS = {
    "top": Inches(1),
    "bottom": Inches(1),
    "left": Inches(1),
    "right": Inches(1),
}


# ---------------------------------------------------------------------------
# Style setup
# ---------------------------------------------------------------------------

def _setup_styles(doc):
    """Configure document-wide styles for consistent typography."""
    style = doc.styles

    # Normal (body text)
    normal = style["Normal"]
    normal.font.name = FONTS["body"]
    normal.font.size = SIZES["body"]
    normal.font.color.rgb = COLORS["body"]
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.widow_control = True

    # Headings
    for level, name in [(1, "Heading 1"), (2, "Heading 2"), (3, "Heading 3"), (4, "Heading 4")]:
        h = style[name]
        h.font.name = FONTS["heading"]
        h.font.color.rgb = COLORS["heading"]
        h.font.bold = True
        h.paragraph_format.keep_with_next = True
        h.paragraph_format.widow_control = True
        h.paragraph_format.line_spacing = 1.0

        if level == 1:
            h.font.size = SIZES["title"]
            h.paragraph_format.space_before = Pt(0)
            h.paragraph_format.space_after = Pt(4)
        elif level == 2:
            h.font.size = SIZES["h2"]
            h.paragraph_format.space_before = Pt(18)
            h.paragraph_format.space_after = Pt(6)
        elif level == 3:
            h.font.size = SIZES["h3"]
            h.paragraph_format.space_before = Pt(12)
            h.paragraph_format.space_after = Pt(6)
        elif level == 4:
            h.font.size = SIZES["h4"]
            h.paragraph_format.space_before = Pt(12)
            h.paragraph_format.space_after = Pt(4)

    return doc


def _setup_margins(doc):
    """Set professional margins on all sections."""
    for section in doc.sections:
        section.top_margin = MARGINS["top"]
        section.bottom_margin = MARGINS["bottom"]
        section.left_margin = MARGINS["left"]
        section.right_margin = MARGINS["right"]
    return doc


# ---------------------------------------------------------------------------
# Block renderers — each handles one content block type
# ---------------------------------------------------------------------------

def _add_title(doc, text):
    """Add document title (H1)."""
    p = doc.add_heading(text, level=1)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return p


def _add_subtitle(doc, text):
    """Add subtitle below the title."""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = FONTS["body"]
    run.font.size = SIZES["subtitle"]
    run.font.color.rgb = COLORS["subtitle"]
    run.font.italic = True
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.space_before = Pt(0)
    return p


def _add_rule(doc):
    """Add a thin horizontal rule for visual separation."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(12)
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="1" w:color="{_rgb_hex(COLORS["rule_line"])}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    return p


def _add_heading(doc, text, level=2):
    """Add a section heading (H2-H4)."""
    return doc.add_heading(text, level=level)


def _add_paragraph(doc, text, bold=False, italic=False, alignment=None):
    """Add a body paragraph with optional formatting."""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = FONTS["body"]
    run.font.size = SIZES["body"]
    run.font.color.rgb = COLORS["body"]
    run.bold = bold
    run.italic = italic
    if alignment:
        align_map = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
        }
        p.alignment = align_map.get(alignment, WD_ALIGN_PARAGRAPH.LEFT)
    return p


def _add_rich_paragraph(doc, runs_spec):
    """Add a paragraph with mixed formatting (bold/italic/normal within one paragraph).

    runs_spec: list of dicts with keys: text, bold, italic
    """
    p = doc.add_paragraph()
    for rs in runs_spec:
        run = p.add_run(rs.get("text", ""))
        run.font.name = FONTS["body"]
        run.font.size = SIZES["body"]
        run.font.color.rgb = COLORS["body"]
        run.bold = rs.get("bold", False)
        run.italic = rs.get("italic", False)
    return p


def _add_bullets(doc, items, level=0):
    """Add a bulleted list."""
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.clear()
        run = p.add_run(item)
        run.font.name = FONTS["body"]
        run.font.size = SIZES["body"]
        run.font.color.rgb = COLORS["body"]
        p.paragraph_format.space_after = Pt(3)
        if level > 0:
            p.paragraph_format.left_indent = Inches(0.5 * level)


def _add_numbered_list(doc, items):
    """Add a numbered list."""
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.clear()
        run = p.add_run(item)
        run.font.name = FONTS["body"]
        run.font.size = SIZES["body"]
        run.font.color.rgb = COLORS["body"]
        p.paragraph_format.space_after = Pt(3)


def _rgb_hex(rgb_color):
    """Convert RGBColor to hex string without #."""
    return f"{rgb_color[0]:02X}{rgb_color[1]:02X}{rgb_color[2]:02X}"


def _set_cell_shading(cell, color):
    """Set background shading on a table cell."""
    shading_elm = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{_rgb_hex(color)}" w:val="clear"/>'
    )
    cell._tc.get_or_add_tcPr().append(shading_elm)


def _set_cell_borders(cell, color_hex, size="4"):
    """Set borders on a table cell."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{size}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:left w:val="single" w:sz="{size}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="{size}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:right w:val="single" w:sz="{size}" w:space="0" w:color="{color_hex}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)


def _format_cell_text(cell, text, bold=False, color=None, size=None, alignment=None):
    """Format text within a table cell."""
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(str(text))
    run.font.name = FONTS["body"]
    run.font.size = size or SIZES["table_body"]
    run.font.color.rgb = color or COLORS["body"]
    run.bold = bold
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if alignment:
        align_map = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
        }
        p.alignment = align_map.get(alignment, WD_ALIGN_PARAGRAPH.LEFT)


def _add_table(doc, spec):
    """Add a professionally formatted table.

    spec: {
        "headers": ["Col 1", "Col 2", ...],
        "rows": [["val1", "val2", ...], ...],
        "column_widths": [2.0, 3.0, ...],  # optional, in inches
        "alignment": "left" | "center",     # optional
    }
    """
    headers = spec.get("headers", [])
    rows = spec.get("rows", [])
    col_widths = spec.get("column_widths")

    if not headers and not rows:
        return

    num_cols = len(headers) if headers else len(rows[0])
    num_rows = (1 if headers else 0) + len(rows)

    table = doc.add_table(rows=num_rows, cols=num_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER if spec.get("alignment") == "center" else WD_TABLE_ALIGNMENT.LEFT

    border_hex = _rgb_hex(COLORS["table_border"])

    # Set column widths
    if col_widths:
        for i, width in enumerate(col_widths):
            if i < num_cols:
                for row in table.rows:
                    row.cells[i].width = Inches(width)

    row_idx = 0

    # Header row
    if headers:
        for col_idx, header_text in enumerate(headers):
            cell = table.rows[0].cells[col_idx]
            _format_cell_text(cell, header_text, bold=True,
                            color=COLORS["table_header_text"],
                            size=SIZES["table_header"])
            _set_cell_shading(cell, COLORS["table_header_bg"])
            _set_cell_borders(cell, border_hex)
        row_idx = 1

    # Data rows
    for data_row in rows:
        for col_idx, value in enumerate(data_row):
            if col_idx >= num_cols:
                break
            cell = table.rows[row_idx].cells[col_idx]
            _format_cell_text(cell, value)
            _set_cell_borders(cell, border_hex)
            # Alternating row shading
            if (row_idx - (1 if headers else 0)) % 2 == 1:
                _set_cell_shading(cell, COLORS["table_alt_row"])
        row_idx += 1

    # Add spacing after table
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)

    return table


def _add_callout(doc, text, label="Note"):
    """Add a callout/highlight box — indented with accent bar."""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.4)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(8)

    # Add left border via XML
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:left w:val="single" w:sz="18" w:space="8" w:color="{_rgb_hex(COLORS["accent"])}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)

    if label:
        label_run = p.add_run(f"{label}: ")
        label_run.font.name = FONTS["body"]
        label_run.font.size = SIZES["body"]
        label_run.font.color.rgb = COLORS["accent"]
        label_run.bold = True

    text_run = p.add_run(text)
    text_run.font.name = FONTS["body"]
    text_run.font.size = SIZES["body"]
    text_run.font.color.rgb = COLORS["body"]

    return p


def _add_page_break(doc):
    """Insert a page break."""
    doc.add_page_break()


def _add_spacer(doc, pts=12):
    """Add vertical space."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(pts)


def _add_footer(doc, text):
    """Add footer text to all sections."""
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.clear()

        # Add thin line above footer
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="4" w:space="4" w:color="{_rgb_hex(COLORS["rule_line"])}"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)

        run = p.add_run(text)
        run.font.name = FONTS["body"]
        run.font.size = SIZES["footer"]
        run.font.color.rgb = COLORS["subtitle"]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _add_page_numbers(doc):
    """Add page numbers (Page X of Y) to footer."""
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        run = p.add_run("Page ")
        run.font.name = FONTS["body"]
        run.font.size = SIZES["footer"]
        run.font.color.rgb = COLORS["subtitle"]

        # Current page number field
        fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
        instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
        fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')

        run2 = p.add_run()
        run2._r.append(fldChar1)
        run3 = p.add_run()
        run3._r.append(instrText)
        run4 = p.add_run()
        run4._r.append(fldChar2)

        run5 = p.add_run(" of ")
        run5.font.name = FONTS["body"]
        run5.font.size = SIZES["footer"]
        run5.font.color.rgb = COLORS["subtitle"]

        # Total pages field
        fldChar3 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
        instrText2 = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> NUMPAGES </w:instrText>')
        fldChar4 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')

        run6 = p.add_run()
        run6._r.append(fldChar3)
        run7 = p.add_run()
        run7._r.append(instrText2)
        run8 = p.add_run()
        run8._r.append(fldChar4)


# ---------------------------------------------------------------------------
# Block dispatcher
# ---------------------------------------------------------------------------

BLOCK_HANDLERS = {
    "title": lambda doc, b: _add_title(doc, b["text"]),
    "subtitle": lambda doc, b: _add_subtitle(doc, b["text"]),
    "rule": lambda doc, b: _add_rule(doc),
    "heading": lambda doc, b: _add_heading(doc, b["text"], level=b.get("level", 2)),
    "paragraph": lambda doc, b: _add_paragraph(doc, b["text"],
                                                 bold=b.get("bold", False),
                                                 italic=b.get("italic", False),
                                                 alignment=b.get("alignment")),
    "rich_paragraph": lambda doc, b: _add_rich_paragraph(doc, b["runs"]),
    "bullets": lambda doc, b: _add_bullets(doc, b["items"], level=b.get("level", 0)),
    "numbered_list": lambda doc, b: _add_numbered_list(doc, b["items"]),
    "table": lambda doc, b: _add_table(doc, b),
    "callout": lambda doc, b: _add_callout(doc, b["text"], label=b.get("label", "Note")),
    "page_break": lambda doc, b: _add_page_break(doc),
    "spacer": lambda doc, b: _add_spacer(doc, pts=b.get("pts", 12)),
}


# ---------------------------------------------------------------------------
# Main entry point
# ---------------------------------------------------------------------------

def create_document(spec, output_path):
    """Create a professionally formatted Word document from a spec.

    Args:
        spec: dict with keys:
            - blocks: list of content blocks (required)
            - footer: str, footer text (optional)
            - page_numbers: bool, add page numbers (optional, default True)

        Each block is a dict with a "type" key and type-specific fields:
            - title: {type, text}
            - subtitle: {type, text}
            - rule: {type}
            - heading: {type, text, level (2-4)}
            - paragraph: {type, text, bold?, italic?, alignment?}
            - rich_paragraph: {type, runs: [{text, bold?, italic?}, ...]}
            - bullets: {type, items: [str, ...], level? (0+)}
            - numbered_list: {type, items: [str, ...]}
            - table: {type, headers: [...], rows: [[...], ...], column_widths?, alignment?}
            - callout: {type, text, label?}
            - page_break: {type}
            - spacer: {type, pts?}

        output_path: str or Path, where to save the .docx file

    Returns:
        Path to the created document
    """
    doc = Document()
    _setup_styles(doc)
    _setup_margins(doc)

    for block in spec.get("blocks", []):
        block_type = block.get("type")
        handler = BLOCK_HANDLERS.get(block_type)
        if handler:
            handler(doc, block)
        else:
            print(f"Warning: unknown block type '{block_type}', skipping")

    # Footer
    if spec.get("footer"):
        _add_footer(doc, spec["footer"])

    # Page numbers (default on)
    if spec.get("page_numbers", True):
        _add_page_numbers(doc)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))

    return output_path


# ---------------------------------------------------------------------------
# CLI interface — accepts JSON spec from stdin or file
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python docx_generator.py <output_path> [spec_file.json]")
        print("       If no spec file given, reads JSON from stdin.")
        sys.exit(1)

    output_path = sys.argv[1]

    if len(sys.argv) >= 3:
        spec_path = sys.argv[2]
        with open(spec_path) as f:
            spec = json.load(f)
    else:
        spec = json.load(sys.stdin)

    result = create_document(spec, output_path)
    print(f"Document created: {result}")

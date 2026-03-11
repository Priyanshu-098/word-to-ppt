"""
word_to_ppt.py — Convert a Word .docx file to a styled PowerPoint .pptx presentation.

Usage:
    python word_to_ppt.py <input.docx> [output.pptx]
"""

import sys
import os
from docx import Document
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from lxml import etree

# ---------------------------------------------------------------------------
# CONFIG — edit this dictionary to customise colours, fonts and transitions
# ---------------------------------------------------------------------------
CONFIG = {
    # --- Colours ---
    "title_bg_color": RGBColor(0x0D, 0x1B, 0x2A),       # dark navy
    "content_bg_color": RGBColor(0xF4, 0xF6, 0xF8),     # near-white
    "title_font_color": RGBColor(0xFF, 0xFF, 0xFF),      # white
    "content_font_color": RGBColor(0x1A, 0x1A, 0x2E),   # very dark blue
    "accent_color": RGBColor(0x00, 0xB4, 0xD8),         # bright cyan
    "table_header_bg": RGBColor(0x0D, 0x1B, 0x2A),      # dark navy
    "table_header_fg": RGBColor(0xFF, 0xFF, 0xFF),       # white
    # --- Fonts ---
    "title_font": "Calibri",
    "body_font": "Calibri",
    "title_font_size": Pt(36),
    "subtitle_font_size": Pt(20),
    "slide_title_size": Pt(28),
    "body_font_size": Pt(18),
    "slide_number_size": Pt(11),
    # --- Transitions ---
    # mode: "varied" | "fade" | "push" | "wipe" | "split" | "cut" | "cover" |
    #       "uncover" | "strips" | "blinds" | "checker" | "dissolve" | "comb" |
    #       "newsflash" | "randomBar" | "circle" | "diamond" | "plus" |
    #       "wedge" | "wheel" | "random"
    "transition_mode": "varied",
    "transition_duration": 700,     # milliseconds
    "transition_advance_time": None, # None = click to advance; int (ms) = auto-advance
}

# Transitions cycled in "varied" mode
VARIED_TRANSITIONS = [
    "fade", "push", "wipe", "cover", "split",
    "dissolve", "blinds", "checker", "strips",
]

# All supported transition names
ALL_TRANSITIONS = [
    "fade", "push", "wipe", "split", "cut", "cover", "uncover",
    "strips", "blinds", "checker", "dissolve", "comb", "newsflash",
    "randomBar", "circle", "diamond", "plus", "wedge", "wheel", "random",
]

# Slide dimensions — widescreen 16:9
SLIDE_WIDTH = Inches(13.33)
SLIDE_HEIGHT = Inches(7.5)


# ---------------------------------------------------------------------------
# Transition helper
# ---------------------------------------------------------------------------

def add_transition(slide, transition_type="fade", duration=700, advance_time=None):
    """Inject a <p:transition> element into a slide's XML.

    python-pptx does not natively support transitions, so we manipulate the
    underlying OOXML directly using lxml.
    """
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"

    attribs = {"spd": "med"}
    if duration:
        attribs["dur"] = str(duration)
    if advance_time is not None:
        attribs["advTm"] = str(advance_time)
        attribs["advClick"] = "0"
    else:
        attribs["advClick"] = "1"

    transition_el = etree.SubElement(
        slide._element,
        etree.QName(p_ns, "transition"),
        attribs,
    )

    if transition_type in ALL_TRANSITIONS:
        etree.SubElement(transition_el, etree.QName(p_ns, transition_type))

    return transition_el


def _pick_transition(index):
    """Return the transition type for a given slide index based on CONFIG."""
    mode = CONFIG["transition_mode"]
    if mode == "varied":
        return VARIED_TRANSITIONS[index % len(VARIED_TRANSITIONS)]
    if mode in ALL_TRANSITIONS:
        return mode
    return "fade"


# ---------------------------------------------------------------------------
# Background / shape helpers
# ---------------------------------------------------------------------------

def _set_bg_color(slide, color: RGBColor):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_textbox(slide, left, top, width, height, text, font_name, font_size,
                 bold=False, color=None, align=PP_ALIGN.LEFT, wrap=True):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = font_size
    run.font.bold = bold
    if color:
        run.font.color.rgb = color
    return txBox


def _add_rect(slide, left, top, width, height, fill_color):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape


# ---------------------------------------------------------------------------
# Slide builders
# ---------------------------------------------------------------------------

def _add_title_slide(prs, title_text, subtitle_text="Auto-generated from Word document"):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout
    _set_bg_color(slide, CONFIG["title_bg_color"])

    # Accent bar (horizontal, near top)
    _add_rect(
        slide,
        Inches(0), Inches(2.6),
        SLIDE_WIDTH, Inches(0.06),
        CONFIG["accent_color"],
    )

    # Title
    _add_textbox(
        slide,
        Inches(0.7), Inches(1.0),
        Inches(11.9), Inches(1.4),
        title_text,
        CONFIG["title_font"], CONFIG["title_font_size"],
        bold=True,
        color=CONFIG["title_font_color"],
        align=PP_ALIGN.CENTER,
    )

    # Subtitle
    _add_textbox(
        slide,
        Inches(0.7), Inches(2.8),
        Inches(11.9), Inches(0.8),
        subtitle_text,
        CONFIG["body_font"], CONFIG["subtitle_font_size"],
        color=CONFIG["accent_color"],
        align=PP_ALIGN.CENTER,
    )

    add_transition(
        slide, "fade",
        CONFIG["transition_duration"],
        CONFIG["transition_advance_time"],
    )
    return slide


def _add_content_slide(prs, title_text, bullet_points, slide_number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg_color(slide, CONFIG["content_bg_color"])

    # Left accent bar
    _add_rect(
        slide,
        Inches(0), Inches(0),
        Inches(0.12), SLIDE_HEIGHT,
        CONFIG["accent_color"],
    )

    # Title
    title_box = _add_textbox(
        slide,
        Inches(0.3), Inches(0.25),
        Inches(12.5), Inches(0.75),
        title_text,
        CONFIG["title_font"], CONFIG["slide_title_size"],
        bold=True,
        color=CONFIG["content_font_color"],
    )

    # Underline below title
    _add_rect(
        slide,
        Inches(0.3), Inches(1.05),
        Inches(12.5), Inches(0.04),
        CONFIG["accent_color"],
    )

    # Bullet points
    if bullet_points:
        txBox = slide.shapes.add_textbox(
            Inches(0.4), Inches(1.25),
            Inches(12.5), Inches(5.9),
        )
        tf = txBox.text_frame
        tf.word_wrap = True
        first = True
        for point in bullet_points:
            if not point.strip():
                continue
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.alignment = PP_ALIGN.LEFT
            run = p.add_run()
            run.text = f"\u2022  {point}"
            run.font.name = CONFIG["body_font"]
            run.font.size = CONFIG["body_font_size"]
            run.font.color.rgb = CONFIG["content_font_color"]

    # Slide number (bottom right)
    _add_textbox(
        slide,
        Inches(11.8), Inches(7.0),
        Inches(1.3), Inches(0.4),
        str(slide_number),
        CONFIG["body_font"], CONFIG["slide_number_size"],
        color=RGBColor(0x88, 0x88, 0x88),
        align=PP_ALIGN.RIGHT,
    )

    t_type = _pick_transition(slide_number - 1)
    add_transition(
        slide, t_type,
        CONFIG["transition_duration"],
        CONFIG["transition_advance_time"],
    )
    return slide


def _add_table_slide(prs, title_text, table_data, slide_number):
    """Add a slide containing a styled table."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg_color(slide, CONFIG["content_bg_color"])

    # Left accent bar
    _add_rect(
        slide,
        Inches(0), Inches(0),
        Inches(0.12), SLIDE_HEIGHT,
        CONFIG["accent_color"],
    )

    # Title
    _add_textbox(
        slide,
        Inches(0.3), Inches(0.25),
        Inches(12.5), Inches(0.75),
        title_text,
        CONFIG["title_font"], CONFIG["slide_title_size"],
        bold=True,
        color=CONFIG["content_font_color"],
    )

    # Underline below title
    _add_rect(
        slide,
        Inches(0.3), Inches(1.05),
        Inches(12.5), Inches(0.04),
        CONFIG["accent_color"],
    )

    if not table_data:
        return slide

    rows = len(table_data)
    cols = max(len(r) for r in table_data)
    if rows == 0 or cols == 0:
        return slide

    tbl_left = Inches(0.4)
    tbl_top = Inches(1.25)
    tbl_width = Inches(12.5)
    tbl_height = Inches(min(rows * 0.5, 5.8))

    table = slide.shapes.add_table(rows, cols, tbl_left, tbl_top, tbl_width, tbl_height).table

    for r_idx, row_data in enumerate(table_data):
        for c_idx, cell_text in enumerate(row_data):
            cell = table.cell(r_idx, c_idx)
            cell.text = str(cell_text) if cell_text is not None else ""
            tf = cell.text_frame
            tf.paragraphs[0].font.size = Pt(14)
            tf.paragraphs[0].font.name = CONFIG["body_font"]

            if r_idx == 0:
                # Header row styling
                cell.fill.solid()
                cell.fill.fore_color.rgb = CONFIG["table_header_bg"]
                tf.paragraphs[0].font.color.rgb = CONFIG["table_header_fg"]
                tf.paragraphs[0].font.bold = True
            else:
                tf.paragraphs[0].font.color.rgb = CONFIG["content_font_color"]

    # Slide number
    _add_textbox(
        slide,
        Inches(11.8), Inches(7.0),
        Inches(1.3), Inches(0.4),
        str(slide_number),
        CONFIG["body_font"], CONFIG["slide_number_size"],
        color=RGBColor(0x88, 0x88, 0x88),
        align=PP_ALIGN.RIGHT,
    )

    t_type = _pick_transition(slide_number - 1)
    add_transition(
        slide, t_type,
        CONFIG["transition_duration"],
        CONFIG["transition_advance_time"],
    )
    return slide


def _add_thankyou_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg_color(slide, CONFIG["title_bg_color"])

    _add_rect(
        slide,
        Inches(0), Inches(3.1),
        SLIDE_WIDTH, Inches(0.06),
        CONFIG["accent_color"],
    )

    _add_textbox(
        slide,
        Inches(0.7), Inches(1.8),
        Inches(11.9), Inches(1.2),
        "Thank You",
        CONFIG["title_font"], CONFIG["title_font_size"],
        bold=True,
        color=CONFIG["title_font_color"],
        align=PP_ALIGN.CENTER,
    )

    _add_textbox(
        slide,
        Inches(0.7), Inches(3.3),
        Inches(11.9), Inches(0.7),
        "Questions? Let\u2019s discuss!",
        CONFIG["body_font"], CONFIG["subtitle_font_size"],
        color=CONFIG["accent_color"],
        align=PP_ALIGN.CENTER,
    )

    add_transition(
        slide, "fade",
        CONFIG["transition_duration"],
        CONFIG["transition_advance_time"],
    )
    return slide


# ---------------------------------------------------------------------------
# Word document parser
# ---------------------------------------------------------------------------

def parse_word_document(file_path):
    """Parse a .docx file and return a list of slide descriptor dicts.

    Each dict has:
        type    : "content" | "table"
        title   : str
        content : list[str]   (for "content" slides)
        data    : list[list]  (for "table" slides)
    """
    if not os.path.exists(file_path):
        print(f"❌  Error: file not found — {file_path}", file=sys.stderr)
        sys.exit(1)

    doc = Document(file_path)
    slides = []
    current = None

    def _flush():
        nonlocal current
        if current is not None:
            slides.append(current)
            current = None

    for block in doc.element.body:
        tag = block.tag.split("}")[-1] if "}" in block.tag else block.tag

        if tag == "p":
            # It's a paragraph — find the matching python-docx Paragraph object
            para_xml = block
            # Reconstruct style name from XML
            style_id = ""
            pPr = block.find(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr"
            )
            if pPr is not None:
                pStyle = pPr.find(
                    "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pStyle"
                )
                if pStyle is not None:
                    style_id = pStyle.get(
                        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val",
                        "",
                    )

            # Collect all text runs in this paragraph
            ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            runs = block.findall(f".//{{{ns}}}r")
            text_parts = []
            bold_parts = []
            for r in runs:
                t = r.find(f"{{{ns}}}t")
                rPr = r.find(f"{{{ns}}}rPr")
                b = rPr.find(f"{{{ns}}}b") if rPr is not None else None
                if t is not None and t.text:
                    text_parts.append(t.text)
                    if b is not None:
                        bold_parts.append(t.text)

            text = "".join(text_parts).strip()
            if not text:
                continue

            is_heading = style_id.lower().startswith("heading") or style_id in (
                "1", "2", "3",
            )

            if is_heading:
                _flush()
                current = {"type": "content", "title": text, "content": []}
            else:
                # Emphasise bold text with a marker
                display_text = text
                if bold_parts:
                    display_text = f"➤ {text}"
                if current is None:
                    current = {"type": "content", "title": "Overview", "content": []}
                current["content"].append(display_text)

        elif tag == "tbl":
            _flush()
            ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            rows_data = []
            for tr in block.findall(f"{{{ns}}}tr"):
                row = []
                for tc in tr.findall(f"{{{ns}}}tc"):
                    cell_text = "".join(
                        t.text or ""
                        for t in tc.findall(f".//{{{ns}}}t")
                    ).strip()
                    row.append(cell_text)
                if row:
                    rows_data.append(row)
            if rows_data:
                title = rows_data[0][0]
                slides.append({"type": "table", "title": title, "data": rows_data})

    _flush()
    return slides


# ---------------------------------------------------------------------------
# Main presentation builder
# ---------------------------------------------------------------------------

def build_presentation(slides_data, doc_title="Presentation"):
    """Build and return a python-pptx Presentation from parsed slide data."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    # 1. Title slide
    print("  🎨  Adding title slide…")
    _add_title_slide(prs, doc_title, "Auto-generated from Word document")

    if not slides_data:
        print("  ⚠️   No content found in the Word document — adding a blank slide.")
        _add_content_slide(prs, "Overview", ["(No content found)"], 2)
        _add_thankyou_slide(prs)
        return prs

    slide_number = 2
    for item in slides_data:
        if item["type"] == "table":
            print(f"  📊  Adding table slide: {item['title']!r}")
            _add_table_slide(prs, item["title"], item["data"], slide_number)
        else:
            print(f"  📝  Adding content slide: {item['title']!r} ({len(item['content'])} points)")
            _add_content_slide(prs, item["title"], item["content"], slide_number)
        slide_number += 1

    # Closing thank-you slide
    print("  🙏  Adding Thank You slide…")
    _add_thankyou_slide(prs)

    return prs


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    if len(sys.argv) < 2:
        print("Usage: python word_to_ppt.py <input.docx> [output.pptx]")
        sys.exit(1)

    input_path = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) >= 3 else None

    if output_path is None:
        base = os.path.splitext(os.path.basename(input_path))[0]
        output_path = base + ".pptx"

    print(f"\n📖  Reading Word document: {input_path}")
    slides_data = parse_word_document(input_path)
    print(f"✅  Found {len(slides_data)} content section(s)\n")

    # Derive a document title from the first heading (if any)
    doc_title = "Presentation"
    if slides_data and slides_data[0]["type"] == "content":
        doc_title = slides_data[0]["title"]
        slides_data = slides_data[1:]  # first heading becomes the title slide

    print("🎨  Building PowerPoint presentation…")
    prs = build_presentation(slides_data, doc_title)

    prs.save(output_path)
    total_slides = len(prs.slides)
    print(f"\n✅  Saved {total_slides} slides → {output_path}\n")


if __name__ == "__main__":
    main()

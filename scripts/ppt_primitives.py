"""Reusable python-pptx primitives for the academic blue-crimson dual-card design system."""

from typing import List, Sequence, Tuple
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# Standardized Academic Blue-Crimson Palette
BLUE_PRIMARY = RGBColor(0x00, 0x70, 0xC0)
NAVY_BORDER = RGBColor(0x00, 0x4A, 0x8F)
CRIMSON = RGBColor(0xC0, 0x00, 0x00)
TEXT_DARK = RGBColor(0x11, 0x18, 0x27)
TEXT_MUTED = RGBColor(0x37, 0x41, 0x51)
EQ_BG = RGBColor(0xF3, 0xF8, 0xFD)
EQ_BORDER = RGBColor(0xC8, 0xDD, 0xF0)
DIVIDER_COLOR = RGBColor(0xE2, 0xEB, 0xF5)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# RunSpec: (text, font_name, size_pt, bold, color)
RunSpec = Tuple[str, str, float, bool, RGBColor]


def set_run(
    run,
    text: str,
    font_name: str = "微软雅黑",
    size_pt: float = 15.0,
    bold: bool = False,
    color: RGBColor = TEXT_DARK,
    italic: bool = False,
):
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color


def remove_alternate_content(slide) -> int:
    """Remove hidden <mc:AlternateContent> XML nodes (e.g. legacy OMML equation boxes)."""
    sp_tree = slide.shapes._spTree
    removed = 0
    for el in list(sp_tree):
        if el.tag.split("}")[-1] == "AlternateContent":
            sp_tree.remove(el)
            removed += 1
    return removed


def add_divider(slide, left_in: float, top_in: float, width_in: float, color: RGBColor = DIVIDER_COLOR):
    """Add a subtle horizontal hairline divider."""
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(0.012),
    )
    line.fill.solid()
    line.fill.fore_color.rgb = color
    line.line.fill.background()
    return line


def add_equation_panel(
    slide,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    lines: Sequence[Sequence[RunSpec]],
    space_after_pt: float = 6.0,
):
    """Add a pale-blue rounded equation box with centered Cambria Math equations."""
    box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
    )
    box.adjustments[0] = 0.08
    box.fill.solid()
    box.fill.fore_color.rgb = EQ_BG
    box.line.color.rgb = EQ_BORDER
    box.line.width = Pt(1.0)

    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.12)
    tf.margin_right = Inches(0.12)
    tf.margin_top = Inches(0.06)
    tf.margin_bottom = Inches(0.06)
    tf.clear()

    for idx, line_runs in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(space_after_pt if idx < len(lines) - 1 else 0)
        for txt, fname, fsize, fbold, fcol in line_runs:
            set_run(p.add_run(), txt, fname, fsize, fbold, fcol)
    return box


def add_kv_grid(
    slide,
    left_in: float,
    top_in: float,
    sym_width_in: float,
    desc_width_in: float,
    row_height_in: float,
    row_gap_in: float,
    rows: Sequence[Tuple[str, RGBColor, Sequence[RunSpec]]],
    sym_font_size: float = 16.5,
):
    """Add a structured 2-column symbol-to-description grid with hairline dividers."""
    total_w = sym_width_in + desc_width_in - 0.04
    for idx, (sym, sym_color, desc_runs) in enumerate(rows):
        y = top_in + idx * (row_height_in + row_gap_in)
        if idx > 0:
            add_divider(slide, left_in + 0.02, y - row_gap_in / 2.0, total_w)

        tb_sym = slide.shapes.add_textbox(Inches(left_in), Inches(y), Inches(sym_width_in), Inches(row_height_in))
        tfs = tb_sym.text_frame
        tfs.word_wrap = False
        tfs.vertical_anchor = MSO_ANCHOR.MIDDLE
        tfs.margin_left = Inches(0.02)
        tfs.margin_right = Inches(0.02)
        tfs.margin_top = 0
        tfs.margin_bottom = 0
        ps = tfs.paragraphs[0]
        ps.alignment = PP_ALIGN.LEFT
        set_run(ps.add_run(), sym, "Cambria Math", sym_font_size, True, sym_color)

        tb_desc = slide.shapes.add_textbox(
            Inches(left_in + sym_width_in), Inches(y), Inches(desc_width_in), Inches(row_height_in)
        )
        tfd = tb_desc.text_frame
        tfd.word_wrap = True
        tfd.vertical_anchor = MSO_ANCHOR.MIDDLE
        tfd.margin_left = Inches(0.04)
        tfd.margin_right = Inches(0.04)
        tfd.margin_top = 0
        tfd.margin_bottom = 0
        pd = tfd.paragraphs[0]
        pd.alignment = PP_ALIGN.LEFT
        for txt, fname, fsize, fbold, fcol in desc_runs:
            set_run(pd.add_run(), txt, fname, fsize, fbold, fcol)


def add_numbered_card_list(
    slide,
    left_in: float,
    top_in: float,
    width_in: float,
    row_height_in: float,
    row_gap_in: float,
    items: Sequence[Tuple[str, str, Sequence[RunSpec]]],
    badge_size_in: float = 0.32,
):
    """Add an evenly distributed numbered badge list with hairline dividers."""
    for idx, (num, title, body_runs) in enumerate(items):
        y = top_in + idx * (row_height_in + row_gap_in)
        if idx > 0:
            add_divider(slide, left_in, y - row_gap_in / 2.0, width_in)

        badge = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(left_in),
            Inches(y + 0.08),
            Inches(badge_size_in),
            Inches(badge_size_in),
        )
        badge.fill.solid()
        badge.fill.fore_color.rgb = BLUE_PRIMARY
        badge.line.fill.background()
        tfb = badge.text_frame
        tfb.vertical_anchor = MSO_ANCHOR.MIDDLE
        tfb.margin_left = 0
        tfb.margin_right = 0
        tfb.margin_top = 0
        tfb.margin_bottom = 0
        pb = tfb.paragraphs[0]
        pb.alignment = PP_ALIGN.CENTER
        set_run(pb.add_run(), num, "微软雅黑", 13.5, True, WHITE)

        text_left = left_in + badge_size_in + 0.10
        text_w = width_in - badge_size_in - 0.10
        tb = slide.shapes.add_textbox(Inches(text_left), Inches(y + 0.02), Inches(text_w), Inches(row_height_in - 0.02))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = Inches(0.02)
        tf.margin_right = Inches(0.02)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = 0

        pt = tf.paragraphs[0]
        pt.space_after = Pt(3)
        set_run(pt.add_run(), title, "微软雅黑", 16, True, BLUE_PRIMARY)

        pbody = tf.add_paragraph()
        pbody.space_after = Pt(0)
        pbody.line_spacing = 1.18
        for txt, fname, fsize, fbold, fcol in body_runs:
            set_run(pbody.add_run(), txt, fname, fsize, fbold, fcol)

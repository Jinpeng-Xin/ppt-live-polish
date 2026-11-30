"""Golden Example: Authentic Monograph-Grade Academic Slide (Slide 18 - PHS Overview).

Demonstrates the 'Hard Frame + Flexible Canvas' + 'Anti-AI-Slop' aesthetic:
- Pure white canvas, native sharp-cornered 1pt #004A8F cards & 20pt #0070C0 headers
- Exact Slide 16/17/19 lead parity: pos=(0.43,1.14), w=12.47, 27pt Bold, 114% line spacing
- Left card: crisp 1.5pt vector lineage schematic (Hamiltonian + Bond Graph -> PHS) + 18pt bold thesis
- Right card: 4 spacious, high-contrast academic points (18.5pt headline + 15.5pt crisp 1-line body)
- ZERO rounded sub-cards, ZERO tinted fills, ZERO pill badges, ZERO watermark numbers, ZERO solid red fills
"""

import copy
import os
import sys
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

SKILL_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(SKILL_DIR, "scripts"))
import ppt_primitives as P

BLUE = RGBColor(0x00, 0x70, 0xC0)
NAVY = RGBColor(0x00, 0x4A, 0x8F)
RED = RGBColor(0xC0, 0x00, 0x00)
BLACK = RGBColor(0x00, 0x00, 0x00)
INK = RGBColor(0x11, 0x18, 0x27)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HAIRLINE = RGBColor(0xDC, 0xE6, 0xF2)


def add_line_seg(slide, x_in, y_in, w_in, h_in, color=NAVY):
    seg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in)
    )
    seg.fill.solid()
    seg.fill.fore_color.rgb = color
    seg.line.fill.background()
    seg.shadow.inherit = False
    return seg


def clone_shape(src_shape, dst_slide):
    el = copy.deepcopy(src_shape._element)
    dst_slide.shapes._spTree.append(el)
    return dst_slide.shapes[-1]


def build_golden_slide18(pptx_path: str):
    prs = Presentation(pptx_path)
    s17 = prs.slides[16]  # Native template reference
    slide = prs.slides[17]  # Slide 18

    # 1. Keep ONLY native '标题' and '导语'; remove everything else cleanly
    P.remove_alternate_content(slide)
    for sh in list(slide.shapes):
        if sh.name not in ("标题", "导语"):
            sh._element.getparent().remove(sh._element)

    # 2. Enforce exact native Lead Paragraph (pos=(0.43,1.14), w=12.47, 27pt Bold, 1.14 spacing)
    lead = next(sh for sh in slide.shapes if sh.name == "导语")
    lead.left = Inches(0.43)
    lead.top = Inches(1.14)
    lead.width = Inches(12.47)
    lead.height = Inches(1.18)
    tf = lead.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    tf.clear()
    p = tf.paragraphs[0]
    p.line_spacing = 1.14
    p.space_after = Pt(0)
    P.set_run(p.add_run(), "端口哈密顿系统（PHS）融合", "微软雅黑", 27, True, BLUE)
    P.set_run(p.add_run(), "哈密顿力学", "微软雅黑", 27, True, RED)
    P.set_run(p.add_run(), "与", "微软雅黑", 27, True, BLUE)
    P.set_run(p.add_run(), "键合图", "微软雅黑", 27, True, RED)
    P.set_run(p.add_run(), "，是以总能量为核心的开放多物理场建模框架。", "微软雅黑", 27, True, BLUE)

    # 3. Clone native sharp-cornered '卡片' & '卡片标题' directly from Slide 17
    ref_header = next(sh for sh in s17.shapes if sh.name == "卡片标题")
    ref_card = next(sh for sh in s17.shapes if sh.name == "卡片")

    HEADER_TOP = Inches(2.48)
    HEADER_H = Inches(0.50)
    BODY_TOP = Inches(2.98)
    BODY_H = Inches(4.00)  # Bottom strictly at 6.98"

    cols = [
        (Inches(0.42), Inches(6.39), "理论源流与物理内核"),
        (Inches(7.03), Inches(5.89), "学术界公认的四大核心优势"),
    ]
    for left, width, title_txt in cols:
        hdr = clone_shape(ref_header, slide)
        hdr.left = left
        hdr.top = HEADER_TOP
        hdr.width = width
        hdr.height = HEADER_H
        htf = hdr.text_frame
        htf.vertical_anchor = MSO_ANCHOR.MIDDLE
        htf.clear()
        hp = htf.paragraphs[0]
        hp.alignment = PP_ALIGN.CENTER
        hp.line_spacing = 1.20
        P.set_run(hp.add_run(), title_txt, "微软雅黑", 20, True, WHITE)

        card = clone_shape(ref_card, slide)
        card.left = left
        card.top = BODY_TOP
        card.width = width
        card.height = BODY_H
        card.text_frame.clear()

    # ================================================================
    # 4. Left Card: Crisp Vector Lineage Schematic + 18pt Monograph Thesis
    # ================================================================
    # Two sharp-cornered source boxes (pure white fill, 1.5pt #004A8F border)
    def add_sharp_box(l_in, t_in, w_in, h_in, border_color, title_txt, sub_runs, title_color=BLACK):
        box = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(l_in), Inches(t_in), Inches(w_in), Inches(h_in)
        )
        box.fill.solid()
        box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = border_color
        box.line.width = Pt(1.5)
        box.shadow.inherit = False
        btf = box.text_frame
        btf.word_wrap = True
        btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        btf.margin_left = Inches(0.10)
        btf.margin_right = Inches(0.10)
        btf.margin_top = Inches(0.04)
        btf.margin_bottom = Inches(0.04)
        btf.clear()
        p1 = btf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        p1.space_after = Pt(4)
        P.set_run(p1.add_run(), title_txt, "微软雅黑", 17.5, True, title_color)
        p2 = btf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        p2.space_after = Pt(0)
        for txt, fn, sz, bd, col in sub_runs:
            P.set_run(p2.add_run(), txt, fn, sz, bd, col)
        return box

    add_sharp_box(
        0.68, 3.22, 2.38, 0.88, NAVY,
        "哈密顿力学",
        [
            ("总储能 ", "微软雅黑", 14.5, False, INK),
            ("H(x)", "Cambria Math", 15.5, True, RED),
            (" 守恒内核", "微软雅黑", 14.5, False, INK),
        ],
    )
    add_sharp_box(
        0.68, 4.30, 2.38, 0.88, NAVY,
        "键合图理论",
        [
            ("功率端口 ", "微软雅黑", 14.5, False, INK),
            ("(u, y)", "Cambria Math", 15.5, True, BLUE),
            (" 互联", "微软雅黑", 14.5, False, INK),
        ],
    )

    # Orthogonal 1.5pt merging lines (exact engineering diagram style, zero clunky block arrows)
    line_t = 0.022
    add_line_seg(slide, 3.06, 3.65, 0.28, line_t, NAVY)     # top horizontal stub
    add_line_seg(slide, 3.06, 4.73, 0.28, line_t, NAVY)     # bottom horizontal stub
    add_line_seg(slide, 3.34, 3.65, line_t, 1.102, NAVY)    # vertical spine
    add_line_seg(slide, 3.34, 4.19, 0.34, line_t, NAVY)     # rightward stem into PHS box

    # Centerpiece PHS sharp black box (echoes Slide 19's crisp 1.5pt black equation box)
    phs_box = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(3.68), Inches(3.48), Inches(2.86), Inches(1.44)
    )
    phs_box.fill.solid()
    phs_box.fill.fore_color.rgb = WHITE
    phs_box.line.color.rgb = BLACK
    phs_box.line.width = Pt(1.75)
    phs_box.shadow.inherit = False
    ptf = phs_box.text_frame
    ptf.word_wrap = True
    ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
    ptf.margin_left = Inches(0.08)
    ptf.margin_right = Inches(0.08)
    ptf.clear()
    pp1 = ptf.paragraphs[0]
    pp1.alignment = PP_ALIGN.CENTER
    pp1.space_after = Pt(6)
    P.set_run(pp1.add_run(), "端口哈密顿系统（PHS）", "微软雅黑", 17.5, True, BLUE)

    pp2 = ptf.add_paragraph()
    pp2.alignment = PP_ALIGN.CENTER
    pp2.space_after = Pt(6)
    P.set_run(pp2.add_run(), "H(x)", "Cambria Math", 17, True, RED)
    P.set_run(pp2.add_run(), " + (J, R) + (u, y)", "Cambria Math", 17, True, BLACK)

    pp3 = ptf.add_paragraph()
    pp3.alignment = PP_ALIGN.CENTER
    pp3.space_after = Pt(0)
    P.set_run(pp3.add_run(), "开放多物理场统一骨架", "微软雅黑", 14.5, True, INK)

    # Hairline divider + Heavy 17.5pt Monograph Summary Statements
    add_line_seg(slide, 0.68, 5.38, 5.86, 0.014, HAIRLINE)

    thesis_tb = slide.shapes.add_textbox(Inches(0.68), Inches(5.52), Inches(5.86), Inches(1.30))
    ttf = thesis_tb.text_frame
    ttf.word_wrap = True
    ttf.vertical_anchor = MSO_ANCHOR.MIDDLE
    ttf.margin_left = 0
    ttf.margin_right = 0
    ttf.margin_top = 0
    ttf.margin_bottom = 0
    ttf.clear()

    tp1 = ttf.paragraphs[0]
    tp1.space_after = Pt(12)
    tp1.line_spacing = 1.18
    P.set_run(tp1.add_run(), "•  ", "微软雅黑", 17.5, True, BLUE)
    P.set_run(tp1.add_run(), "由 ", "微软雅黑", 17.5, True, BLACK)
    P.set_run(tp1.add_run(), "van der Schaft", "Cambria Math", 18, True, BLACK)
    P.set_run(tp1.add_run(), " 与 ", "微软雅黑", 17.5, True, BLACK)
    P.set_run(tp1.add_run(), "Maschke", "Cambria Math", 18, True, BLACK)
    P.set_run(tp1.add_run(), " 提出，贯通力学与网络热力学", "微软雅黑", 17.5, True, BLACK)

    tp2 = ttf.add_paragraph()
    tp2.space_after = Pt(0)
    tp2.line_spacing = 1.18
    P.set_run(tp2.add_run(), "•  ", "微软雅黑", 17.5, True, BLUE)
    P.set_run(tp2.add_run(), "统一刻画", "微软雅黑", 17.5, True, BLACK)
    P.set_run(tp2.add_run(), "储能", "微软雅黑", 17.5, True, RED)
    P.set_run(tp2.add_run(), "、", "微软雅黑", 17.5, True, BLACK)
    P.set_run(tp2.add_run(), "无损互联", "微软雅黑", 17.5, True, BLUE)
    P.set_run(tp2.add_run(), "、", "微软雅黑", 17.5, True, BLACK)
    P.set_run(tp2.add_run(), "耗散", "微软雅黑", 17.5, True, BLUE)
    P.set_run(tp2.add_run(), "与", "微软雅黑", 17.5, True, BLACK)
    P.set_run(tp2.add_run(), "外部功率端口", "微软雅黑", 17.5, True, BLUE)

    # ================================================================
    # 5. Right Card: 4 High-Gravitas Numbered Points (No badges/watermarks/sub-cards)
    # ================================================================
    points = [
        ("1. ", "内禀无源性与稳定性", "由结构直接导出能量耗散律（见下页），无需构造 Lyapunov 函数"),
        ("2. ", "模块化可组合性", "Dirac 结构互联封闭，多物理场耦合后仍保持标准 PHS 形式"),
        ("3. ", "保结构离散与降阶", "结合辛几何与离散梯度法，离散与降阶后仍严格保结构"),
        ("4. ", "物理可解释性与控制", "参数具有明确物理意义，直接支撑能量整形与阻尼注入"),
    ]

    r_top = 3.12
    r_h = 0.88
    r_gap = 0.08
    for idx, (num_str, head_str, body_str) in enumerate(points):
        y = r_top + idx * (r_h + r_gap)
        if idx > 0:
            add_line_seg(slide, 7.26, y - r_gap / 2.0, 5.42, 0.014, HAIRLINE)

        tb = slide.shapes.add_textbox(Inches(7.26), Inches(y), Inches(5.46), Inches(r_h))
        rtf = tb.text_frame
        rtf.word_wrap = True
        rtf.vertical_anchor = MSO_ANCHOR.MIDDLE
        rtf.margin_left = 0
        rtf.margin_right = 0
        rtf.margin_top = 0
        rtf.margin_bottom = 0
        rtf.clear()

        p_head = rtf.paragraphs[0]
        p_head.space_after = Pt(4)
        P.set_run(p_head.add_run(), num_str, "微软雅黑", 18.5, True, BLUE)
        P.set_run(p_head.add_run(), head_str, "微软雅黑", 18.5, True, BLACK)

        p_body = rtf.add_paragraph()
        p_body.space_after = Pt(0)
        p_body.line_spacing = 1.16
        P.set_run(p_body.add_run(), body_str, "微软雅黑", 15, False, INK)

    prs.save(pptx_path)
    print(f"Saved golden Slide 18 -> {pptx_path}")


if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else r"d:\Projects\【物质流-信息流-能量流】\课题六进展汇报_第18页_v4.pptx"
    build_golden_slide18(target)

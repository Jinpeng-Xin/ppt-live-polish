"""Golden Example: Authentic Slide-15-Native Heavy Academic Style (Slide 18 - PHS Overview).

Clones the exact native shapes ('卡片标题', '卡片', '脉络', '脉络说明', '结论') directly from Slide 15:
- Exact Lead parity: pos=(0.43,1.14), w=12.47, 27pt Bold, 114% spacing
- Asymmetric 35:65 dual-card layout (top=2.42 header, 2.94-6.41 body) matching Slide 14/15
- Left card: 3-stage solid-bar lineage blocks (#0070C0 -> #0070C0 -> #C00000 breakthrough) + bold #000000 1-line statements
- Right card: 2x2 grid using the exact same native #0070C0 solid-bar header + white bordered bold #000000 body
- Bottom full-bleed #0070C0 conclusion anchor bar (28pt Bold white + #FFFF00 highlight)
"""

import copy
import os
import sys
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

SKILL_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(SKILL_DIR, "scripts"))
import ppt_primitives as P

BLUE = RGBColor(0x00, 0x70, 0xC0)
RED = RGBColor(0xC0, 0x00, 0x00)
BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
YELLOW = RGBColor(0xFF, 0xFF, 0x00)


def clone_shape(src_shape, dst_slide):
    el = copy.deepcopy(src_shape._element)
    dst_slide.shapes._spTree.append(el)
    return dst_slide.shapes[-1]


def build_golden_slide18(pptx_path: str):
    prs = Presentation(pptx_path)
    s15 = prs.slides[14]  # Slide 15 native template source
    slide = prs.slides[17]  # Slide 18

    # 1. Keep ONLY native '标题' and '导语'
    P.remove_alternate_content(slide)
    for sh in list(slide.shapes):
        if sh.name not in ("标题", "导语"):
            sh._element.getparent().remove(sh._element)

    # 2. Native Lead Paragraph (pos=(0.43,1.14), w=12.47, 27pt Bold, 114% spacing)
    lead = next(sh for sh in slide.shapes if sh.name == "导语")
    lead.left = Inches(0.43)
    lead.top = Inches(1.14)
    lead.width = Inches(12.47)
    lead.height = Inches(1.12)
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

    # Grab native template shapes from Slide 15
    ref_hdr = next(sh for sh in s15.shapes if sh.name == "卡片标题")
    ref_card = next(sh for sh in s15.shapes if sh.name == "卡片")
    ref_bar_blue = [sh for sh in s15.shapes if sh.name == "脉络"][0]
    ref_bar_red = [sh for sh in s15.shapes if sh.name == "脉络"][2]
    ref_desc = [sh for sh in s15.shapes if sh.name == "脉络说明"][0]
    ref_footer = next(sh for sh in s15.shapes if sh.name == "结论")

    # 3. Dual Asymmetric Native Cards (matching Slide 14/15: top=2.42, body 2.94-6.41)
    left_x, left_w = 0.42, 4.35
    right_x, right_w = 5.02, 7.90

    for x, w, title_txt in [
        (left_x, left_w, "理论发展脉络"),
        (right_x, right_w, "学术界公认的四大核心优势"),
    ]:
        hdr = clone_shape(ref_hdr, slide)
        hdr.left, hdr.top, hdr.width, hdr.height = Inches(x), Inches(2.42), Inches(w), Inches(0.53)
        htf = hdr.text_frame
        htf.vertical_anchor = MSO_ANCHOR.MIDDLE
        htf.clear()
        hp = htf.paragraphs[0]
        hp.alignment = PP_ALIGN.CENTER
        hp.line_spacing = 1.20
        P.set_run(hp.add_run(), title_txt, "微软雅黑", 20, True, WHITE)

        card = clone_shape(ref_card, slide)
        card.left, card.top, card.width, card.height = Inches(x), Inches(2.94), Inches(w), Inches(3.47)
        card.text_frame.clear()

    # 4. Left Card: 3 Native Two-Tone Lineage Blocks (cloned from Slide 15 '脉络' + '脉络说明')
    lineage = [
        (ref_bar_blue, "哈密顿力学", "（分析力学）", "以总储能 H(x) 刻画无损守恒演化"),
        (ref_bar_blue, "键合图理论", "（Paynter，1961）", "以功率端口 (u, y) 表达跨域互联"),
        (ref_bar_red, "端口哈密顿系统", "（van der Schaft 等）", "统一储能、无损互联、耗散与端口"),
    ]
    block_tops = [3.14, 4.22, 5.31]
    bx, bw = left_x + 0.19, left_w - 0.38

    for (ref_bar, main_t, sub_t, desc_t), y in zip(lineage, block_tops):
        bar = clone_shape(ref_bar, slide)
        bar.left, bar.top, bar.width, bar.height = Inches(bx), Inches(y), Inches(bw), Inches(0.42)
        btf = bar.text_frame
        btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        btf.clear()
        bp = btf.paragraphs[0]
        bp.alignment = PP_ALIGN.CENTER
        P.set_run(bp.add_run(), main_t, "微软雅黑", 16, True, WHITE)
        P.set_run(bp.add_run(), sub_t, "微软雅黑", 13, True, WHITE)

        desc = clone_shape(ref_desc, slide)
        desc.left, desc.top, desc.width, desc.height = Inches(bx), Inches(y + 0.42), Inches(bw), Inches(0.47)
        dtf = desc.text_frame
        dtf.vertical_anchor = MSO_ANCHOR.MIDDLE
        dtf.clear()
        dp = dtf.paragraphs[0]
        dp.alignment = PP_ALIGN.CENTER
        P.set_run(dp.add_run(), desc_t, "微软雅黑", 14, True, BLACK)

    # 5. Right Card: 2x2 Grid Using Exact Same Native Solid-Bar + White-Bordered Bold Body
    advantages = [
        ("01  内禀无源性与自动稳定", ["结构直接导出耗散律（见下页）", "无需事后构造 Lyapunov 函数"]),
        ("02  模块化可组合性", ["Dirac 结构在互联下严格封闭", "多物理场耦合保持标准 PHS 形式"]),
        ("03  保结构离散与降阶", ["结合辛几何与离散梯度数值法", "离散降阶后严格保持守恒与耗散"]),
        ("04  物理可解释性与控制", ["矩阵与参数对应明确物理量", "直接支撑能量整形与阻尼注入"]),
    ]

    pad_x = 0.24
    gap_x = 0.24
    cell_w = (right_w - 2 * pad_x - gap_x) / 2.0  # ~3.59"
    row_tops = [3.14, 4.78]
    hdr_h = 0.44
    body_h = 0.96

    for idx, (head_txt, body_lines) in enumerate(advantages):
        r, c = idx // 2, idx % 2
        cx = right_x + pad_x + c * (cell_w + gap_x)
        cy = row_tops[r]

        bar = clone_shape(ref_bar_blue, slide)
        bar.left, bar.top, bar.width, bar.height = Inches(cx), Inches(cy), Inches(cell_w), Inches(hdr_h)
        btf = bar.text_frame
        btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        btf.clear()
        bp = btf.paragraphs[0]
        bp.alignment = PP_ALIGN.CENTER
        P.set_run(bp.add_run(), head_txt, "微软雅黑", 16, True, WHITE)

        desc = clone_shape(ref_desc, slide)
        desc.left, desc.top, desc.width, desc.height = Inches(cx), Inches(cy + hdr_h), Inches(cell_w), Inches(body_h)
        dtf = desc.text_frame
        dtf.word_wrap = True
        dtf.vertical_anchor = MSO_ANCHOR.MIDDLE
        dtf.margin_left = Inches(0.14)
        dtf.margin_right = Inches(0.14)
        dtf.clear()
        for li, line_txt in enumerate(body_lines):
            dp = dtf.paragraphs[0] if li == 0 else dtf.add_paragraph()
            dp.alignment = PP_ALIGN.CENTER
            dp.space_after = Pt(4 if li == 0 else 0)
            P.set_run(dp.add_run(), line_txt, "微软雅黑", 14.5, True, BLACK)

    # 6. Bottom Full-Bleed Native Conclusion Anchor Bar (cloned directly from Slide 15 '结论')
    footer = clone_shape(ref_footer, slide)
    footer.left, footer.top, footer.width, footer.height = Inches(0.0), Inches(6.71), Inches(13.333), Inches(0.79)
    ftf = footer.text_frame
    ftf.vertical_anchor = MSO_ANCHOR.MIDDLE
    ftf.clear()
    fp = ftf.paragraphs[0]
    fp.alignment = PP_ALIGN.CENTER
    P.set_run(fp.add_run(), "核心定位：以总能量为核心，统一刻画", "微软雅黑", 28, True, WHITE)
    P.set_run(fp.add_run(), "储能—互联—耗散—端口", "微软雅黑", 28, True, YELLOW)

    prs.save(pptx_path)
    print(f"Saved Slide-15-native golden Slide 18 -> {pptx_path}")


if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else r"d:\Projects\【物质流-信息流-能量流】\课题六进展汇报_第18页_v4.pptx"
    build_golden_slide18(target)

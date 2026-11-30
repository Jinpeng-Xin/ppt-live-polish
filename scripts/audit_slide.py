"""Non-restrictive pre-flight auditor for slides built under the Hard Frame + Flexible Canvas spec.

Checks ONLY hard template invariants (header/lead parity, safe content bounds, minimum readable
font size, hidden <mc:AlternateContent> remnants, and severe text-box overlaps) without restricting
creative layout choices inside the content zone.
"""

import argparse
import json
import sys
from pptx import Presentation

EMU_PER_IN = 914400.0


def _bbox(shape):
    l = shape.left / EMU_PER_IN
    t = shape.top / EMU_PER_IN
    r = (shape.left + shape.width) / EMU_PER_IN
    b = (shape.top + shape.height) / EMU_PER_IN
    return (l, t, r, b)


def _overlap_area(a, b):
    dx = max(0.0, min(a[2], b[2]) - max(a[0], b[0]))
    dy = max(0.0, min(a[3], b[3]) - max(a[1], b[1]))
    return dx * dy


def audit_slide(pptx_path: str, slide_num: int):
    prs = Presentation(pptx_path)
    slide = prs.slides[slide_num - 1]
    issues = []

    # 1. Hidden <mc:AlternateContent> check
    alt_nodes = [el for el in slide.shapes._spTree if el.tag.split("}")[-1] == "AlternateContent"]
    if alt_nodes:
        issues.append({
            "severity": "WARN",
            "code": "ALTERNATE_CONTENT_PRESENT",
            "msg": f"Slide {slide_num} contains {len(alt_nodes)} <mc:AlternateContent> XML node(s) invisible to python-pptx slide.shapes; verify they do not overlap new shapes.",
        })

    # 2. Check header & lead invariants + safe zone + font floors
    has_banner = any(sh.name == "结论" for sh in slide.shapes)
    max_bottom = 6.60 if has_banner else 7.05
    text_boxes = []

    for sh in slide.shapes:
        l, t, r, b = _bbox(sh)
        szs = []
        if sh.has_text_frame and sh.text_frame.text.strip():
            for p in sh.text_frame.paragraphs:
                for run in p.runs:
                    if run.font.size:
                        szs.append(round(run.font.size.pt, 1))

        if sh.name == "导语":
            if abs(l - 0.43) > 0.05 or abs(t - 1.14) > 0.08:
                issues.append({
                    "severity": "ERROR",
                    "code": "LEAD_POS_DRIFT",
                    "msg": f"导语 pos=({l:.2f},{t:.2f}) drifts from template invariant (0.43, 1.14).",
                })
            if szs and any(abs(s - 27.0) > 0.5 for s in szs):
                issues.append({
                    "severity": "ERROR",
                    "code": "LEAD_FONT_SIZE_DRIFT",
                    "msg": f"导语 font sizes {szs} differ from template invariant 27.0 pt.",
                })
            # Check extra spaces around Chinese highlight transitions
            txt = sh.text_frame.text
            if "  " in txt:
                issues.append({
                    "severity": "WARN",
                    "code": "LEAD_DOUBLE_SPACE",
                    "msg": "导语 contains consecutive spaces.",
                })
            continue

        if sh.name == "卡片标题":
            if szs and any(abs(s - 20.0) > 0.5 for s in szs):
                issues.append({
                    "severity": "WARN",
                    "code": "CARD_HEADER_FONT_DRIFT",
                    "msg": f"卡片标题 font sizes {szs} differ from template invariant 20.0 pt.",
                })

        if sh.name not in ("标题", "结论"):
            if l < 0.35 or r > 13.00 or b > max_bottom:
                issues.append({
                    "severity": "ERROR",
                    "code": "OUT_OF_SAFE_ZONE",
                    "msg": f"Shape {sh.name!r} bbox=({l:.2f},{t:.2f},{r:.2f},{b:.2f}) exceeds safe zone (x in [0.35,13.00], bottom <= {max_bottom:.2f}).",
                })

        if szs and min(szs) < 12.0:
            issues.append({
                "severity": "WARN",
                "code": "FONT_TOO_SMALL",
                "msg": f"Shape {sh.name!r} has tiny font size {min(szs)} pt (< 12 pt floor).",
            })

        # Collect non-container text shapes for overlap checking
        if sh.has_text_frame and sh.text_frame.text.strip() and sh.name not in ("卡片",):
            text_boxes.append((sh.name, (l, t, r, b), sh.text_frame.text.strip()[:25]))

    # 2.5 Anti-AI-Slop structural checks (ban SaaS rounded bento grids, solid red banners, block arrows)
    rounded_count = 0
    for sh in slide.shapes:
        if sh.name in ("标题", "导语", "卡片", "卡片标题", "结论"):
            continue
        try:
            auto_type = sh.auto_shape_type
        except Exception:
            auto_type = None
        tname = str(auto_type) if auto_type is not None else ""
        if "ROUNDED_RECTANGLE" in tname:
            rounded_count += 1
        if "ARROW" in tname:
            issues.append({
                "severity": "WARN",
                "code": "AI_SLOP_BLOCK_ARROW",
                "msg": f"Shape {sh.name!r} uses a block arrow ({tname}); prefer clean thin connectors or pure typographic hierarchy.",
            })
        # Check solid crimson (#C00000) large shape fill (allow native Slide-15 '脉络' narrow breakthrough header bar h <= 0.46")
        try:
            if sh.fill.type == 1 and sh.fill.fore_color.rgb and str(sh.fill.fore_color.rgb).upper() == "C00000":
                w_in = sh.width / EMU_PER_IN
                h_in = sh.height / EMU_PER_IN
                if sh.name != "脉络" and h_in > 0.48 and w_in * h_in > 0.50:
                    issues.append({
                        "severity": "ERROR",
                        "code": "AI_SLOP_SOLID_RED_FILL",
                        "msg": f"Shape {sh.name!r} uses large solid #C00000 fill ({w_in:.2f}x{h_in:.2f} in); reserve #C00000 for text/math emphasis or narrow Slide-15 '脉络' header bar.",
                    })
        except Exception:
            pass

    if rounded_count >= 3:
        issues.append({
            "severity": "ERROR",
            "code": "AI_SLOP_ROUNDED_BENTO",
            "msg": f"Detected {rounded_count} rounded-rectangle sub-cards/pills; avoid AI Bento-grid cards and pill badges, use crisp sharp-cornered white frames.",
        })

    # 3. Severe text-box overlap check
    for i in range(len(text_boxes)):
        for j in range(i + 1, len(text_boxes)):
            n1, b1, t1 = text_boxes[i]
            n2, b2, t2 = text_boxes[j]
            area = _overlap_area(b1, b2)
            if area > 0.08:
                issues.append({
                    "severity": "ERROR",
                    "code": "TEXT_OVERLAP",
                    "msg": f"Text shapes {n1!r} ({t1!r}) and {n2!r} ({t2!r}) overlap by {area:.2f} sq.in.",
                })

    return {
        "pptx": pptx_path,
        "slide": slide_num,
        "passed": not any(x["severity"] == "ERROR" for x in issues),
        "error_count": sum(1 for x in issues if x["severity"] == "ERROR"),
        "warning_count": sum(1 for x in issues if x["severity"] == "WARN"),
        "issues": issues,
    }


def main():
    parser = argparse.ArgumentParser(description="Audit a slide against hard template invariants.")
    parser.add_argument("pptx", help="Path to .pptx file")
    parser.add_argument("slide", type=int, help="1-based slide number")
    args = parser.parse_args()

    report = audit_slide(args.pptx, args.slide)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    sys.exit(0 if report["passed"] else 1)


if __name__ == "__main__":
    main()

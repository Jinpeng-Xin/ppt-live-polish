"""powerpoint-com MCP Server: Live real-time PowerPoint editing via Windows COM.

Connects directly to the user's running desktop Microsoft PowerPoint instance
(via win32com.client.GetActiveObject("PowerPoint.Application")) so every edit—
including multi-stop gradients, shadows, glow, soft edges, freeforms, native
OMML cloning, and animations—appears live in the PowerPoint window with zero
file-lock errors and full Ctrl+Z undo support.
"""

import json
import traceback
from typing import Any, Dict, List, Optional, Union

import pythoncom
import win32com.client
from mcp.server.fastmcp import FastMCP

mcp = FastMCP("powerpoint-com")

PT_PER_IN = 72.0

# Common MsoAutoShapeType constants
SHAPE_TYPES = {
    "rectangle": 1,
    "rounded_rectangle": 5,
    "oval": 9,
    "diamond": 4,
    "right_arrow": 33,
    "left_arrow": 34,
    "up_arrow": 35,
    "down_arrow": 36,
    "chevron": 52,
    "pentagon": 51,
}

ALIGN_MAP = {
    "left": 1,
    "center": 2,
    "right": 3,
    "justify": 4,
}


def hex_to_bgr(hex_color: str) -> int:
    """Convert '#RRGGBB' or 'RRGGBB' to Office COM BGR integer."""
    s = hex_color.strip().lstrip("#")
    if len(s) != 6:
        raise ValueError(f"Invalid hex color: {hex_color!r}")
    r = int(s[0:2], 16)
    g = int(s[2:4], 16)
    b = int(s[4:6], 16)
    return r + (g << 8) + (b << 16)


def bgr_to_hex(bgr: int) -> str:
    r = bgr & 0xFF
    g = (bgr >> 8) & 0xFF
    b = (bgr >> 16) & 0xFF
    return f"#{r:02X}{g:02X}{b:02X}"


def _get_ppt():
    """Attach to the running desktop PowerPoint instance."""
    try:
        return win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception as e:
        raise RuntimeError(
            "无法连接到正在运行的桌面 PowerPoint 实例（GetActiveObject 失败）。"
            "请确认桌面已打开 Microsoft PowerPoint，且本 MCP Server 运行在您的桌面会话中。"
            f"原始错误: {e}"
        )


def _get_pres(ppt, presentation_name: str = ""):
    if ppt.Presentations.Count == 0:
        raise RuntimeError("PowerPoint 中当前没有打开任何演示文稿。")
    if not presentation_name:
        return ppt.ActivePresentation
    for i in range(1, ppt.Presentations.Count + 1):
        p = ppt.Presentations.Item(i)
        if presentation_name.lower() in p.Name.lower() or presentation_name.lower() in p.FullName.lower():
            return p
    raise RuntimeError(f"未找到匹配 {presentation_name!r} 的已打开演示文稿。")


def _get_slide(ppt, pres, slide_num: int = 0):
    if slide_num and slide_num > 0:
        return pres.Slides.Item(slide_num)
    try:
        return ppt.ActiveWindow.View.Slide
    except Exception:
        return pres.Slides.Item(1)


def _find_shape(slide, shape_ref: Union[str, int]):
    if isinstance(shape_ref, int) or (isinstance(shape_ref, str) and shape_ref.isdigit()):
        return slide.Shapes.Item(int(shape_ref))
    for i in range(1, slide.Shapes.Count + 1):
        sh = slide.Shapes.Item(i)
        if sh.Name == shape_ref:
            return sh
    raise RuntimeError(f"幻灯片中未找到形状: {shape_ref!r}")


def _apply_effects(
    shape,
    fill_hex: Optional[str] = None,
    fill_transparency: Optional[float] = None,
    gradient_stops: Optional[List[Dict[str, Any]]] = None,
    gradient_angle: float = 0.0,
    line_hex: Optional[str] = None,
    line_width_pt: Optional[float] = None,
    no_line: bool = False,
    shadow: Optional[Dict[str, Any]] = None,
    glow: Optional[Dict[str, Any]] = None,
    soft_edge_pt: Optional[float] = None,
):
    # Fill: multi-stop gradient takes precedence over solid fill
    if gradient_stops and len(gradient_stops) >= 2:
        # 1 = msoGradientHorizontal, 1 = variant 1
        shape.Fill.TwoColorGradient(1, 1)
        shape.Fill.GradientAngle = float(gradient_angle)
        stops = shape.Fill.GradientStops
        # Set first two stops, then insert additional stops
        for idx, st in enumerate(gradient_stops):
            col = hex_to_bgr(st["color_hex"])
            pos = float(st.get("position", idx / max(1, len(gradient_stops) - 1)))
            trans = float(st.get("transparency", 0.0))
            if idx < 2:
                item = stops.Item(idx + 1)
                item.Color.RGB = col
                item.Position = pos
                item.Transparency = trans
            else:
                stops.Insert(col, pos, trans)
    elif fill_hex is not None:
        if fill_hex.lower() == "none":
            shape.Fill.Visible = 0
        else:
            shape.Fill.Visible = -1
            shape.Fill.Solid()
            shape.Fill.ForeColor.RGB = hex_to_bgr(fill_hex)
            if fill_transparency is not None:
                shape.Fill.Transparency = float(fill_transparency)

    # Border line
    if no_line:
        shape.Line.Visible = 0
    else:
        if line_hex is not None:
            shape.Line.Visible = -1
            shape.Line.ForeColor.RGB = hex_to_bgr(line_hex)
        if line_width_pt is not None:
            shape.Line.Visible = -1
            shape.Line.Weight = float(line_width_pt)

    # Shadow
    if shadow is not None:
        if shadow.get("enabled", True):
            shape.Shadow.Visible = -1
            if "blur_pt" in shadow:
                shape.Shadow.Blur = float(shadow["blur_pt"])
            if "offset_x_pt" in shadow:
                shape.Shadow.OffsetX = float(shadow["offset_x_pt"])
            if "offset_y_pt" in shadow:
                shape.Shadow.OffsetY = float(shadow["offset_y_pt"])
            if "transparency" in shadow:
                shape.Shadow.Transparency = float(shadow["transparency"])
            if "color_hex" in shadow:
                shape.Shadow.ForeColor.RGB = hex_to_bgr(shadow["color_hex"])
        else:
            shape.Shadow.Visible = 0

    # Glow
    if glow is not None:
        shape.Glow.Radius = float(glow.get("radius_pt", 6.0))
        if "color_hex" in glow:
            shape.Glow.Color.RGB = hex_to_bgr(glow["color_hex"])
        if "transparency" in glow:
            shape.Glow.Transparency = float(glow["transparency"])

    # Soft edge
    if soft_edge_pt is not None:
        shape.SoftEdge.Radius = float(soft_edge_pt)


@mcp.tool()
def list_presentations() -> str:
    """List all currently open presentations in the desktop PowerPoint window."""
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        active_name = ppt.ActivePresentation.Name if ppt.Presentations.Count > 0 else None
        active_slide = None
        try:
            active_slide = ppt.ActiveWindow.View.Slide.SlideIndex
        except Exception:
            pass
        items = []
        for i in range(1, ppt.Presentations.Count + 1):
            p = ppt.Presentations.Item(i)
            items.append({
                "index": i,
                "name": p.Name,
                "full_name": p.FullName,
                "slides": p.Slides.Count,
                "is_active": p.Name == active_name,
            })
        return json.dumps({"active_slide": active_slide, "presentations": items}, ensure_ascii=False, indent=2)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def goto_slide(slide_num: int, presentation_name: str = "") -> str:
    """Jump the active PowerPoint window to a specific 1-based slide number."""
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        pres.Windows.Item(1).Activate()
        ppt.ActiveWindow.View.GotoSlide(slide_num)
        return json.dumps({"ok": True, "presentation": pres.Name, "slide": slide_num}, ensure_ascii=False)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def inspect_slide(slide_num: int = 0, presentation_name: str = "") -> str:
    """Inspect all shapes (name, geometry in inches, fill, text) on the active or specified slide."""
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        slide = _get_slide(ppt, pres, slide_num)
        shapes_out = []
        for i in range(1, slide.Shapes.Count + 1):
            sh = slide.Shapes.Item(i)
            txt = ""
            try:
                if sh.HasTextFrame and sh.TextFrame.HasText:
                    txt = sh.TextFrame.TextRange.Text.replace("\r", " | ")[:100]
            except Exception:
                pass
            fill_info = None
            try:
                if sh.Fill.Visible:
                    fill_info = {"type": sh.Fill.Type, "color": bgr_to_hex(sh.Fill.ForeColor.RGB)}
            except Exception:
                pass
            shapes_out.append({
                "index": i,
                "name": sh.Name,
                "type": sh.Type,
                "left_in": round(sh.Left / PT_PER_IN, 3),
                "top_in": round(sh.Top / PT_PER_IN, 3),
                "width_in": round(sh.Width / PT_PER_IN, 3),
                "height_in": round(sh.Height / PT_PER_IN, 3),
                "fill": fill_info,
                "text": txt,
            })
        return json.dumps({
            "presentation": pres.Name,
            "slide": slide.SlideIndex,
            "shape_count": len(shapes_out),
            "shapes": shapes_out,
        }, ensure_ascii=False, indent=2)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def add_shape_with_style(
    slide_num: int,
    shape_type: str,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    text: str = "",
    font_name: str = "微软雅黑",
    font_size_pt: float = 16.0,
    font_bold: bool = False,
    font_color_hex: str = "#111827",
    align: str = "left",
    fill_hex: Optional[str] = None,
    fill_transparency: Optional[float] = None,
    gradient_stops: Optional[List[Dict[str, Any]]] = None,
    gradient_angle: float = 0.0,
    line_hex: Optional[str] = None,
    line_width_pt: Optional[float] = None,
    no_line: bool = False,
    shadow: Optional[Dict[str, Any]] = None,
    glow: Optional[Dict[str, Any]] = None,
    soft_edge_pt: Optional[float] = None,
    name: str = "",
    presentation_name: str = "",
) -> str:
    """Add a styled shape or textbox with optional multi-stop gradient, shadow, glow, and soft edge."""
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        slide = _get_slide(ppt, pres, slide_num)

        l, t, w, h = left_in * PT_PER_IN, top_in * PT_PER_IN, width_in * PT_PER_IN, height_in * PT_PER_IN
        if shape_type.lower() == "textbox":
            sh = slide.Shapes.AddTextbox(1, l, t, w, h)
        else:
            st_id = SHAPE_TYPES.get(shape_type.lower(), 1)
            sh = slide.Shapes.AddShape(st_id, l, t, w, h)

        if name:
            sh.Name = name

        _apply_effects(
            sh,
            fill_hex=fill_hex,
            fill_transparency=fill_transparency,
            gradient_stops=gradient_stops,
            gradient_angle=gradient_angle,
            line_hex=line_hex,
            line_width_pt=line_width_pt,
            no_line=no_line,
            shadow=shadow,
            glow=glow,
            soft_edge_pt=soft_edge_pt,
        )

        if text:
            tr = sh.TextFrame.TextRange
            tr.Text = text
            tr.Font.Name = font_name
            tr.Font.NameFarEast = font_name
            tr.Font.Size = float(font_size_pt)
            tr.Font.Bold = -1 if font_bold else 0
            tr.Font.Color.RGB = hex_to_bgr(font_color_hex)
            tr.ParagraphFormat.Alignment = ALIGN_MAP.get(align.lower(), 1)

        return json.dumps({"ok": True, "slide": slide.SlideIndex, "shape_name": sh.Name}, ensure_ascii=False)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def apply_gradient_and_effects(
    slide_num: int,
    shape_ref: str,
    fill_hex: Optional[str] = None,
    fill_transparency: Optional[float] = None,
    gradient_stops: Optional[List[Dict[str, Any]]] = None,
    gradient_angle: float = 0.0,
    line_hex: Optional[str] = None,
    line_width_pt: Optional[float] = None,
    no_line: bool = False,
    shadow: Optional[Dict[str, Any]] = None,
    glow: Optional[Dict[str, Any]] = None,
    soft_edge_pt: Optional[float] = None,
    presentation_name: str = "",
) -> str:
    """Apply multi-stop gradients, transparency, border, shadow, glow, or soft edge to an existing shape."""
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        slide = _get_slide(ppt, pres, slide_num)
        sh = _find_shape(slide, shape_ref)
        _apply_effects(
            sh,
            fill_hex=fill_hex,
            fill_transparency=fill_transparency,
            gradient_stops=gradient_stops,
            gradient_angle=gradient_angle,
            line_hex=line_hex,
            line_width_pt=line_width_pt,
            no_line=no_line,
            shadow=shadow,
            glow=glow,
            soft_edge_pt=soft_edge_pt,
        )
        return json.dumps({"ok": True, "slide": slide.SlideIndex, "shape_name": sh.Name}, ensure_ascii=False)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def clone_shape_from_slide(
    src_slide_num: int,
    src_shape_ref: str,
    dst_slide_num: int,
    left_in: Optional[float] = None,
    top_in: Optional[float] = None,
    width_in: Optional[float] = None,
    height_in: Optional[float] = None,
    presentation_name: str = "",
) -> str:
    """Losslessly copy & paste a native shape (including OMML equations & grouped vector graphics) via COM."""
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        src_slide = _get_slide(ppt, pres, src_slide_num)
        dst_slide = _get_slide(ppt, pres, dst_slide_num)
        src_sh = _find_shape(src_slide, src_shape_ref)
        src_sh.Copy()
        pasted = dst_slide.Shapes.Paste().Item(1)
        if left_in is not None:
            pasted.Left = left_in * PT_PER_IN
        if top_in is not None:
            pasted.Top = top_in * PT_PER_IN
        if width_in is not None:
            pasted.Width = width_in * PT_PER_IN
        if height_in is not None:
            pasted.Height = height_in * PT_PER_IN
        return json.dumps({"ok": True, "dst_slide": dst_slide.SlideIndex, "shape_name": pasted.Name}, ensure_ascii=False)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def delete_shape(slide_num: int, shape_ref: str, presentation_name: str = "") -> str:
    """Delete a shape by name or 1-based index from a slide."""
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        slide = _get_slide(ppt, pres, slide_num)
        sh = _find_shape(slide, shape_ref)
        sname = sh.Name
        sh.Delete()
        return json.dumps({"ok": True, "deleted": sname, "slide": slide.SlideIndex}, ensure_ascii=False)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def run_com_script(code: str, slide_num: int = 0, presentation_name: str = "") -> str:
    """Execute a Python PowerPoint COM script directly against the live open presentation.

    Pre-injected variables:
      ppt   - active PowerPoint.Application
      pres  - target Presentation
      slide - target Slide (1-based slide_num or currently active slide)
      IN    - 72.0 (points per inch)
      rgb   - hex_to_bgr("#0070C0") helper
      result - dict you can populate to return structured output
    """
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        slide = _get_slide(ppt, pres, slide_num)
        env = {
            "ppt": ppt,
            "pres": pres,
            "slide": slide,
            "IN": PT_PER_IN,
            "rgb": hex_to_bgr,
            "hex_to_bgr": hex_to_bgr,
            "bgr_to_hex": bgr_to_hex,
            "result": {},
        }
        exec(code, env)
        return json.dumps({"ok": True, "slide": slide.SlideIndex, "result": env.get("result", {})}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"ok": False, "error": str(e), "traceback": traceback.format_exc()[-1000:]}, ensure_ascii=False)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def add_equation(
    slide_num: int,
    equation_text: str,
    left_in: float,
    top_in: float,
    width_in: float = 5.0,
    height_in: float = 0.8,
    font_size_pt: float = 20.0,
    color_hex: str = "#000000",
    align: str = "center",
    presentation_name: str = "",
) -> str:
    """Insert a math equation textbox in PowerPoint (Cambria Math, optionally converting UnicodeMath to native OMML)."""
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        slide = _get_slide(ppt, pres, slide_num)

        tb = slide.Shapes.AddTextbox(
            1, left_in * PT_PER_IN, top_in * PT_PER_IN, width_in * PT_PER_IN, height_in * PT_PER_IN
        )
        tb.Line.Visible = 0
        tb.Fill.Visible = 0
        tf = tb.TextFrame2
        tf.WordWrap = -1
        tr = tf.TextRange
        tr.Text = equation_text
        tr.Font.Name = "Cambria Math"
        tr.Font.NameAscii = "Cambria Math"
        tr.Font.Size = float(font_size_pt)
        tr.Font.Bold = -1
        tr.Font.Fill.ForeColor.RGB = hex_to_bgr(color_hex)
        tr.ParagraphFormat.Alignment = ALIGN_MAP.get(align.lower(), 2)

        # Attempt native OMML conversion via PowerPoint MathZones if available
        omml_converted = False
        try:
            pres.Windows.Item(1).Activate()
            ppt.ActiveWindow.View.GotoSlide(slide.SlideIndex)
            tb.Select()
            tr.Select()
            ppt.CommandBars.ExecuteMso("EquationInsertNew")
            omml_converted = True
        except Exception:
            pass

        return json.dumps({
            "ok": True,
            "slide": slide.SlideIndex,
            "shape_name": tb.Name,
            "omml_converted": omml_converted,
        }, ensure_ascii=False)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def export_slide_image(
    slide_num: int = 0,
    output_path: str = "",
    width: int = 1920,
    height: int = 1080,
    presentation_name: str = "",
) -> str:
    """Export the live active or specified slide to a high-res PNG directly from PowerPoint for visual inspection."""
    import os
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        slide = _get_slide(ppt, pres, slide_num)
        if not output_path:
            output_path = os.path.join(os.path.dirname(pres.FullName), f"_slide_{slide.SlideIndex}_preview.png")
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        slide.Export(os.path.abspath(output_path), "PNG", int(width), int(height))
        return json.dumps({"ok": True, "slide": slide.SlideIndex, "output_path": os.path.abspath(output_path)}, ensure_ascii=False)
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def save_presentation(presentation_name: str = "") -> str:
    """Save the currently open presentation in PowerPoint directly (zero file-lock errors)."""
    pythoncom.CoInitialize()
    try:
        ppt = _get_ppt()
        pres = _get_pres(ppt, presentation_name)
        pres.Save()
        return json.dumps({"ok": True, "saved": pres.FullName}, ensure_ascii=False)
    finally:
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    mcp.run()

"""Headless PowerPoint COM slide exporter with atomic PNG + meta.json updates."""

import argparse
import json
import os
import time
import pythoncom
import win32com.client


def export_slide(
    pptx_path: str,
    slide_num: int,
    out_dir: str,
    width: int = 1920,
    height: int = 1080,
    filename: str = "slide_preview.png",
    write_meta: bool = True,
) -> str:
    pptx_abs = os.path.abspath(pptx_path)
    out_dir_abs = os.path.abspath(out_dir)
    os.makedirs(out_dir_abs, exist_ok=True)

    stem, ext = os.path.splitext(filename)
    tmp_png = os.path.join(out_dir_abs, f"{stem}_tmp{ext or '.png'}")
    final_png = os.path.join(out_dir_abs, filename)
    meta_path = os.path.join(out_dir_abs, "meta.json")

    pythoncom.CoInitialize()
    ppt = None
    pres = None
    try:
        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        # Open(FileName, ReadOnly=True, Untitled=False, WithWindow=False)
        pres = ppt.Presentations.Open(pptx_abs, True, False, False)
        slide = pres.Slides(slide_num)
        slide.Export(tmp_png, "PNG", width, height)
        pres.Close()
        pres = None
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if ppt is not None:
            try:
                ppt.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    os.replace(tmp_png, final_png)
    if write_meta:
        meta = {
            "file": os.path.basename(pptx_abs),
            "slide": slide_num,
            "updated_at": time.strftime("%H:%M:%S"),
            "version": int(time.time() * 1000),
        }
        with open(meta_path, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False)
    return final_png


def main():
    parser = argparse.ArgumentParser(description="Export a PowerPoint slide via headless COM.")
    parser.add_argument("pptx", help="Path to the .pptx file")
    parser.add_argument("slide", type=int, help="1-based slide number")
    parser.add_argument("out_dir", help="Output directory for PNG and meta.json")
    parser.add_argument("--width", type=int, default=1920)
    parser.add_argument("--height", type=int, default=1080)
    parser.add_argument("--filename", default="slide_preview.png")
    parser.add_argument("--no-meta", action="store_true", help="Skip writing meta.json")
    args = parser.parse_args()

    out_path = export_slide(
        args.pptx,
        args.slide,
        args.out_dir,
        width=args.width,
        height=args.height,
        filename=args.filename,
        write_meta=not args.no_meta,
    )
    print(f"Exported slide {args.slide} -> {out_path}")


if __name__ == "__main__":
    main()

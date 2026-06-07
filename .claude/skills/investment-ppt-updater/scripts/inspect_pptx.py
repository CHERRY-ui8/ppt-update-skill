"""
inspect_pptx.py — Analyze PPTX structure and output a detailed JSON report.

For each slide, the script identifies:
  - slide number
  - slide title (largest text or first text element)
  - all shapes with their type, position, size, and text
  - tables with full cell data
  - charts
  - images count

Usage:
    python inspect_pptx.py <input.pptx> <output.json>

If no arguments are provided, defaults:
    input:  input/template.pptx
    output: intermediate/template_structure.json
"""

import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Emu


def shape_type_name(shape) -> str:
    """Get a human-readable shape type name."""
    try:
        return str(shape.shape_type).split(".")[-1] if shape.shape_type else "unknown"
    except Exception:
        return "unknown"


def extract_text(shape) -> str:
    """Safely extract text from a shape."""
    if not hasattr(shape, "text_frame"):
        return ""
    try:
        return shape.text_frame.text.strip()
    except Exception:
        return ""


def emu_to_cm(value) -> float:
    """Convert EMU to centimeters."""
    if value is None:
        return None
    try:
        return round(Emu(value).cm, 2)
    except Exception:
        return round(value / 360000, 2)


def extract_paragraphs(shape) -> list:
    """Extract paragraph-level text with formatting hints."""
    if not hasattr(shape, "text_frame"):
        return []
    paragraphs = []
    try:
        for para in shape.text_frame.paragraphs:
            runs_text = "".join(run.text for run in para.runs)
            text = para.text.strip()
            if text:
                paragraphs.append({
                    "text": text,
                    "runs_text": runs_text,
                    "level": para.level,
                })
    except Exception:
        pass
    return paragraphs


def inspect_pptx(pptx_path: str, out_path: str) -> dict:
    """Analyze the PPTX and write a JSON structure report."""
    pptx = Path(pptx_path)
    if not pptx.exists():
        raise FileNotFoundError(f"PPTX file not found: {pptx_path}")

    prs = Presentation(str(pptx))
    slides_data = []

    for idx, slide in enumerate(prs.slides, start=1):
        slide_info = {
            "slide_number": idx,
            "shapes": [],
            "texts": [],
            "tables": [],
            "charts": [],
            "images": 0,
        }

        for s_idx, shape in enumerate(slide.shapes, start=1):
            stype = shape_type_name(shape)
            info = {
                "shape_index": s_idx,
                "name": shape.name,
                "type": stype,
                "has_text": hasattr(shape, "text_frame"),
                "text": extract_text(shape),
                "paragraphs": extract_paragraphs(shape),
                "left_cm": emu_to_cm(shape.left),
                "top_cm": emu_to_cm(shape.top),
                "width_cm": emu_to_cm(shape.width),
                "height_cm": emu_to_cm(shape.height),
            }

            # Collect text elements for quick reference
            if info["text"]:
                slide_info["texts"].append({
                    "shape_index": s_idx,
                    "text": info["text"][:200],  # truncate for readability
                    "full_text": info["text"],
                })

            # Extract table data
            if getattr(shape, "has_table", False):
                table_data = []
                table = shape.table
                for row_idx, row in enumerate(table.rows):
                    row_data = []
                    for cell in row.cells:
                        row_data.append(cell.text.strip())
                    table_data.append(row_data)
                slide_info["tables"].append({
                    "shape_index": s_idx,
                    "rows": len(table.rows),
                    "cols": len(table.columns),
                    "data": table_data,
                })

            # Detect charts
            if getattr(shape, "has_chart", False):
                chart_type = str(shape.chart.chart_type) if shape.chart else "unknown"
                slide_info["charts"].append({
                    "shape_index": s_idx,
                    "name": shape.name,
                    "chart_type": chart_type,
                })

            # Count images
            if "PICTURE" in stype.upper():
                slide_info["images"] += 1

            slide_info["shapes"].append(info)

        slides_data.append(slide_info)

    result = {
        "pptx_path": pptx_path,
        "slide_count": len(prs.slides),
        "slide_size": {
            "width_cm": emu_to_cm(prs.slide_width),
            "height_cm": emu_to_cm(prs.slide_height),
        },
        "slides": slides_data,
    }

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"✅ Inspected PPTX to {out_path}")
    print(f"   Slides: {len(prs.slides)}")
    print(f"   Total shapes: {sum(len(s['shapes']) for s in slides_data)}")
    print(f"   Total tables: {sum(len(s['tables']) for s in slides_data)}")
    print(f"   Total charts: {sum(len(s['charts']) for s in slides_data)}")

    return result


if __name__ == "__main__":
    pptx_path = sys.argv[1] if len(sys.argv) > 1 else "input/template.pptx"
    out_path = sys.argv[2] if len(sys.argv) > 2 else "intermediate/template_structure.json"
    inspect_pptx(pptx_path, out_path)

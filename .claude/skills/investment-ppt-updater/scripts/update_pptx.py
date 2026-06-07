"""
update_pptx.py — Apply a replacement plan to a PPTX template.

The replacement_plan.json should contain an "operations" array where each
operation specifies:
  - slide_number (1-based)
  - element_type: "text" | "table" | "footer"
  - old_text: exact text to find
  - new_text: replacement text

Usage:
    python update_pptx.py <template.pptx> <plan.json> <output.pptx>

If no arguments are provided, defaults:
    template: input/template.pptx
    plan:     intermediate/replacement_plan.json
    output:   output/updated_presentation.pptx
"""

import json
import sys
from pathlib import Path

from pptx import Presentation


def replace_text_in_shape(shape, old_text: str, new_text: str) -> bool:
    """
    Replace text within a shape while preserving formatting as much as possible.

    Strategy:
    1. First try replacing within individual runs (preserves style).
    2. If not found, try full text replacement (may lose per-run formatting).
    """
    if not hasattr(shape, "text_frame"):
        return False

    changed = False

    # Try run-level replacement first (preserves font, size, color)
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if old_text in run.text:
                run.text = run.text.replace(old_text, new_text)
                changed = True

    if changed:
        return True

    # Fallback: replace entire text
    current_text = shape.text_frame.text
    if old_text in current_text:
        shape.text_frame.text = current_text.replace(old_text, new_text)
        return True

    return False


def update_table_cells(shape, old_text: str, new_text: str) -> bool:
    """Replace text in table cells."""
    if not getattr(shape, "has_table", False):
        return False

    changed = False
    for row in shape.table.rows:
        for cell in row.cells:
            if old_text in cell.text:
                cell.text = cell.text.replace(old_text, new_text)
                changed = True
    return changed


def apply_replacement_plan(pptx_path: str, plan_path: str, out_path: str) -> list:
    """Apply a replacement plan to the PPTX and save the result."""
    pptx = Path(pptx_path)
    plan_p = Path(plan_path)

    if not pptx.exists():
        raise FileNotFoundError(f"Template PPTX not found: {pptx_path}")
    if not plan_p.exists():
        raise FileNotFoundError(f"Replacement plan not found: {plan_path}")

    prs = Presentation(str(pptx))
    plan = json.loads(plan_p.read_text(encoding="utf-8"))
    operations = plan.get("operations", [])
    log = []

    for op in operations:
        slide_no = op.get("slide_number")
        old_text = op.get("old_text")
        new_text = op.get("new_text")

        # Validate required fields
        if not slide_no or not old_text or new_text is None:
            log.append({
                "operation": op,
                "status": "skipped",
                "reason": "missing slide_number, old_text, or new_text",
            })
            continue

        if slide_no < 1 or slide_no > len(prs.slides):
            log.append({
                "slide_number": slide_no,
                "old_text": old_text[:100],
                "new_text": new_text[:100],
                "status": "skipped",
                "reason": "slide number out of range",
            })
            continue

        slide = prs.slides[slide_no - 1]
        changed = False

        for shape in slide.shapes:
            if replace_text_in_shape(shape, old_text, new_text):
                changed = True
            if update_table_cells(shape, old_text, new_text):
                changed = True

        log.append({
            "slide_number": slide_no,
            "old_text": old_text[:100],
            "new_text": new_text[:100],
            "status": "applied" if changed else "not_found",
        })

    # Save output
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))

    # Save update log alongside
    log_path = out.with_suffix(".update_log.json")
    log_path.write_text(json.dumps(log, ensure_ascii=False, indent=2), encoding="utf-8")

    applied = sum(1 for op in log if op["status"] == "applied")
    not_found = sum(1 for op in log if op["status"] == "not_found")
    skipped = sum(1 for op in log if op["status"] == "skipped")

    print(f"✅ Saved updated PPTX to {out_path}")
    print(f"✅ Saved update log to {log_path}")
    print(f"   Operations applied: {applied}")
    print(f"   Not found: {not_found}")
    print(f"   Skipped: {skipped}")

    return log


if __name__ == "__main__":
    pptx_path = sys.argv[1] if len(sys.argv) > 1 else "input/template.pptx"
    plan_path = sys.argv[2] if len(sys.argv) > 2 else "intermediate/replacement_plan.json"
    out_path = sys.argv[3] if len(sys.argv) > 3 else "output/updated_presentation.pptx"

    apply_replacement_plan(pptx_path, plan_path, out_path)

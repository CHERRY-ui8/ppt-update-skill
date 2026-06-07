"""
qa_check.py — Quality assurance check for the updated PPTX.

Checks:
  - Output file exists
  - Slide count
  - Residual old company name references
  - Target company name occurrences
  - Missing fields marked as "待补充"
  - Text overflow indicators
  - General recommendations

Usage:
    python qa_check.py <input.pptx> <report.md> <old_terms> <target_terms>

    old_terms: comma-separated list of old company name variants
    target_terms: comma-separated list of target company name variants

Example:
    python qa_check.py output/updated.pptx output/qa.md "国寿养老,国寿" "惠科股份,惠科"

If no arguments are provided, defaults:
    input:       output/updated_presentation.pptx
    report:      output/qa_report.md
    old_terms:   ""
    target_terms: ""
"""

import sys
from pathlib import Path

from pptx import Presentation


def collect_all_texts(pptx_path: str):
    """Extract all text content from a PPTX, organized by slide."""
    prs = Presentation(pptx_path)
    slide_texts = []

    for idx, slide in enumerate(prs.slides, start=1):
        texts = []
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text:
                texts.append(shape.text)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text:
                            texts.append(cell.text)
        slide_texts.append((idx, "\n".join(texts)))

    return slide_texts, len(prs.slides)


def qa_check(
    pptx_path: str,
    out_report: str,
    old_terms: list,
    target_terms: list,
) -> None:
    """Run QA checks on the output PPTX and write a report."""
    pptx = Path(pptx_path)
    report_lines = []

    report_lines.append("# QA Report\n")
    report_lines.append(f"**Generated:** Auto\n")
    report_lines.append(f"**Checked file:** `{pptx_path}`\n")

    # --- File existence ---
    report_lines.append("## 1. Output File\n")
    if not pptx.exists():
        report_lines.append(f"- ❌ File does **not** exist: `{pptx_path}`\n")
        report_lines.append("\n---\n")
        report_lines.append("*QA check aborted — output not found.*\n")
        Path(out_report).parent.mkdir(parents=True, exist_ok=True)
        Path(out_report).write_text("\n".join(report_lines), encoding="utf-8")
        print(f"❌ QA report saved to {out_report} (output not found)")
        return

    report_lines.append(f"- ✅ File exists: `{pptx_path}`\n")
    file_size_kb = round(pptx.stat().st_size / 1024, 1)
    report_lines.append(f"- 📦 File size: {file_size_kb} KB\n")

    # --- Slide count ---
    slide_texts, slide_count = collect_all_texts(str(pptx))
    report_lines.append("\n## 2. Slide Count\n")
    report_lines.append(f"- Total slides: **{slide_count}**\n")

    # --- Residual old company references ---
    report_lines.append("\n## 3. Residual Old Company References\n")
    found_old = False
    for slide_no, text in slide_texts:
        for term in old_terms:
            if term and term in text:
                # Find context around the match
                idx = text.find(term)
                start = max(0, idx - 30)
                end = min(len(text), idx + len(term) + 30)
                context = text[start:end].replace("\n", " ")
                report_lines.append(
                    f"- ⚠️ Slide {slide_no}: found `{term}` "
                    f"(context: \"...{context}...\")\n"
                )
                found_old = True
    if not found_old:
        report_lines.append("- ✅ No old company terms found.\n")

    # --- Target company references ---
    report_lines.append("\n## 4. Target Company References\n")
    for term in target_terms:
        if not term:
            continue
        count = sum(text.count(term) for _, text in slide_texts)
        slides_with = sum(1 for _, text in slide_texts if term in text)
        report_lines.append(
            f"- `{term}`: **{count}** occurrences across **{slides_with}** slides\n"
        )

    # --- 待补充 markers ---
    report_lines.append("\n## 5. Missing / 待补充 Fields\n")
    missing_total = 0
    for slide_no, text in slide_texts:
        count = text.count("待补充")
        if count > 0:
            missing_total += count
            report_lines.append(
                f"- ⚠️ Slide {slide_no}: {count} `待补充` marker(s)\n"
            )
    if missing_total == 0:
        report_lines.append("- ✅ No `待补充` markers found.\n")
    else:
        report_lines.append(f"\n  **Total: {missing_total} `待补充` markers**\n")

    # --- Text overflow warning (heuristic) ---
    report_lines.append("\n## 6. Potential Text Overflow\n")
    overflow_hints = 0
    for slide_no, text in slide_texts:
        # Very long contiguous text in a slide may indicate overflow
        lines = text.split("\n")
        long_lines = [l for l in lines if len(l) > 150]
        if long_lines:
            overflow_hints += len(long_lines)
            report_lines.append(
                f"- ℹ️ Slide {slide_no}: {len(long_lines)} line(s) > 150 chars "
                f"(potential overflow)\n"
            )
    if overflow_hints == 0:
        report_lines.append("- ✅ No obvious text overflow detected.\n")
    else:
        report_lines.append(
            f"\n  *Note: heuristic check. Manually verify long text lines.*\n"
        )

    # --- Chart / table update notes ---
    report_lines.append("\n## 7. Chart / Table Update Notes\n")
    report_lines.append(
        "- This QA check does not inspect chart data.\n"
    )
    report_lines.append(
        "- If the update process reported charts, they require manual verification.\n"
    )

    # --- Assumptions ---
    report_lines.append("\n## 8. Assumptions\n")
    report_lines.append("- All numeric values and financial data are as provided in source.\n")
    report_lines.append("- Fields marked 待补充 could not be found in source material.\n")
    report_lines.append("- Slide layout and styling preserved from template.\n")

    # --- Recommendations ---
    report_lines.append("\n## 9. Recommended Manual Review\n")
    report_lines.append("- Check whether all charts have been updated correctly.\n")
    report_lines.append("- Check whether long text overflows from text boxes.\n")
    report_lines.append("- Check whether financial units and years are consistent.\n")
    report_lines.append("- Check whether legal disclaimers need company-specific updates.\n")
    report_lines.append("- Verify peer comparison data accuracy.\n")
    if missing_total > 0:
        report_lines.append(
            f"- **Fill in {missing_total} `待补充` field(s) manually.**\n"
        )

    report_lines.append("\n---\n")
    report_lines.append("*QA check complete.*\n")

    # Write report
    Path(out_report).parent.mkdir(parents=True, exist_ok=True)
    Path(out_report).write_text("\n".join(report_lines), encoding="utf-8")

    print(f"✅ QA report saved to {out_report}")
    print(f"   Slides: {slide_count}")
    print(f"   Old company residuals: {'⚠️ FOUND' if found_old else '✅ None'}")
    print(f"   待补充 markers: {missing_total}")
    print(f"   Overflow hints: {overflow_hints}")


if __name__ == "__main__":
    pptx_path = sys.argv[1] if len(sys.argv) > 1 else "output/updated_presentation.pptx"
    out_report = sys.argv[2] if len(sys.argv) > 2 else "output/qa_report.md"

    old_terms_arg = sys.argv[3] if len(sys.argv) > 3 else ""
    target_terms_arg = sys.argv[4] if len(sys.argv) > 4 else ""

    old_terms = [x.strip() for x in old_terms_arg.split(",") if x.strip()]
    target_terms = [x.strip() for x in target_terms_arg.split(",") if x.strip()]

    qa_check(pptx_path, out_report, old_terms, target_terms)

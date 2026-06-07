"""
extract_pdf.py — Extract PDF text content to Markdown.

Usage:
    python extract_pdf.py <input.pdf> <output.md>

If no arguments are provided, defaults:
    input:  input/source_report.pdf
    output: intermediate/source_report.md
"""

import sys
from pathlib import Path

try:
    import pymupdf
except ImportError:
    pymupdf = None


def extract_pdf(pdf_path: str, out_path: str) -> None:
    """Extract text from PDF and write as Markdown."""
    if pymupdf is None:
        raise RuntimeError(
            "PyMuPDF is required. Install it with: pip install pymupdf"
        )

    pdf = Path(pdf_path)
    if not pdf.exists():
        raise FileNotFoundError(f"PDF file not found: {pdf_path}")

    doc = pymupdf.open(str(pdf))
    lines = []

    for i, page in enumerate(doc, start=1):
        text = page.get_text("text")
        lines.append(f"\n\n## Page {i}\n\n")
        lines.append(text)

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("".join(lines), encoding="utf-8")

    print(f"✅ Extracted PDF text to {out_path}")
    print(f"   Pages: {len(doc)}")


if __name__ == "__main__":
    pdf_path = sys.argv[1] if len(sys.argv) > 1 else "input/source_report.pdf"
    out_path = sys.argv[2] if len(sys.argv) > 2 else "intermediate/source_report.md"
    extract_pdf(pdf_path, out_path)

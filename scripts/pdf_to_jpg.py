# pyright: reportMissingImports=false

import os
import sys


def main() -> int:
    if len(sys.argv) < 3:
        print("Usage: pdf_to_jpg.py <input.pdf> <output_dir>", file=sys.stderr)
        return 1

    input_pdf = sys.argv[1]
    output_dir = sys.argv[2]

    if not os.path.exists(input_pdf):
        print(f"Input PDF not found: {input_pdf}", file=sys.stderr)
        return 1

    os.makedirs(output_dir, exist_ok=True)

    try:
        import fitz  # PyMuPDF
    except ImportError:
        print(
            "Missing dependency: pymupdf. Install with: python -m pip install pymupdf",
            file=sys.stderr,
        )
        return 1

    doc = fitz.open(input_pdf)
    try:
        if doc.page_count == 0:
            print("PDF has no pages", file=sys.stderr)
            return 1

        # 2.0 zoom ~ 144 DPI, okunabilir kalite ve makul dosya boyutu dengesi
        matrix = fitz.Matrix(2.0, 2.0)

        for i, page in enumerate(doc):
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            output_name = f"page_{i + 1}.jpg"
            output_path = os.path.join(output_dir, output_name)
            pix.save(output_path, jpg_quality=92)

        print(f"OK: {doc.page_count} page(s) exported")
        return 0
    finally:
        doc.close()


if __name__ == "__main__":
    raise SystemExit(main())

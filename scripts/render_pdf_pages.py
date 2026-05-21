from __future__ import annotations

import json
import sys
from pathlib import Path

import fitz


def main() -> int:
    if len(sys.argv) != 4:
        raise SystemExit("usage: render_pdf_pages.py <pdf_path> <output_dir> <manifest_path>")

    pdf_path = Path(sys.argv[1]).resolve()
    output_dir = Path(sys.argv[2]).resolve()
    manifest_path = Path(sys.argv[3]).resolve()

    output_dir.mkdir(parents=True, exist_ok=True)

    document = fitz.open(pdf_path)
    try:
        pages: list[dict[str, object]] = []
        matrix = fitz.Matrix(2.0, 2.0)

        for index, page in enumerate(document, start=1):
            image_path = output_dir / f"page-{index:03d}.png"
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            pix.save(image_path)

            rect = page.rect
            pages.append(
                {
                    "page_number": index,
                    "width_points": float(rect.width),
                    "height_points": float(rect.height),
                    "image_path": str(image_path),
                }
            )

        manifest = {
            "pdf_path": str(pdf_path),
            "page_count": len(pages),
            "pages": pages,
        }
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=True, indent=2), encoding="utf-8")
    finally:
        document.close()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

#!/usr/bin/env python3
"""Export a clean, searchable/edited PDF copy from phyomaukocr saved texts."""
import argparse
import json
import os
import re
import sys
from pathlib import Path

PYDEPS = "/home/lubhonemauk/build-phyomaukocr/AppDir/opt/pydeps"
if os.path.isdir(PYDEPS) and PYDEPS not in sys.path:
    sys.path.insert(0, PYDEPS)

import pymupdf  # noqa: E402

STATE_DIR = Path.home() / ".local" / "state" / "phyomaukocr"
OCR_PAGES_DIR = STATE_DIR / "ocr_pages"
AUTOSAVE_DIR = STATE_DIR / "autosave"


def _sanitize_stem(stem: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "_", stem).strip("_")


def load_page_text(book_stem: str, page_index_0: int) -> str:
    """Prefer ocr_pages/<book>/page_XXXX.txt, then matching autosave draft."""
    page_num = page_index_0 + 1

    txt_path = OCR_PAGES_DIR / book_stem / f"page_{page_num:04d}.txt"
    if txt_path.is_file():
        txt = txt_path.read_text(encoding="utf-8", errors="replace").strip()
        if txt:
            return txt

    san = _sanitize_stem(book_stem)
    if AUTOSAVE_DIR.is_dir():
        candidates = sorted(
            AUTOSAVE_DIR.glob(f"draft_*p{page_num}.json"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for p in candidates:
            if san and san[:8].lower() not in p.stem.lower():
                continue
            try:
                data = json.loads(p.read_text(encoding="utf-8", errors="replace"))
                txt = (data.get("text") or "").strip()
                if txt:
                    return txt
            except Exception:
                pass

    return ""


def export_edited_pdf(
    src_pdf: Path,
    out_pdf: Path | None = None,
    overlay_mode: str = "invisible",
    fontsize: float = 9.0,
    dpi: int = 150,
) -> dict:
    if not src_pdf.is_file():
        raise FileNotFoundError(f"Source PDF not found: {src_pdf}")

    if out_pdf is None:
        out_pdf = src_pdf.with_name(f"{src_pdf.stem}_edited.pdf")

    book_stem = src_pdf.stem
    src_doc = pymupdf.open(str(src_pdf))
    out_doc = pymupdf.open()

    total_pages = len(src_doc)
    exported_pages = 0
    skipped_empty = 0

    render_mode = 3 if overlay_mode == "invisible" else 0

    for i in range(total_pages):
        src_page = src_doc[i]
        rect = src_page.rect
        if rect.is_empty or rect.width <= 0 or rect.height <= 0:
            rect = pymupdf.Rect(0, 0, 595, 842)

        new_page = out_doc.new_page(width=rect.width, height=rect.height)

        # Rasterize source page to bypass broken XREFs/page-tree objects
        pix = src_page.get_pixmap(dpi=dpi)
        new_page.insert_image(new_page.rect, pixmap=pix)

        text = load_page_text(book_stem, i)
        if not text:
            skipped_empty += 1
            continue

        box = pymupdf.Rect(
            36, 36, max(72, rect.width - 36), max(72, rect.height - 36)
        )
        new_page.insert_textbox(
            box,
            text,
            fontsize=fontsize,
            color=(0, 0, 0),
            overlay=True,
            render_mode=render_mode,
        )
        exported_pages += 1

    src_doc.close()

    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    tmp_out = out_pdf.with_suffix(".pdf.tmp")
    out_doc.save(str(tmp_out), garbage=1, deflate=True)
    out_doc.close()
    os.replace(str(tmp_out), str(out_pdf))

    return {
        "source": str(src_pdf),
        "output": str(out_pdf),
        "total_pages": total_pages,
        "exported_pages": exported_pages,
        "skipped_empty": skipped_empty,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="Export edited PDF from phyomaukocr saved texts")
    ap.add_argument("pdf", type=Path, help="Input PDF path")
    ap.add_argument("-o", "--output", type=Path, default=None, help="Output PDF path")
    ap.add_argument(
        "--mode",
        choices=["invisible", "visible"],
        default="invisible",
        help="invisible = standard searchable OCR layer; visible = drawn text",
    )
    ap.add_argument("--fontsize", type=float, default=9.0)
    ap.add_argument("--dpi", type=int, default=150)
    args = ap.parse_args()

    res = export_edited_pdf(args.pdf, args.output, args.mode, args.fontsize, args.dpi)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

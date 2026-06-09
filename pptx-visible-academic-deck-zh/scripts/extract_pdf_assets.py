#!/usr/bin/env python3
"""Extract slide-ready assets from an academic PDF.

The reliable workflow for papers is:
1. Render relevant PDF pages to high-resolution PNGs.
2. Crop figure/table regions from those rendered pages.
3. Optionally extract embedded raster images when the PDF stores figures as images.

This script intentionally supports fractional crop boxes so it is portable across
page sizes and easy for an agent to adjust after visual inspection.
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Iterable


def parse_pages(value: str, page_count: int) -> list[int]:
    if not value:
        return list(range(1, page_count + 1))
    pages: set[int] = set()
    for part in value.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start_s, end_s = part.split("-", 1)
            start = int(start_s)
            end = int(end_s)
            if end < start:
                raise ValueError(f"Invalid page range: {part}")
            pages.update(range(start, end + 1))
        else:
            pages.add(int(part))
    bad = [p for p in pages if p < 1 or p > page_count]
    if bad:
        raise ValueError(f"Pages out of range 1-{page_count}: {bad}")
    return sorted(pages)


def parse_crop(value: str | None) -> tuple[float, float, float, float] | None:
    if not value:
        return None
    nums = [float(x.strip()) for x in re.split(r"[,; ]+", value.strip()) if x.strip()]
    if len(nums) != 4:
        raise ValueError("--crop must contain four numbers: left,top,right,bottom")
    left, top, right, bottom = nums
    if not (0 <= left < right <= 1 and 0 <= top < bottom <= 1):
        raise ValueError("--crop values must be fractions in [0,1] with left<right and top<bottom")
    return left, top, right, bottom


def render_pages(pdf_path: Path, out_dir: Path, pages_arg: str, dpi: int) -> list[dict]:
    import fitz  # PyMuPDF

    doc = fitz.open(pdf_path)
    pages = parse_pages(pages_arg, doc.page_count)
    out_dir.mkdir(parents=True, exist_ok=True)
    records: list[dict] = []
    zoom = dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)
    for page_no in pages:
        page = doc.load_page(page_no - 1)
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        out_path = out_dir / f"{pdf_path.stem}_p{page_no:03d}_{dpi}dpi.png"
        pix.save(out_path)
        records.append(
            {
                "type": "rendered_page",
                "page": page_no,
                "dpi": dpi,
                "path": str(out_path),
                "width_px": pix.width,
                "height_px": pix.height,
            }
        )
    doc.close()
    return records


def crop_page_png(image_path: Path, crop: tuple[float, float, float, float], out_path: Path) -> dict:
    from PIL import Image

    with Image.open(image_path) as im:
        width, height = im.size
        left, top, right, bottom = crop
        box = (
            round(left * width),
            round(top * height),
            round(right * width),
            round(bottom * height),
        )
        cropped = im.crop(box)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        cropped.save(out_path)
        return {
            "type": "crop",
            "source": str(image_path),
            "path": str(out_path),
            "crop_fraction": [left, top, right, bottom],
            "crop_pixels": list(box),
            "width_px": cropped.size[0],
            "height_px": cropped.size[1],
        }


def crop_pdf_region(
    pdf_path: Path,
    out_dir: Path,
    page_no: int,
    crop: tuple[float, float, float, float],
    dpi: int,
    name: str | None,
) -> dict:
    import fitz  # PyMuPDF

    doc = fitz.open(pdf_path)
    if page_no < 1 or page_no > doc.page_count:
        raise ValueError(f"Page out of range 1-{doc.page_count}: {page_no}")
    page = doc.load_page(page_no - 1)
    rect = page.rect
    left, top, right, bottom = crop
    clip = fitz.Rect(
        rect.x0 + left * rect.width,
        rect.y0 + top * rect.height,
        rect.x0 + right * rect.width,
        rect.y0 + bottom * rect.height,
    )
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=False)
    out_dir.mkdir(parents=True, exist_ok=True)
    suffix = name or f"p{page_no:03d}_crop"
    out_path = out_dir / f"{pdf_path.stem}_{suffix}_{dpi}dpi.png"
    pix.save(out_path)
    doc.close()
    return {
        "type": "pdf_region_crop",
        "page": page_no,
        "path": str(out_path),
        "crop_fraction": [left, top, right, bottom],
        "dpi": dpi,
        "width_px": pix.width,
        "height_px": pix.height,
    }


def extract_embedded_images(pdf_path: Path, out_dir: Path, pages_arg: str, min_width: int, min_height: int) -> list[dict]:
    import fitz  # PyMuPDF

    doc = fitz.open(pdf_path)
    pages = parse_pages(pages_arg, doc.page_count)
    out_dir.mkdir(parents=True, exist_ok=True)
    records: list[dict] = []
    for page_no in pages:
        page = doc.load_page(page_no - 1)
        for img_index, info in enumerate(page.get_images(full=True), start=1):
            xref = info[0]
            extracted = doc.extract_image(xref)
            width = int(extracted.get("width", 0))
            height = int(extracted.get("height", 0))
            if width < min_width or height < min_height:
                continue
            ext = extracted.get("ext", "png")
            out_path = out_dir / f"{pdf_path.stem}_p{page_no:03d}_img{img_index:02d}_{width}x{height}.{ext}"
            out_path.write_bytes(extracted["image"])
            records.append(
                {
                    "type": "embedded_image",
                    "page": page_no,
                    "path": str(out_path),
                    "width_px": width,
                    "height_px": height,
                    "xref": xref,
                }
            )
    doc.close()
    return records


def write_manifest(records: Iterable[dict], out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(list(records), ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract slide-ready assets from a PDF.")
    parser.add_argument("pdf", type=Path)
    parser.add_argument("--out-dir", type=Path, required=True)
    parser.add_argument("--pages", default="", help="Pages to process, e.g. 2,5-7. Default: all pages.")
    parser.add_argument("--dpi", type=int, default=300)
    parser.add_argument("--render-pages", action="store_true", help="Render selected pages to PNG.")
    parser.add_argument("--extract-images", action="store_true", help="Extract embedded raster images.")
    parser.add_argument("--min-width", type=int, default=250)
    parser.add_argument("--min-height", type=int, default=250)
    parser.add_argument("--crop-page", type=int, help="PDF page number for a single cropped figure/table.")
    parser.add_argument("--crop", help="Fractional crop box: left,top,right,bottom. Example: 0.10,0.18,0.92,0.62")
    parser.add_argument("--name", help="Optional output name suffix for a crop.")
    parser.add_argument("--manifest", type=Path, help="Write JSON manifest. Default: <out-dir>/manifest.json")
    args = parser.parse_args()

    pdf_path = args.pdf.resolve()
    if not pdf_path.is_file():
        raise FileNotFoundError(pdf_path)

    records: list[dict] = []
    crop = parse_crop(args.crop)

    if args.render_pages:
        records.extend(render_pages(pdf_path, args.out_dir, args.pages, args.dpi))

    if args.crop_page is not None:
        if crop is None:
            raise ValueError("--crop-page requires --crop")
        records.append(crop_pdf_region(pdf_path, args.out_dir, args.crop_page, crop, args.dpi, args.name))

    if args.extract_images:
        records.extend(extract_embedded_images(pdf_path, args.out_dir, args.pages, args.min_width, args.min_height))

    if not records:
        raise SystemExit("No action selected. Use --render-pages, --crop-page/--crop, or --extract-images.")

    manifest = args.manifest or (args.out_dir / "manifest.json")
    write_manifest(records, manifest)
    print(json.dumps({"count": len(records), "manifest": str(manifest), "records": records}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

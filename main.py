#!/usr/bin/env python3
"""
pdf_to_pptx.py

Render each page of a PDF to PNG (default 300 DPI) and create a PPTX
with one image per slide.

Dependencies:
  python -m pip install pymupdf python-pptx pillow
"""

from __future__ import annotations

import argparse
import logging
import shutil
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import fitz  # PyMuPDF
from pptx import Presentation

EMU_PER_INCH = 914_400  # PowerPoint internal units


def emu(inches: float) -> int:
    """Convert inches to EMU (rounded)."""
    return int(round(inches * EMU_PER_INCH))


@dataclass(frozen=True)
class RenderedPage:
    png_path: Path
    width_px: int
    height_px: int


def render_page_to_png(
    page: fitz.Page,
    out_path: Path,
    dpi: int,
    *,
    alpha: bool,
) -> RenderedPage:
    """
    Render a PDF page to a PNG at the requested DPI.

    Notes:
    - Uses prerotate(page.rotation) so pages with a rotation flag render upright.
    - Colorspace is RGB to keep output consistent.
    """
    zoom = dpi / 72.0  # PDF points are 72 per inch
    matrix = fitz.Matrix(zoom, zoom).prerotate(page.rotation)

    pix = page.get_pixmap(matrix=matrix, alpha=alpha, colorspace=fitz.csRGB)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    pix.save(str(out_path))

    return RenderedPage(out_path, pix.width, pix.height)


def open_pdf(pdf_path: Path, password: Optional[str]) -> fitz.Document:
    doc = fitz.open(pdf_path)
    if doc.needs_pass:
        if not password:
            raise RuntimeError("PDF is encrypted. Provide --password.")
        ok = doc.authenticate(password)
        if not ok:
            raise RuntimeError("Wrong password for encrypted PDF.")
    return doc


def build_pptx_from_pdf(
    pdf_path: Path,
    pptx_path: Path,
    *,
    dpi: int,
    png_dir: Optional[Path],
    keep_pngs: bool,
    on_mismatch: str,
    alpha: bool,
    password: Optional[str],
    overwrite: bool,
) -> None:
    if pptx_path.exists() and not overwrite:
        raise FileExistsError(f"Output exists: {pptx_path} (use --overwrite)")

    # Decide where PNGs go
    temp_dir: Optional[Path] = None
    if png_dir is None:
        temp_dir = Path(tempfile.mkdtemp(prefix="pdf_to_pptx_"))
        work_dir = temp_dir
    else:
        work_dir = png_dir
        work_dir.mkdir(parents=True, exist_ok=True)

    doc: Optional[fitz.Document] = None
    try:
        doc = open_pdf(pdf_path, password)
        if doc.page_count == 0:
            raise RuntimeError("PDF has zero pages.")

        prs = Presentation()
        blank_layout = prs.slide_layouts[6]  # blank

        # Render first page first to set slide size from actual PNG pixel dimensions.
        first_png = work_dir / "page_0001.png"
        first = render_page_to_png(doc[0], first_png, dpi, alpha=alpha)

        slide_w_in = first.width_px / dpi
        slide_h_in = first.height_px / dpi
        prs.slide_width = emu(slide_w_in)
        prs.slide_height = emu(slide_h_in)

        base_w_px, base_h_px = first.width_px, first.height_px

        def add_slide_with_image(png: RenderedPage) -> None:
            slide = prs.slides.add_slide(blank_layout)

            # Full-bleed if the rendered sizes match the first page (within 1 px).
            same_size = (abs(png.width_px - base_w_px) <= 1) and (abs(png.height_px - base_h_px) <= 1)

            if same_size or on_mismatch == "stretch":
                slide.shapes.add_picture(
                    str(png.png_path),
                    0,
                    0,
                    width=prs.slide_width,
                    height=prs.slide_height,
                )
                return

            # on_mismatch == "contain": center and fit without distortion.
            page_w_in = png.width_px / dpi
            page_h_in = png.height_px / dpi

            scale = min(slide_w_in / page_w_in, slide_h_in / page_h_in)
            pic_w_in = page_w_in * scale
            pic_h_in = page_h_in * scale

            left_in = (slide_w_in - pic_w_in) / 2.0
            top_in = (slide_h_in - pic_h_in) / 2.0

            slide.shapes.add_picture(
                str(png.png_path),
                emu(left_in),
                emu(top_in),
                width=emu(pic_w_in),
                height=emu(pic_h_in),
            )

        logging.info("Pages: %d", doc.page_count)
        add_slide_with_image(first)

        for i in range(1, doc.page_count):
            page = doc[i]
            png_path = work_dir / f"page_{i+1:04d}.png"
            rendered = render_page_to_png(page, png_path, dpi, alpha=alpha)
            if abs(rendered.width_px - base_w_px) > 1 or abs(rendered.height_px - base_h_px) > 1:
                logging.warning(
                    "Page %d renders at %dx%d px (first page %dx%d). Mode=%s",
                    i + 1,
                    rendered.width_px,
                    rendered.height_px,
                    base_w_px,
                    base_h_px,
                    on_mismatch,
                )
            add_slide_with_image(rendered)

        pptx_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(pptx_path))
        logging.info("Wrote: %s", pptx_path)

    finally:
        if doc is not None:
            doc.close()
        if temp_dir is not None and not keep_pngs:
            shutil.rmtree(temp_dir, ignore_errors=True)


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Convert a PDF to PPTX by rendering each page to a PNG and placing one image per slide."
    )
    parser.add_argument("pdf", type=Path, help="Input PDF path")
    parser.add_argument("pptx", type=Path, help="Output PPTX path")
    parser.add_argument("--dpi", type=int, default=300, help="Render DPI (default: 300)")
    parser.add_argument(
        "--png-dir",
        type=Path,
        default=None,
        help="Directory to write PNGs (default: temp dir)",
    )
    parser.add_argument(
        "--keep-pngs",
        action="store_true",
        help="Keep PNGs when using a temp dir",
    )
    parser.add_argument(
        "--on-mismatch",
        choices=("contain", "stretch"),
        default="contain",
        help="If a page renders to a different size than page 1: contain (letterbox) or stretch (distort).",
    )
    parser.add_argument(
        "--alpha",
        action="store_true",
        help="Render PNGs with an alpha channel (larger files).",
    )
    parser.add_argument("--password", type=str, default=None, help="Password for encrypted PDFs")
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Overwrite output PPTX if it exists",
    )
    parser.add_argument("--verbose", action="store_true", help="Verbose logging")

    args = parser.parse_args(argv)

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(levelname)s: %(message)s",
    )

    if args.dpi <= 0:
        raise SystemExit("--dpi must be > 0")

    build_pptx_from_pdf(
        args.pdf,
        args.pptx,
        dpi=args.dpi,
        png_dir=args.png_dir,
        keep_pngs=args.keep_pngs,
        on_mismatch=args.on_mismatch,
        alpha=args.alpha,
        password=args.password,
        overwrite=args.overwrite,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

#!/usr/bin/env python3
"""Compile PDF and image invoice pages into a paginated Word document."""

from __future__ import annotations

import argparse
import re
import shutil
import tempfile
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageChops, ImageOps
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt


SUPPORTED = {".pdf", ".jpg", ".jpeg", ".png"}
CONTENT_WIDTH = 190
CONTENT_HEIGHT = 273  # Reserve 4 mm for inline paragraph metrics.
GAP = 6
MIN_PAIR_SCALE = 0.70


def natural_key(path: Path) -> list[object]:
    return [int(part) if part.isdigit() else part.casefold()
            for part in re.split(r"(\d+)", path.name)]


def render_sources(
    source_dir: Path,
    temp_dir: Path,
    dpi: int,
    itinerary_crops: dict[tuple[str, int], float] | None = None,
) -> list[tuple[str, Path]]:
    pages = []
    remaining_crops = dict(itinerary_crops or {})
    scale = dpi / 72
    files = sorted(
        (p for p in source_dir.iterdir()
         if p.is_file() and p.suffix.casefold() in SUPPORTED),
        key=natural_key,
    )
    for file_index, source in enumerate(files, start=1):
        safe_stem = re.sub(r"[^0-9A-Za-z._-]+", "_", source.stem).strip("_") or "invoice"
        if source.suffix.casefold() == ".pdf":
            pdf = pdfium.PdfDocument(str(source))
            for page_index in range(len(pdf)):
                page = pdf[page_index]
                bitmap = page.render(scale=scale)
                image = bitmap.to_pil().convert("RGB")
                bottom = remaining_crops.pop((source.name, page_index + 1), None)
                if bottom is not None:
                    image = image.crop((0, 0, image.width, round(image.height * bottom)))
                # Trim only pure-white outer margins; retain all marks and a 2 mm buffer.
                bounds = ImageChops.invert(image).getbbox()
                if bounds:
                    left, top, right, bottom = bounds
                    pad = round(dpi * 2 / 25.4)
                    image = image.crop((
                        max(0, left - pad), max(0, top - pad),
                        min(image.width, right + pad), min(image.height, bottom + pad),
                    ))
                output = temp_dir / f"{file_index:04d}_{safe_stem}_{page_index + 1:03d}.png"
                image.save(output, "PNG", optimize=True)
                pages.append((source.name, output))
        else:
            with Image.open(source) as original:
                image = ImageOps.exif_transpose(original).convert("RGB")
                bottom = remaining_crops.pop((source.name, 1), None)
                if bottom is not None:
                    image = image.crop((0, 0, image.width, round(image.height * bottom)))
                output = temp_dir / f"{file_index:04d}_{safe_stem}_001.png"
                image.save(output, "PNG", optimize=True)
                pages.append((source.name, output))
    if remaining_crops:
        raise SystemExit("An itinerary crop does not match a supported filename and page.")
    return pages


def page_ratio(path: Path) -> float:
    with Image.open(path) as image:
        return image.width / image.height


def set_page_geometry(section) -> None:
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = section.bottom_margin = Mm(10)
    section.left_margin = section.right_margin = Mm(10)
    section.footer_distance = Mm(5)


def add_page_numbers(section) -> None:
    paragraph = section.footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = Pt(10)

    def append_field(name: str) -> None:
        field = OxmlElement("w:fldSimple")
        field.set(qn("w:instr"), name)
        paragraph._p.append(field)

    append_field("PAGE")
    paragraph.add_run("/")
    append_field("NUMPAGES")


def fit_width(ratio: float, width: float, height: float) -> float:
    return min(width, height * ratio)


def pair_layout(paths: list[Path]) -> tuple[int, int] | None:
    ratios = [page_ratio(path) for path in paths]

    def scale(grid: tuple[int, int]) -> float:
        width, height = slot_size(*grid)
        return min(
            fit_width(ratio, width, height) /
            fit_width(ratio, CONTENT_WIDTH, CONTENT_HEIGHT)
            for ratio in ratios
        )

    grid = max(((1, 2), (2, 1)), key=scale)
    return grid if scale(grid) >= MIN_PAIR_SCALE else None


def slot_size(columns: int, rows: int) -> tuple[float, float]:
    return ((CONTENT_WIDTH - (columns - 1) * (GAP + 1)) / columns,
            (CONTENT_HEIGHT - (rows - 1) * (GAP + 2)) / rows)


def add_sheet(
    document: Document,
    paths: list[Path],
    columns: int,
    rows: int,
    page_break_before: bool,
) -> None:
    width, height = slot_size(columns, rows)
    for offset in range(0, len(paths), columns):
        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt = paragraph.paragraph_format
        fmt.page_break_before = page_break_before and offset == 0
        fmt.space_before = Mm(GAP) if offset else Pt(0)
        fmt.space_after = Pt(0)
        for column, path in enumerate(paths[offset:offset + columns]):
            if column:
                gap = paragraph.add_run("\u3000")
                gap.font.size = Mm(GAP)
            ratio = page_ratio(path)
            image_width = fit_width(ratio, width, height)
            paragraph.add_run().add_picture(
                str(path), width=Mm(image_width), height=Mm(image_width / ratio),
            )


def build_document(
    pages: list[tuple[str, Path]],
    output: Path,
    title: str | None,
    one_per_page: bool,
    payment_screenshots: set[str],
    single_page: set[str],
) -> None:
    document = Document()
    section = document.sections[0]
    set_page_geometry(section)

    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(9)
    normal.paragraph_format.space_after = Pt(0)
    footer = document.styles["Footer"]
    footer.font.name = "Arial"
    footer.font.size = Pt(9)
    add_page_numbers(section)

    has_content = False
    if title:
        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_before = Pt(18)
        paragraph.paragraph_format.space_after = Pt(18)
        run = paragraph.add_run(title)
        run.bold = True
        run.font.size = Pt(20)
        has_content = True

    ordinary = [(name, path) for name, path in pages if name not in payment_screenshots]
    screenshots = [path for name, path in pages if name in payment_screenshots]
    if one_per_page:
        ordinary = pages
        screenshots = []
    index = 0
    while index < len(ordinary):
        name, path = ordinary[index]
        if not one_per_page and name not in single_page and index + 1 < len(ordinary):
            next_name, next_path = ordinary[index + 1]
            if next_name not in single_page:
                paths = [path, next_path]
                grid = pair_layout(paths)
                if grid:
                    add_sheet(document, paths, *grid, page_break_before=has_content)
                    has_content = True
                    index += 2
                    continue
        add_sheet(document, [path], 1, 1, page_break_before=has_content)
        has_content = True
        index += 1

    for offset in range(0, len(screenshots), 4):
        add_sheet(document, screenshots[offset:offset + 4], 2, 2,
                  page_break_before=has_content)
        has_content = True

    output.parent.mkdir(parents=True, exist_ok=True)
    document.save(output)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_folder", type=Path)
    parser.add_argument("output_docx", type=Path)
    parser.add_argument("--title")
    parser.add_argument("--one-per-page", "--no-pair-landscape", action="store_true")
    parser.add_argument("--payment-screenshot", action="append", default=[], metavar="FILENAME")
    parser.add_argument("--single-page", action="append", default=[], metavar="FILENAME")
    parser.add_argument(
        "--crop-itinerary", action="append", nargs=3, default=[],
        metavar=("FILENAME", "PAGE", "BOTTOM_FRACTION"),
        help="Keep the top fraction of a visually reviewed source page before fitting.",
    )
    parser.add_argument("--dpi", type=int, default=300)
    parser.add_argument("--keep-temp", type=Path)
    args = parser.parse_args()
    crops = {}
    for filename, page, fraction in args.crop_itinerary:
        try:
            key = (filename, int(page))
            bottom = float(fraction)
        except ValueError:
            parser.error("Itinerary crops require an integer page and a numeric bottom fraction.")
        if key[1] < 1 or not 0 < bottom <= 1:
            parser.error("Itinerary crops require PAGE >= 1 and 0 < BOTTOM_FRACTION <= 1.")
        if key in crops:
            parser.error("Specify each itinerary page crop only once.")
        crops[key] = bottom
    args.crop_itinerary = crops
    return args


def main() -> None:
    args = parse_args()
    source_dir = args.input_folder.expanduser().resolve()
    output = args.output_docx.expanduser().resolve()
    if not source_dir.is_dir():
        raise SystemExit(f"Input folder does not exist: {source_dir}")
    if args.dpi < 96:
        raise SystemExit("--dpi must be at least 96")

    temp_root = Path(tempfile.mkdtemp(prefix="invoice-word-"))
    try:
        pages = render_sources(source_dir, temp_root, args.dpi, args.crop_itinerary)
        if not pages:
            raise SystemExit("No supported PDF or image files were found.")
        names = {name for name, _ in pages}
        solo = set(args.single_page)
        screenshots = set(args.payment_screenshot)
        if (solo | screenshots) - names:
            raise SystemExit("A layout filename does not match a supported input file.")
        build_document(pages, output, args.title, args.one_per_page, screenshots - solo, solo)
        if args.keep_temp:
            keep = args.keep_temp.expanduser().resolve()
            if keep.exists():
                raise SystemExit(f"--keep-temp destination already exists: {keep}")
            shutil.copytree(temp_root, keep)
        print(f"Created {output} from {len(pages)} source page(s).")
    finally:
        shutil.rmtree(temp_root, ignore_errors=True)


if __name__ == "__main__":
    main()

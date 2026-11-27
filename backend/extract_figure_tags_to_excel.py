#!/usr/bin/env python3
"""Extract tagged /Figure images from a PDF and place them in an Excel report.

Usage:
    python extract_figure_tags_to_excel.py input.pdf
    python extract_figure_tags_to_excel.py input.pdf output.xlsx --chapter 1

Requirements:
    pip install pymupdf pypdf openpyxl pillow

The Discipline and Author columns are intentionally left blank.
"""
from __future__ import annotations

import argparse
import re
from io import BytesIO
import sys
import tempfile
from pathlib import Path
from typing import Any

import fitz  # PyMuPDF
from PIL import Image as PILImage
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

HEADERS = [
    "Discipline", "Author", "Title", "Edition", "Chapter #/Title",
    "Page Number", "iClipper Image File Name", "Image File Name",
    "Thumbnail of Image", "Decorative", "Alt text - Short",
    "Alt text - Long", "Caption", "Complexity Level",
    "Time Estimate (Minutes)", "Notes",
]


def deref(value: Any) -> Any:
    try:
        return value.get_object()
    except Exception:
        return value


def as_text(value: Any) -> str:
    if value is None:
        return ""
    try:
        return str(deref(value))
    except Exception:
        return str(value)


def page_index_from_ref(page_ref: Any, page_ref_map: dict[tuple[int, int], int], page_obj_map: dict[int, int]) -> int | None:
    if page_ref is None:
        return None
    if hasattr(page_ref, "idnum"):
        return page_ref_map.get((page_ref.idnum, page_ref.generation))
    obj = deref(page_ref)
    return page_obj_map.get(id(obj))


def collect_figure_tags(reader: PdfReader) -> list[dict[str, Any]]:
    root = deref(reader.trailer["/Root"])
    struct_root = deref(root.get("/StructTreeRoot"))
    if not struct_root or struct_root.get("/K") is None:
        raise RuntimeError("This PDF has no readable accessibility structure tree.")

    page_ref_map: dict[tuple[int, int], int] = {}
    page_obj_map: dict[int, int] = {}
    for index, page in enumerate(reader.pages):
        ref = getattr(page, "indirect_reference", None)
        if ref is not None:
            page_ref_map[(ref.idnum, ref.generation)] = index
        page_obj_map[id(deref(page))] = index

    found: list[dict[str, Any]] = []
    visited: set[tuple[int, int]] = set()

    def walk(node: Any, inherited_page: Any = None) -> None:
        if node is None:
            return
        if isinstance(node, (list, tuple)):
            for child in node:
                walk(child, inherited_page)
            return

        ref_key = None
        if hasattr(node, "idnum"):
            ref_key = (node.idnum, node.generation)
            if ref_key in visited:
                return
            visited.add(ref_key)

        obj = deref(node)
        if not hasattr(obj, "get"):
            return

        current_page = obj.get("/Pg", inherited_page)
        role = str(obj.get("/S", ""))
        if role == "/Figure":
            page_index = page_index_from_ref(current_page, page_ref_map, page_obj_map)
            kids = deref(obj.get("/K"))
            mcids: list[int] = []
            if isinstance(kids, (list, tuple)):
                for kid in kids:
                    kid_obj = deref(kid)
                    if isinstance(kid_obj, int):
                        mcids.append(int(kid_obj))
                    elif hasattr(kid_obj, "get") and kid_obj.get("/MCID") is not None:
                        mcids.append(int(kid_obj.get("/MCID")))
            elif isinstance(kids, int):
                mcids.append(int(kids))
            elif hasattr(kids, "get") and kids.get("/MCID") is not None:
                mcids.append(int(kids.get("/MCID")))

            found.append({
                "page_index": page_index,
                "mcid": mcids[0] if mcids else "",
                "alt": as_text(obj.get("/Alt")),
            })

        kids = obj.get("/K")
        if kids is not None:
            walk(kids, current_page)

    walk(struct_root.get("/K"))
    return found


def _flatten_png_on_white(image_bytes: bytes) -> bytes:
    """Normalize an image to an opaque RGB PNG so Excel never sees black alpha."""
    with PILImage.open(BytesIO(image_bytes)) as source:
        rgba = source.convert("RGBA")
        background = PILImage.new("RGBA", rgba.size, (255, 255, 255, 255))
        background.alpha_composite(rgba)
        output = BytesIO()
        background.convert("RGB").save(output, format="PNG", optimize=True)
        return output.getvalue()


def _render_placement(page: fitz.Page, bbox: Any) -> bytes:
    """Visual fallback: render the tagged image region with a white/opaque background."""
    if not bbox:
        raise RuntimeError("Image soft-mask merge failed and no page bounding box is available.")
    rect = fitz.Rect(bbox)
    if rect.is_empty or rect.is_infinite:
        raise RuntimeError("The tagged image has an invalid page bounding box.")
    pix = page.get_pixmap(
        matrix=fitz.Matrix(2.0, 2.0),
        clip=rect,
        colorspace=fitz.csRGB,
        alpha=False,
        annots=False,
    )
    return pix.tobytes("png")


def extract_image_bytes(
    doc: fitz.Document,
    xref: int,
    page: fitz.Page | None = None,
    bbox: Any = None,
) -> bytes:
    """Extract an image, correctly applying PDF soft masks and flattening transparency.

    Some PDFs store image color data and its /SMask separately. In some such files
    PyMuPDF's base Pixmap already has an alpha channel, so it must be stripped before
    applying the separate soft mask. The final thumbnail is flattened onto white for
    reliable display in Excel and other spreadsheet viewers.
    """
    extracted = doc.extract_image(xref)
    if not extracted:
        raise RuntimeError(f"Could not extract image XRef {xref}.")

    image_bytes = extracted["image"]
    smask = int(extracted.get("smask", 0) or 0)
    if smask:
        try:
            base = fitz.Pixmap(doc, xref)
            if base.alpha:
                base = fitz.Pixmap(base, 0)  # Remove existing alpha before adding /SMask.
            mask = fitz.Pixmap(doc, smask)
            merged = fitz.Pixmap(base, mask)
            image_bytes = merged.tobytes("png")
        except Exception:
            if page is None:
                raise RuntimeError(
                    f"Could not combine the soft mask for image XRef {xref}; no visual fallback is available."
                )
            image_bytes = _render_placement(page, bbox)

    try:
        return _flatten_png_on_white(image_bytes)
    except Exception as exc:
        if page is not None:
            return _render_placement(page, bbox)
        raise RuntimeError(f"Could not normalize image XRef {xref}: {exc}") from exc


def safe_stem(path: Path) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", path.stem).strip("_") or "PDF"


def build_workbook(pdf_path: Path, output_path: Path, chapter_number: int = 1) -> tuple[int, int]:
    reader = PdfReader(str(pdf_path))
    tags = collect_figure_tags(reader)
    if not tags:
        raise RuntimeError("No /Figure tags were found in this PDF.")

    doc = fitz.open(str(pdf_path))
    per_page: dict[int, list[dict[str, Any]]] = {}
    for tag in tags:
        if tag["page_index"] is None:
            raise RuntimeError("At least one /Figure tag has no resolvable page reference.")
        per_page.setdefault(tag["page_index"], []).append(tag)

    # Confirm every Figure tag can be paired with an image placement on its page.
    page_images: dict[int, list[dict[str, Any]]] = {}
    for page_index in range(len(doc)):
        page_images[page_index] = doc[page_index].get_image_info(xrefs=True)
        expected = len(per_page.get(page_index, []))
        actual = len(page_images[page_index])
        if expected != actual:
            raise RuntimeError(
                f"Page {page_index + 1}: found {expected} /Figure tags but {actual} image placements. "
                "This PDF needs a more specific tag-to-image mapping; no workbook was generated."
            )

    wb = Workbook()
    ws = wb.active
    ws.title = "Image Report"
    ws.append(HEADERS)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:P{len(tags) + 1}"
    ws.sheet_view.showGridLines = False

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin_gray = Side(style="thin", color="D9E2F3")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=thin_gray)
    ws.row_dimensions[1].height = 34

    widths = [18, 22, 24, 12, 42, 13, 22, 30, 28, 14, 30, 55, 35, 20, 24, 65]
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width

    image_counter = 0
    tag_counter_by_page: dict[int, int] = {}
    filename_prefix = f"CH{chapter_number:02d}"

    with tempfile.TemporaryDirectory(prefix="figure_excel_") as temp_dir:
        temp_path = Path(temp_dir)
        for page_index in sorted(per_page):
            tags_on_page = per_page[page_index]
            images_on_page = page_images[page_index]
            for tag, image_info in zip(tags_on_page, images_on_page):
                image_counter += 1
                page_number = page_index + 1
                tag_counter_by_page[page_number] = tag_counter_by_page.get(page_number, 0) + 1
                figure_number = image_counter
                image_filename = f"{filename_prefix}_PG{page_number:03d}_FIG{figure_number:03d}.png"
                xref = int(image_info.get("xref", 0) or 0)
                if not xref:
                    raise RuntimeError(f"Page {page_number}: image placement has no extractable XRef.")

                raw = extract_image_bytes(doc, xref, page=doc[page_index], bbox=image_info.get("bbox"))
                image_file = temp_path / image_filename
                image_file.write_bytes(raw)

                # Columns A (Discipline) and B (Author) intentionally remain blank.
                row_num = ws.max_row + 1
                notes = (
                    f"/Figure tag; MCID={tag['mcid']}; source image XRef={xref}; "
                    f"{image_info.get('width', '')}x{image_info.get('height', '')} px."
                )
                values = [
                    None, None, None, None, f"Chapter {chapter_number}", page_number,
                    image_counter, image_filename, None, None, None,
                    tag["alt"] or None, None, None, None, notes,
                ]
                ws.append(values)
                ws.row_dimensions[row_num].height = 90
                for cell in ws[row_num]:
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
                    cell.border = Border(bottom=thin_gray)

                xl_image = XLImage(str(image_file))
                xl_image.width = 170
                xl_image.height = 75
                ws.add_image(xl_image, f"I{row_num}")

        summary = wb.create_sheet("Summary")
        summary.sheet_view.showGridLines = False
        summary.append(["PDF Figure Tag Extraction Summary", None])
        summary.append([None, None])
        summary.append(["Source PDF", pdf_path.name])
        summary.append(["PDF Pages", len(doc)])
        summary.append(["Figure Tags Detected", len(tags)])
        summary.append(["Images Extracted", image_counter])
        summary.append(["Images Embedded in Excel", image_counter])
        summary.append(["Alt Text Available", sum(1 for t in tags if t["alt"].strip())])
        summary.append(["Discipline Column", "Left blank as requested"])
        summary.append(["Author Column", "Left blank as requested"])
        summary.column_dimensions["A"].width = 32
        summary.column_dimensions["B"].width = 55
        summary["A1"].font = Font(bold=True, size=14, color="FFFFFF")
        summary["A1"].fill = header_fill
        summary["B1"].fill = header_fill
        for row in summary.iter_rows(min_row=3):
            row[0].font = Font(bold=True)

        wb.save(output_path)

    doc.close()
    return len(tags), image_counter


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract PDF /Figure-tagged images into Excel.")
    parser.add_argument("input_pdf", help="Path to the tagged PDF")
    parser.add_argument("output_xlsx", nargs="?", help="Output Excel path (default: <PDF name>_image_report.xlsx)")
    parser.add_argument("--chapter", type=int, default=1, help="Chapter number used in image filenames (default: 1)")
    args = parser.parse_args()

    pdf_path = Path(args.input_pdf).expanduser().resolve()
    if not pdf_path.is_file():
        print(f"ERROR: Input PDF not found: {pdf_path}", file=sys.stderr)
        return 2
    if pdf_path.suffix.lower() != ".pdf":
        print("ERROR: Input file must be a PDF.", file=sys.stderr)
        return 2

    output_path = Path(args.output_xlsx).expanduser().resolve() if args.output_xlsx else pdf_path.with_name(pdf_path.stem + "_image_report.xlsx")
    try:
        count, embedded = build_workbook(pdf_path, output_path, args.chapter)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    print("\nExcel image extraction completed.")
    print(f"PDF: {pdf_path}")
    print(f"Figure tags: {count}")
    print(f"Images embedded: {embedded}")
    print("Discipline: blank")
    print("Author: blank")
    print(f"Output: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

from __future__ import annotations

import csv
import os
import re
import shutil
import stat
import tempfile
import zipfile
from pathlib import Path, PurePosixPath
from typing import Any

import fitz
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from starlette.background import BackgroundTask
from starlette.concurrency import run_in_threadpool

from .extract_figure_tags_to_excel import build_workbook

APP_VERSION = "1.0.1"
ROOT_DIR = Path(__file__).resolve().parent.parent
FRONTEND_DIR = ROOT_DIR / "frontend"

# Retain a practical, local-only ZIP workflow limit, with room for larger batches.
MAX_UPLOAD_MB = int(os.getenv("MAX_UPLOAD_MB", "10"))
MAX_UPLOAD_BYTES = MAX_UPLOAD_MB * 1024 * 1024
MAX_PDF_MB = int(os.getenv("MAX_PDF_MB", "100"))
MAX_PDF_BYTES = MAX_PDF_MB * 1024 * 1024
MAX_EXTRACTED_MB = int(os.getenv("MAX_EXTRACTED_MB", "500"))
MAX_EXTRACTED_BYTES = MAX_EXTRACTED_MB * 1024 * 1024
MAX_PDFS_PER_ZIP = int(os.getenv("MAX_PDFS_PER_ZIP", "100"))
MAX_ARCHIVE_ENTRIES = int(os.getenv("MAX_ARCHIVE_ENTRIES", "500"))

app = FastAPI(
    title="PDF Figure Tag to Excel",
    description="Extracts tagged /Figure images from PDFs in a ZIP and creates Excel image reports.",
    version=APP_VERSION,
    docs_url=None,
    redoc_url=None,
)
app.mount("/static", StaticFiles(directory=FRONTEND_DIR), name="static")


@app.get("/", response_class=HTMLResponse)
def home() -> HTMLResponse:
    return HTMLResponse(
        (FRONTEND_DIR / "index.html").read_text(encoding="utf-8"),
        headers={"Cache-Control": "no-store, no-cache, must-revalidate, max-age=0"},
    )


@app.get("/api/health")
def health() -> dict[str, Any]:
    return {
        "status": "ok",
        "service": "PDF Figure Tag to Excel",
        "version": APP_VERSION,
        "max_upload_mb": MAX_UPLOAD_MB,
        "max_pdfs_per_zip": MAX_PDFS_PER_ZIP,
        "max_extracted_mb": MAX_EXTRACTED_MB,
        "author_column": "blank",
        "discipline_column": "blank",
    }


def _safe_name(value: str, fallback: str) -> str:
    # Flatten archive paths and discard unsafe characters; never extract archive paths.
    raw = PurePosixPath(value.replace("\\", "/")).name
    stem = Path(raw).stem
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", stem).strip("._-")
    return (stem or fallback)[:90]


def _chapter_from_filename(filename: str) -> int:
    # Recognize common patterns such as c01, C12, chapter-3; default to 1.
    match = re.search(r"(?:chapter|ch|c)[ _-]*0*(\d{1,3})", Path(filename).stem, re.IGNORECASE)
    return int(match.group(1)) if match else 1


def _write_report(rows: list[dict[str, Any]], report_path: Path) -> None:
    columns = [
        "PDF in uploaded ZIP", "Status", "Pages", "Figure tags",
        "Images embedded in Excel", "Excel report", "Details",
    ]
    with report_path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


async def _save_upload(upload: UploadFile, path: Path) -> None:
    filename = upload.filename or "upload.zip"
    if Path(filename).suffix.lower() != ".zip":
        raise HTTPException(status_code=400, detail="Please choose one ZIP file.")

    total = 0
    prefix = bytearray()
    try:
        with path.open("wb") as output:
            while True:
                chunk = await upload.read(1024 * 1024)
                if not chunk:
                    break
                total += len(chunk)
                if total > MAX_UPLOAD_BYTES:
                    raise HTTPException(
                        status_code=413,
                        detail=f"The ZIP is larger than the {MAX_UPLOAD_MB} MB upload limit.",
                    )
                if len(prefix) < 8:
                    prefix.extend(chunk[:8 - len(prefix)])
                output.write(chunk)
    except Exception:
        path.unlink(missing_ok=True)
        raise
    finally:
        await upload.close()

    if total == 0 or not zipfile.is_zipfile(path):
        path.unlink(missing_ok=True)
        raise HTTPException(status_code=400, detail="The selected file is not a valid ZIP archive.")


def _process_archive(archive_path: Path, work_dir: Path, uploaded_name: str) -> tuple[Path, dict[str, int]]:
    output_dir = work_dir / "excel_reports"
    input_dir = work_dir / "working_pdfs"
    output_dir.mkdir(parents=True, exist_ok=True)
    input_dir.mkdir(parents=True, exist_ok=True)

    rows: list[dict[str, Any]] = []
    totals = {"pdfs_found": 0, "processed": 0, "failed": 0, "figure_tags": 0, "images_embedded": 0}

    try:
        archive = zipfile.ZipFile(archive_path, "r")
    except (OSError, zipfile.BadZipFile) as exc:
        raise ValueError("The ZIP archive could not be opened.") from exc

    with archive:
        infos = archive.infolist()
        if len(infos) > MAX_ARCHIVE_ENTRIES:
            raise ValueError(f"The ZIP contains too many items. Maximum: {MAX_ARCHIVE_ENTRIES}.")

        declared_uncompressed = sum(item.file_size for item in infos if not item.is_dir())
        if declared_uncompressed > MAX_EXTRACTED_BYTES:
            raise ValueError(f"The extracted ZIP contents exceed {MAX_EXTRACTED_MB} MB.")

        pdf_infos = [
            item for item in infos
            if not item.is_dir()
            and PurePosixPath(item.filename.replace("\\", "/")).suffix.lower() == ".pdf"
        ]
        if not pdf_infos:
            raise ValueError("No PDF files were found inside the ZIP.")
        if len(pdf_infos) > MAX_PDFS_PER_ZIP:
            raise ValueError(
                f"The ZIP contains {len(pdf_infos)} PDFs. The current maximum is {MAX_PDFS_PER_ZIP}."
            )

        totals["pdfs_found"] = len(pdf_infos)
        extracted_total = 0

        for index, info in enumerate(pdf_infos, start=1):
            entry_name = info.filename
            safe_stem = _safe_name(entry_name, f"document_{index:03d}")
            row: dict[str, Any] = {"PDF in uploaded ZIP": entry_name}
            input_pdf = input_dir / f"pdf_{index:03d}.pdf"
            output_xlsx_name = f"{index:03d}_{safe_stem}_image_report.xlsx"
            output_xlsx = output_dir / output_xlsx_name

            # Reject ZIP symlinks and encrypted entries rather than following/unlocking them.
            mode = (info.external_attr >> 16) & 0xFFFF
            if stat.S_ISLNK(mode):
                row.update({"Status": "Failed", "Details": "Symbolic-link entries are not supported."})
                rows.append(row)
                totals["failed"] += 1
                continue
            if info.flag_bits & 0x1:
                row.update({"Status": "Failed", "Details": "Password-protected ZIP entries are not supported."})
                rows.append(row)
                totals["failed"] += 1
                continue
            if info.file_size <= 0:
                row.update({"Status": "Failed", "Details": "The PDF entry is empty."})
                rows.append(row)
                totals["failed"] += 1
                continue
            if info.file_size > MAX_PDF_BYTES:
                row.update({"Status": "Failed", "Details": f"PDF exceeds {MAX_PDF_MB} MB."})
                rows.append(row)
                totals["failed"] += 1
                continue

            actual_size = 0
            prefix = bytearray()
            try:
                # Stream each PDF to a controlled temp path; do not use extractall().
                with archive.open(info, "r") as source, input_pdf.open("wb") as target:
                    while True:
                        chunk = source.read(1024 * 1024)
                        if not chunk:
                            break
                        actual_size += len(chunk)
                        extracted_total += len(chunk)
                        if actual_size > MAX_PDF_BYTES:
                            raise ValueError(f"PDF exceeds {MAX_PDF_MB} MB.")
                        if extracted_total > MAX_EXTRACTED_BYTES:
                            raise ValueError(f"The extracted ZIP contents exceed {MAX_EXTRACTED_MB} MB.")
                        if len(prefix) < 8:
                            prefix.extend(chunk[:8 - len(prefix)])
                        target.write(chunk)

                if not bytes(prefix).startswith(b"%PDF-"):
                    raise ValueError("The archive entry does not have a valid PDF header.")

                chapter = _chapter_from_filename(entry_name)
                tags, embedded = build_workbook(input_pdf, output_xlsx, chapter_number=chapter)
                with fitz.open(input_pdf) as doc:
                    page_count = len(doc)

                row.update({
                    "Status": "Completed",
                    "Pages": page_count,
                    "Figure tags": tags,
                    "Images embedded in Excel": embedded,
                    "Excel report": output_xlsx_name,
                    "Details": "Discipline and Author columns left blank.",
                })
                totals["processed"] += 1
                totals["figure_tags"] += tags
                totals["images_embedded"] += embedded
            except Exception as exc:
                output_xlsx.unlink(missing_ok=True)
                row.update({"Status": "Failed", "Details": str(exc)[:500]})
                totals["failed"] += 1
            finally:
                input_pdf.unlink(missing_ok=True)
            rows.append(row)

    report_path = work_dir / "processing_report.csv"
    _write_report(rows, report_path)

    if totals["processed"] == 0:
        details = "; ".join(
            f"{row.get('PDF in uploaded ZIP', 'PDF')}: {row.get('Details', 'Failed')}"
            for row in rows if row.get("Status") == "Failed"
        )
        raise ValueError("No PDF reports could be generated. " + details[:1200])

    archive_stem = _safe_name(uploaded_name, "pdf_figure_excel")
    result_path = work_dir / f"{archive_stem}_excel_reports.zip"
    with zipfile.ZipFile(result_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as result_zip:
        for xlsx_path in sorted(output_dir.glob("*.xlsx")):
            result_zip.write(xlsx_path, arcname=f"Excel_Reports/{xlsx_path.name}")
        result_zip.write(report_path, arcname="processing_report.csv")

    return result_path, totals


@app.post("/api/process-zip")
async def process_zip(zip_file: UploadFile = File(...)) -> FileResponse:
    job_dir = Path(tempfile.mkdtemp(prefix="pdf_figure_excel_job_"))
    uploaded_path = job_dir / "input.zip"
    try:
        await _save_upload(zip_file, uploaded_path)
        result_path, totals = await run_in_threadpool(
            _process_archive, uploaded_path, job_dir, zip_file.filename or "pdfs.zip"
        )
        headers = {
            "X-PDFs-Found": str(totals["pdfs_found"]),
            "X-PDFs-Processed": str(totals["processed"]),
            "X-PDFs-Failed": str(totals["failed"]),
            "X-Figure-Tags": str(totals["figure_tags"]),
            "X-Images-Embedded": str(totals["images_embedded"]),
        }
        return FileResponse(
            path=result_path,
            media_type="application/zip",
            filename=result_path.name,
            headers=headers,
            background=BackgroundTask(shutil.rmtree, job_dir, ignore_errors=True),
        )
    except HTTPException:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise
    except ValueError as exc:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise HTTPException(status_code=500, detail=f"Processing failed: {exc}") from exc
    finally:
        await zip_file.close()

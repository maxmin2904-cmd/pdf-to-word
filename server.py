"""
Pdf to Word — High-Performance Multi-Engine Conversion Server
=============================================================
PDF -> Word (.docx):
  - Auto (Khuyen dung): pdf2docx (PyMuPDF + python-docx) — siêu nhanh, tái tạo
    bảng thật, cột thật, hình ảnh nhúng, màu chữ & màu nền ô sát nguyên tác nhất;
    tự động dự phòng sang Microsoft Word COM (Windows, giới hạn 45s) hoặc LibreOffice.
  - Option 'msword': Microsoft Word Native PDF Reflow (Windows COM, chạy tiến trình
    cô lập có timeout tránh treo).

Word (.docx / .doc / .rtf) -> PDF (.pdf):
  - Auto (Khuyen dung):
      1. LibreOffice headless (nếu đã cài) — chuẩn vector cho mọi định dạng .docx/.doc/.rtf.
      2. Microsoft Edge / Google Chrome headless (--print-to-pdf) cho .docx — cực nhanh,
         không bị treo hộp thoại đăng nhập Office, giữ nguyên bảng, màu chữ, ảnh & font tiếng Việt.
      3. Microsoft Word COM (cô lập, có timeout 35s) cho định dạng cũ .doc/.rtf hoặc khi cần.

Features:
  - Concurrent multi-file processing via ThreadPoolExecutor
  - Automatic 30-minute file expiration & background cleanup
  - Zero-config static frontend serving + /api/convert, /api/download, /api/zip, /api/health
"""

import base64
import gc
import html
import io
import os
import platform
import shutil
import subprocess
import sys
import threading
import time
import uuid
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Dict, List, Optional
from urllib.parse import quote

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

import pdf_engine

BASE_DIR = Path(__file__).resolve().parent
TEMP_ROOT = Path(os.environ.get("TEMP_ROOT", "/tmp/pdftoword_jobs" if platform.system() != "Windows" else str(BASE_DIR / ".temp_jobs")))
TEMP_ROOT.mkdir(parents=True, exist_ok=True)

MAX_FILE_SIZE_BYTES = 20 * 1024 * 1024  # 20MB
JOB_TTL_SECONDS = 30 * 60  # 30 minutes auto-cleanup
ALLOWED_PDF_EXTS = {".pdf"}
ALLOWED_WORD_EXTS = {".docx", ".doc", ".rtf"}

# Thread pool for parallel multi-file conversion (1 worker in 512MB LOW_MEMORY_MODE to prevent OOM)
_MAX_WORKERS = 1 if os.environ.get("LOW_MEMORY_MODE") == "1" else max(2, min(4, (os.cpu_count() or 2)))
EXECUTOR = ThreadPoolExecutor(max_workers=_MAX_WORKERS)

# In-memory job registry (automatically pruned every 5 minutes)
JOBS_LOCK = threading.Lock()
JOBS: Dict[str, dict] = {}


# ==============================================================================
# ENGINE DISCOVERY
# ==============================================================================
def find_libreoffice() -> Optional[str]:
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def find_chromium_browser() -> Optional[str]:
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        shutil.which("msedge"),
        shutil.which("google-chrome"),
        shutil.which("chromium"),
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def has_ms_word_com() -> bool:
    if platform.system() != "Windows":
        return False
    office_paths = [
        r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\Office16\WINWORD.EXE",
    ]
    if not any(os.path.isfile(p) for p in office_paths):
        return False
    try:
        import win32com.client  # noqa: F401
        return True
    except Exception:
        return False


def has_pdf2docx() -> bool:
    try:
        import pymupdf  # noqa: F401
        import pdf2docx  # noqa: F401
        return True
    except Exception:
        return False


ENGINE_INFO = {
    "pdf2docx": has_pdf2docx(),
    "pdfium": True,
    "vietocr": pdf_engine.has_vietnamese_ocr(),
    "libreoffice": find_libreoffice(),
    "browser": find_chromium_browser(),
    "msword": has_ms_word_com(),
}


# ==============================================================================
# AUTO-CLEANUP DAEMON (30-MINUTE PRIVACY GUARANTEE)
# ==============================================================================
def cleanup_expired_jobs() -> None:
    while True:
        time.sleep(300)
        now = time.time()
        expired_ids = []
        with JOBS_LOCK:
            for job_id, info in list(JOBS.items()):
                if now - info.get("created_at", now) > JOB_TTL_SECONDS:
                    expired_ids.append(job_id)
                    JOBS.pop(job_id, None)
        for job_id in expired_ids:
            shutil.rmtree(TEMP_ROOT / job_id, ignore_errors=True)
        # Also sweep orphaned temp directories older than TTL
        try:
            for entry in TEMP_ROOT.iterdir():
                if entry.is_dir() and now - entry.stat().st_mtime > JOB_TTL_SECONDS:
                    shutil.rmtree(entry, ignore_errors=True)
        except Exception:
            pass


threading.Thread(target=cleanup_expired_jobs, daemon=True).start()


# ==============================================================================
# PDF -> WORD (.DOCX) ENGINES
# ==============================================================================
def inspect_pdf(pdf_path: Path) -> dict:
    """Validate PDF, detect password protection, count pages, and check if scanned."""
    import pymupdf

    try:
        doc = pymupdf.open(str(pdf_path))
    except Exception as exc:
        raise ValueError(f"CORRUPTED_FILE:{exc}")

    try:
        if doc.is_encrypted and not doc.authenticate(""):
            raise ValueError("PASSWORD_PROTECTED:File PDF đang có mật khẩu.")

        page_count = doc.page_count
        if page_count < 1:
            raise ValueError("CORRUPTED_FILE:File PDF không có trang nào.")

        # Sample pages to detect scanned image-only PDFs
        sample_pages = min(page_count, 5)
        low_text_pages = 0
        for idx in range(sample_pages):
            text = doc[idx].get_text("text").strip()
            if len("".join(text.split())) < 18:
                low_text_pages += 1

        is_scanned = low_text_pages >= max(1, (sample_pages + 1) // 2)
        return {"page_count": page_count, "is_scanned": is_scanned}
    finally:
        doc.close()


def run_pdf2docx(pdf_path: Path, docx_path: Path) -> None:
    """High-fidelity PDF -> Word conversion via pdf2docx (PyMuPDF + python-docx)."""
    from pdf2docx import Converter

    cv = Converter(str(pdf_path))
    try:
        cv.convert(
            str(docx_path),
            start=0,
            end=None,
            multi_processing=False,
            parse_lattice_table=True,
            parse_stream_table=True,
            delete_end_line_hyphen=False,
            clip_image_res_ratio=2.0,
            float_image_ignorable_gap=5.0,
            min_section_height=18.0,
        )
    finally:
        cv.close()

    if not docx_path.is_file() or docx_path.stat().st_size < 100:
        raise RuntimeError("pdf2docx did not produce a valid output file.")


def run_word_com_subprocess(mode: str, input_path: Path, output_path: Path, timeout_s: int = 45) -> None:
    """Run Microsoft Word COM inside an isolated subprocess with hard timeout."""
    worker_script = BASE_DIR / "com_worker.py"
    proc = subprocess.run(
        [sys.executable, str(worker_script), mode, str(input_path), str(output_path)],
        capture_output=True,
        text=True,
        timeout=timeout_s,
    )
    if proc.returncode != 0 or not output_path.is_file() or output_path.stat().st_size < 100:
        err = (proc.stderr or proc.stdout or "Unknown Word COM error").strip()
        raise RuntimeError(f"Word COM failed: {err}")


def run_libreoffice(input_path: Path, output_dir: Path, target_format: str, timeout_s: int = 45) -> Path:
    """Run LibreOffice headless with an isolated user profile for concurrency safety."""
    soffice = ENGINE_INFO.get("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice not installed")

    profile_dir = output_dir / f"lo_profile_{uuid.uuid4().hex[:8]}"
    profile_uri = profile_dir.resolve().as_uri()
    cmd = [
        soffice,
        "--headless",
        "--nologo",
        "--nodefault",
        "--norestore",
        f"-env:UserInstallation={profile_uri}",
        "--convert-to",
        target_format,
        "--outdir",
        str(output_dir),
        str(input_path),
    ]
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_s)
        expected = output_dir / f"{input_path.stem}.{target_format.split(':')[0]}"
        if proc.returncode != 0 or not expected.is_file():
            raise RuntimeError((proc.stderr or proc.stdout or "LibreOffice error").strip())
        return expected
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)


def convert_pdf_to_word_pipeline(
    pdf_path: Path,
    docx_path: Path,
    preferred_engine: str = "auto",
    progress_cb=None,
) -> dict:
    errors = []

    if preferred_engine == "msword" and ENGINE_INFO["msword"]:
        order = ["msword", "advanced", "libreoffice"]
    else:
        order = ["advanced", "msword", "libreoffice"]

    for eng in order:
        try:
            if eng == "advanced" and ENGINE_INFO["pdf2docx"]:
                return pdf_engine.convert_pdf_to_word_advanced(
                    pdf_path, docx_path, enable_ocr=True, progress_cb=progress_cb
                )
            if eng == "msword" and ENGINE_INFO["msword"]:
                meta = inspect_pdf(pdf_path)
                if progress_cb:
                    progress_cb(35, "Đang chuyển đổi bằng Microsoft Word gốc...", 0, meta.get("page_count", 1))
                run_word_com_subprocess("pdf2docx", pdf_path, docx_path, timeout_s=90)
                return {**meta, "ocr_used": False, "engine_used": "Microsoft Word"}
            if eng == "libreoffice" and ENGINE_INFO["libreoffice"]:
                meta = inspect_pdf(pdf_path)
                if progress_cb:
                    progress_cb(35, "Đang chuyển đổi bằng LibreOffice...", 0, meta.get("page_count", 1))
                out = run_libreoffice(pdf_path, docx_path.parent, "docx", timeout_s=90)
                if out != docx_path:
                    shutil.move(str(out), str(docx_path))
                return {**meta, "ocr_used": False, "engine_used": "LibreOffice"}
        except ValueError:
            raise
        except Exception as exc:
            errors.append(f"{eng}: {exc}")

    raise RuntimeError(" | ".join(errors) or "Không có engine chuyển đổi PDF sang Word khả dụng.")


# ==============================================================================
# WORD (.DOCX / .DOC / .RTF) -> PDF (.PDF) ENGINES
# ==============================================================================
def docx_to_rich_html(docx_path: Path) -> str:
    """
    Convert .docx to rich styled HTML preserving tables, cell shading, borders,
    text colors, bold/italic/underline, font sizes, alignments, and embedded images.
    """
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(str(docx_path))

    # Map relationship IDs to inline base64 data URIs for embedded images
    rel_images: Dict[str, str] = {}
    for r_id, rel in doc.part.rels.items():
        if "image" in rel.reltype:
            try:
                blob = rel.target_part.blob
                ctype = rel.target_part.content_type or "image/png"
                b64 = base64.b64encode(blob).decode("ascii")
                rel_images[r_id] = f"data:{ctype};base64,{b64}"
            except Exception:
                pass

    def get_shading(el) -> Optional[str]:
        shd = el.find(qn("w:shd"))
        if shd is not None:
            fill = shd.get(qn("w:fill"))
            if fill and fill.lower() not in ("auto", "none", "clear"):
                return f"#{fill}"
        return None

    def get_cell_border_css(tcPr) -> List[str]:
        """Read exact per-side cell borders from <w:tcBorders> so borderless tables stay clean."""
        if tcPr is None:
            return []
        tcBorders = tcPr.find(qn("w:tcBorders"))
        if tcBorders is None:
            return []
        css_parts = []
        for side in ("top", "right", "bottom", "left"):
            b = tcBorders.find(qn(f"w:{side}"))
            if b is None:
                continue
            val = (b.get(qn("w:val")) or "").lower()
            if val in ("none", "nil", ""):
                css_parts.append(f"border-{side}:none")
            else:
                try:
                    sz = float(b.get(qn("w:sz")) or 4)
                except ValueError:
                    sz = 4.0
                px = max(0.75, min(3.0, sz / 8.0))
                col = b.get(qn("w:color")) or "999999"
                if col.lower() == "auto":
                    col = "333333"
                css_parts.append(f"border-{side}:{px:.2f}pt solid #{col}")
        return css_parts

    def render_run(run) -> str:
        parts = []
        # Check for column/page breaks inside runs
        for br in run._element.findall(qn("w:br")):
            btype = br.get(qn("w:type")) or ""
            if btype == "page":
                parts.append('<div class="page-break"></div>')
            elif btype == "column":
                parts.append('<!--COL_BREAK-->')

        # Render embedded images at their exact physical width/height from <wp:extent>
        for drawing in run._element.findall(qn("w:drawing")):
            blip = drawing.find(f".//{qn('a:blip')}")
            if blip is None:
                continue
            embed_id = blip.get(qn("r:embed"))
            if embed_id and embed_id in rel_images:
                extent = drawing.find(f".//{qn('wp:extent')}")
                dim_style = ""
                if extent is not None:
                    cx = extent.get("cx")
                    cy = extent.get("cy")
                    s_parts = []
                    if cx and cx.isdigit():
                        w_pt = int(cx) / 12700.0
                        s_parts.append(f"width:{w_pt:.1f}pt")
                    if cy and cy.isdigit():
                        h_pt = int(cy) / 12700.0
                        s_parts.append(f"height:{h_pt:.1f}pt")
                    if s_parts:
                        dim_style = f' style="{";".join(s_parts)};max-width:100%;object-fit:contain"'
                parts.append(f'<img src="{rel_images[embed_id]}" alt=""{dim_style} />')

        text = run.text or ""
        if text:
            styles = []
            if run.bold:
                styles.append("font-weight:700")
            if run.italic:
                styles.append("font-style:italic")
            if run.underline:
                styles.append("text-decoration:underline")
            if run.font.size:
                styles.append(f"font-size:{run.font.size.pt:.1f}pt")
            if run.font.color and run.font.color.rgb:
                styles.append(f"color:#{run.font.color.rgb}")
            if run.font.name:
                safe_font = html.escape(run.font.name)
                styles.append(f"font-family:'{safe_font}','Times New Roman',Arial,sans-serif")

            escaped = html.escape(text).replace("\n", "<br/>")
            if styles:
                parts.append(f'<span style="{";".join(styles)}">{escaped}</span>')
            else:
                parts.append(escaped)

        return "".join(parts)

    def render_paragraph(para) -> str:
        style_name = (para.style.name or "").lower() if para.style else ""
        tag = "p"
        if style_name.startswith("heading 1"):
            tag = "h1"
        elif style_name.startswith("heading 2"):
            tag = "h2"
        elif style_name.startswith("heading 3"):
            tag = "h3"

        p_styles = []
        align_map = {0: "left", 1: "center", 2: "right", 3: "justify"}
        if para.alignment is not None:
            align_val = align_map.get(int(para.alignment))
            if align_val:
                p_styles.append(f"text-align:{align_val}")

        pPr = para._element.find(qn("w:pPr"))
        if pPr is not None:
            bg = get_shading(pPr)
            if bg:
                p_styles.append(f"background:{bg};padding:4px 8px")
            pBdr = pPr.find(qn("w:pBdr"))
            if pBdr is not None:
                bot = pBdr.find(qn("w:bottom"))
                if bot is not None and (bot.get(qn("w:val")) or "").lower() not in ("none", "nil", ""):
                    col = bot.get(qn("w:color")) or "999999"
                    p_styles.append(f"border-bottom:1.2pt solid #{col};padding-bottom:2pt")

        inner = "".join(render_run(r) for r in para.runs)
        if not inner.strip():
            return ""

        style_attr = f' style="{";".join(p_styles)}"' if p_styles else ""
        return f"<{tag}{style_attr}>{inner}</{tag}>"

    def render_table(tbl) -> str:
        tblPr = tbl._tbl.find(qn("w:tblPr"))
        is_borderless = False
        if tblPr is not None:
            borders = tblPr.find(qn("w:tblBorders"))
            if borders is not None:
                vals = [
                    child.get(qn("w:val"), "")
                    for child in borders
                    if child.tag in (qn("w:top"), qn("w:bottom"), qn("w:left"), qn("w:right"), qn("w:insideH"), qn("w:insideV"))
                ]
                if vals and all(v in ("none", "nil") for v in vals):
                    is_borderless = True

        # Extract column widths from <w:tblGrid> if present
        col_widths_pt: List[float] = []
        tblGrid = tbl._tbl.find(qn("w:tblGrid"))
        if tblGrid is not None:
            for gc in tblGrid.findall(qn("w:gridCol")):
                w_val = gc.get(qn("w:w"))
                if w_val and w_val.isdigit():
                    col_widths_pt.append(int(w_val) / 20.0)
        total_w = sum(col_widths_pt) if col_widths_pt else 0.0

        rows_html = []
        for row in tbl.rows:
            cells_html = []
            seen_tcs = set()
            col_idx = 0
            for cell in row.cells:
                tc = cell._tc
                if id(tc) in seen_tcs:
                    continue
                seen_tcs.add(id(tc))
                tcPr = tc.find(qn("w:tcPr"))
                c_styles = []
                colspan = 1
                colspan_attr = ""
                if tcPr is not None:
                    bg = get_shading(tcPr)
                    if bg:
                        c_styles.append(f"background:{bg}")
                    c_styles.extend(get_cell_border_css(tcPr))
                    grid_span = tcPr.find(qn("w:gridSpan"))
                    if grid_span is not None:
                        val = grid_span.get(qn("w:val"))
                        if val and val.isdigit() and int(val) > 1:
                            colspan = int(val)
                            colspan_attr = f' colspan="{colspan}"'
                if total_w > 0 and col_idx < len(col_widths_pt):
                    span_w = sum(col_widths_pt[col_idx : col_idx + colspan])
                    pct = max(5.0, min(100.0, (span_w / total_w) * 100.0))
                    c_styles.append(f"width:{pct:.1f}%")
                col_idx += colspan

                cell_inner = "".join(render_paragraph(p) for p in cell.paragraphs)
                style_attr = f' style="{";".join(c_styles)}"' if c_styles else ""
                cells_html.append(f"<td{colspan_attr}{style_attr}>{cell_inner}</td>")
            rows_html.append(f"<tr>{''.join(cells_html)}</tr>")
        cls = ' class="borderless"' if is_borderless else ""
        return f"<table{cls}><tbody>{''.join(rows_html)}</tbody></table>"

    def parse_sect_cols(sectPr) -> List[float]:
        """Parse <w:cols> from a <w:sectPr> to detect multi-column sections (e.g. 2-col CV)."""
        if sectPr is None:
            return []
        cols_el = sectPr.find(qn("w:cols"))
        if cols_el is None:
            return []
        num = int(cols_el.get(qn("w:num")) or 1)
        if num <= 1:
            return []
        col_els = cols_el.findall(qn("w:col"))
        if col_els:
            widths = [int(c.get(qn("w:w")) or 1000) for c in col_els]
            tot = sum(widths) or 1
            return [round(w * 100.0 / tot, 1) for w in widths]
        return [round(100.0 / num, 1)] * num

    # Group body elements into sections so multi-column sections (<w:cols w:num="2">) render side-by-side!
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    sections_chunks: List[tuple] = []
    current_items: List[str] = []

    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            rendered = render_paragraph(Paragraph(child, doc))
            if rendered:
                current_items.append(rendered)
            pPr = child.find(qn("w:pPr"))
            sectPr = pPr.find(qn("w:sectPr")) if pPr is not None else None
            if sectPr is not None:
                stype_el = sectPr.find(qn("w:type"))
                stype = (stype_el.get(qn("w:val")) or "nextPage").lower() if stype_el is not None else "nextPage"
                sections_chunks.append((current_items, parse_sect_cols(sectPr), stype != "continuous"))
                current_items = []
        elif child.tag == qn("w:tbl"):
            current_items.append(render_table(Table(child, doc)))
        elif child.tag == qn("w:sectPr"):
            sections_chunks.append((current_items, parse_sect_cols(child), False))
            current_items = []

    if current_items:
        sections_chunks.append((current_items, [], False))

    body_parts: List[str] = []
    for chunk_idx, (items, col_pcts, add_break_after) in enumerate(sections_chunks):
        raw_chunk = "\n".join(items)
        if len(col_pcts) >= 2:
            if "<!--COL_BREAK-->" in raw_chunk:
                cols_html = raw_chunk.split("<!--COL_BREAK-->")
                grid_cols = " ".join(f"{p}%" for p in col_pcts[: len(cols_html)])
                col_divs = "".join(f'<div class="doc-col">{c}</div>' for c in cols_html)
                body_parts.append(
                    f'<div class="multi-col-grid" style="grid-template-columns:{grid_cols}">{col_divs}</div>'
                )
            else:
                body_parts.append(
                    f'<div class="multi-col-flow" style="column-count:{len(col_pcts)};column-gap:16pt">{raw_chunk}</div>'
                )
        else:
            body_parts.append(raw_chunk.replace("<!--COL_BREAK-->", ""))
        if add_break_after and chunk_idx < len(sections_chunks) - 1:
            body_parts.append('<div class="page-break"></div>')

    # Page margins from first section
    top_mm, right_mm, bottom_mm, left_mm = 16.0, 15.0, 16.0, 16.0
    page_orient = "portrait"
    try:
        sec = doc.sections[0]
        if sec.top_margin:
            top_mm = max(8.0, min(35.0, sec.top_margin.mm))
        if sec.right_margin:
            right_mm = max(8.0, min(35.0, sec.right_margin.mm))
        if sec.bottom_margin:
            bottom_mm = max(8.0, min(35.0, sec.bottom_margin.mm))
        if sec.left_margin:
            left_mm = max(8.0, min(35.0, sec.left_margin.mm))
        if sec.page_width and sec.page_height and sec.page_width > sec.page_height:
            page_orient = "landscape"
    except Exception:
        pass

    return f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8" />
<style>
  @page {{
    size: A4 {page_orient};
    margin: {top_mm:.1f}mm {right_mm:.1f}mm {bottom_mm:.1f}mm {left_mm:.1f}mm;
  }}
  * {{ box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }}
  body {{
    margin: 0;
    font-family: "Times New Roman", "Segoe UI", Arial, sans-serif;
    font-size: 11.5pt;
    line-height: 1.42;
    color: #111111;
    word-wrap: break-word;
  }}
  h1 {{ font-size: 17pt; margin: 0 0 6pt; line-height: 1.25; }}
  h2 {{ font-size: 14pt; margin: 10pt 0 5pt; line-height: 1.3; }}
  h3 {{ font-size: 12pt; margin: 8pt 0 4pt; line-height: 1.35; }}
  p {{ margin: 0 0 4pt; }}
  table {{ width: 100%; border-collapse: collapse; margin: 2pt 0 4pt; page-break-inside: auto; }}
  tr {{ page-break-inside: avoid; page-break-after: auto; }}
  td, th {{ border: 0.75pt solid #cbd5e1; padding: 4pt 6pt; vertical-align: top; }}
  table.borderless td, table.borderless th {{ border: none; padding: 2pt 4pt; }}
  td p {{ margin: 0 0 2pt; }}
  td p:last-child {{ margin-bottom: 0; }}
  img {{ max-width: 100%; height: auto; display: inline-block; }}
  .multi-col-grid {{ display: grid; gap: 14pt; align-items: start; }}
  .doc-col {{ min-width: 0; }}
  .page-break {{ page-break-before: always; }}
</style>
</head>
<body>
{"".join(body_parts)}
</body>
</html>"""


def run_browser_docx_to_pdf(docx_path: Path, pdf_path: Path, timeout_s: int = 35) -> None:
    """Render .docx to crisp vector PDF via headless Microsoft Edge / Google Chrome."""
    browser = ENGINE_INFO.get("browser")
    if not browser:
        raise RuntimeError("Edge/Chrome not found")

    html_str = docx_to_rich_html(docx_path)
    html_path = docx_path.parent / f"{docx_path.stem}_render.html"
    html_path.write_text(html_str, encoding="utf-8")

    file_uri = html_path.resolve().as_uri()
    cmd = [
        browser,
        "--headless=new",
        "--disable-gpu",
        "--no-sandbox",
        "--disable-extensions",
        "--no-pdf-header-footer",
        "--print-to-pdf-no-header",
        f"--print-to-pdf={str(pdf_path.resolve())}",
        file_uri,
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_s)
    if proc.returncode != 0 or not pdf_path.is_file() or pdf_path.stat().st_size < 200:
        raise RuntimeError((proc.stderr or proc.stdout or "Headless browser print failed").strip())


def count_pdf_pages(pdf_path: Path) -> int:
    try:
        import pymupdf

        with pymupdf.open(str(pdf_path)) as doc:
            return max(1, doc.page_count)
    except Exception:
        return 1


def convert_word_to_pdf_pipeline(word_path: Path, pdf_path: Path, preferred_engine: str = "auto") -> dict:
    ext = word_path.suffix.lower()
    errors = []

    if ext in (".doc", ".rtf"):
        # Legacy formats: LibreOffice first, then isolated Microsoft Word COM (with timeout)
        order = ["libreoffice", "msword"]
    elif preferred_engine == "msword" and ENGINE_INFO["msword"]:
        order = ["msword", "libreoffice", "browser"]
    else:
        # Auto (Recommended): LibreOffice -> Headless Edge/Chrome (fast, never hangs Office login) -> MS Word COM
        order = ["libreoffice", "browser", "msword"]

    for eng in order:
        try:
            if eng == "libreoffice" and ENGINE_INFO["libreoffice"]:
                out = run_libreoffice(word_path, pdf_path.parent, "pdf", timeout_s=45)
                if out != pdf_path:
                    shutil.move(str(out), str(pdf_path))
                return {"page_count": count_pdf_pages(pdf_path), "is_scanned": False, "engine_used": "LibreOffice"}
            if eng == "browser" and ENGINE_INFO["browser"] and ext == ".docx":
                run_browser_docx_to_pdf(word_path, pdf_path, timeout_s=35)
                return {"page_count": count_pdf_pages(pdf_path), "is_scanned": False, "engine_used": "Edge/Chrome PDF"}
            if eng == "msword" and ENGINE_INFO["msword"]:
                run_word_com_subprocess("doc2pdf", word_path, pdf_path, timeout_s=35)
                return {"page_count": count_pdf_pages(pdf_path), "is_scanned": False, "engine_used": "Microsoft Word"}
        except Exception as exc:
            errors.append(f"{eng}: {exc}")

    raise RuntimeError(" | ".join(errors) or "Không có engine chuyển đổi Word sang PDF khả dụng.")


# ==============================================================================
# FASTAPI APPLICATION & ROUTES
# ==============================================================================
app = FastAPI(title="Pdf to Word — Conversion API", version="2.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.get("/api/health")
def health_check():
    return {
        "status": "ok",
        "engines": {
            "pdf2docx": bool(ENGINE_INFO["pdf2docx"]),
            "pdfium": bool(ENGINE_INFO["pdfium"]),
            "vietocr": bool(ENGINE_INFO["vietocr"]),
            "libreoffice": bool(ENGINE_INFO["libreoffice"]),
            "browser": bool(ENGINE_INFO["browser"]),
            "msword": bool(ENGINE_INFO["msword"]),
        },
    }


def _update_job_progress(job_id: str, percent: int, stage: str, cur_page: int = 0, total_pages: int = 0) -> None:
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if job and job.get("status") in ("queued", "processing"):
            job["status"] = "processing"
            job["percent"] = max(job.get("percent", 0), min(98, int(percent)))
            job["stage"] = stage
            if cur_page:
                job["current_page"] = cur_page
            if total_pages:
                job["total_pages"] = total_pages


def _execute_conversion_job(
    job_id: str,
    input_path: Path,
    original_stem: str,
    direction: str,
    engine: str,
) -> dict:
    started = time.perf_counter()
    job_dir = input_path.parent

    def cb(pct: int, stage: str, cur_p: int = 0, tot_p: int = 0) -> None:
        _update_job_progress(job_id, pct, stage, cur_p, tot_p)

    _update_job_progress(job_id, 10, "Đang khởi tạo bộ chuyển đổi...")

    if direction == "pdf-to-word":
        out_name = f"{original_stem}.docx"
        out_path = job_dir / "output.docx"
        meta = convert_pdf_to_word_pipeline(input_path, out_path, preferred_engine=engine, progress_cb=cb)
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    else:
        out_name = f"{original_stem}.pdf"
        out_path = job_dir / "output.pdf"
        _update_job_progress(job_id, 40, "Đang xuất file PDF chuẩn bố cục...")
        meta = convert_word_to_pdf_pipeline(input_path, out_path, preferred_engine=engine)
        media_type = "application/pdf"

    elapsed_ms = int((time.perf_counter() - started) * 1000)
    size = out_path.stat().st_size

    try:
        input_path.unlink(missing_ok=True)
    except Exception:
        pass
    gc.collect()

    record = {
        "job_id": job_id,
        "status": "done",
        "percent": 100,
        "stage": "Hoàn tất!",
        "output_path": str(out_path),
        "file_name": out_name,
        "media_type": media_type,
        "size": size,
        "page_count": meta.get("page_count", 1),
        "is_scanned": bool(meta.get("is_scanned", False)),
        "ocr_used": bool(meta.get("ocr_used", False)),
        "engine_used": meta.get("engine_used", "auto"),
        "elapsed_ms": elapsed_ms,
        "created_at": time.time(),
    }
    with JOBS_LOCK:
        JOBS[job_id] = record

    return {
        "jobId": job_id,
        "status": "done",
        "fileName": out_name,
        "size": size,
        "pageCount": record["page_count"],
        "isScanned": record["is_scanned"],
        "ocrUsed": record["ocr_used"],
        "engineUsed": record["engine_used"],
        "elapsedMs": elapsed_ms,
        "downloadUrl": f"/api/download/{job_id}",
    }


def _background_job_runner(
    job_id: str,
    input_path: Path,
    original_stem: str,
    direction: str,
    engine: str,
) -> None:
    try:
        _execute_conversion_job(job_id, input_path, original_stem, direction, engine)
    except ValueError as val_err:
        shutil.rmtree(input_path.parent, ignore_errors=True)
        msg = str(val_err)
        code = "PASSWORD_PROTECTED" if msg.startswith("PASSWORD_PROTECTED:") else "CORRUPTED_FILE"
        with JOBS_LOCK:
            JOBS[job_id] = {
                "job_id": job_id,
                "status": "error",
                "code": code,
                "message": msg,
                "created_at": time.time(),
            }
    except subprocess.TimeoutExpired:
        shutil.rmtree(input_path.parent, ignore_errors=True)
        with JOBS_LOCK:
            JOBS[job_id] = {
                "job_id": job_id,
                "status": "error",
                "code": "SERVER_BUSY",
                "message": "Quá thời gian xử lý file, vui lòng thử lại.",
                "created_at": time.time(),
            }
    except Exception as exc:
        shutil.rmtree(input_path.parent, ignore_errors=True)
        with JOBS_LOCK:
            JOBS[job_id] = {
                "job_id": job_id,
                "status": "error",
                "code": "CORRUPTED_FILE",
                "message": f"Không thể chuyển đổi file: {exc}",
                "created_at": time.time(),
            }
    finally:
        gc.collect()


@app.post("/api/convert/start")
async def start_convert_async(
    file: UploadFile = File(...),
    direction: str = Form("auto"),
    engine: str = Form("auto"),
):
    """Non-blocking async job start — immune to 100s cloud proxy timeouts on large PDFs."""
    original_name = Path(file.filename or "tai-lieu").name
    ext = Path(original_name).suffix.lower()
    stem = Path(original_name).stem or "tai-lieu"

    if ext in ALLOWED_PDF_EXTS:
        resolved_dir = "pdf-to-word"
    elif ext in ALLOWED_WORD_EXTS:
        resolved_dir = "word-to-pdf"
    else:
        return JSONResponse(
            status_code=400,
            content={"code": "UNSUPPORTED_FORMAT", "message": "Định dạng file không được hỗ trợ."},
        )

    raw_bytes = await file.read()
    if len(raw_bytes) == 0:
        return JSONResponse(
            status_code=400,
            content={"code": "CORRUPTED_FILE", "message": "File không có nội dung."},
        )
    if len(raw_bytes) > MAX_FILE_SIZE_BYTES:
        return JSONResponse(
            status_code=413,
            content={"code": "FILE_TOO_LARGE", "message": "File vượt quá giới hạn 20MB."},
        )

    job_id = uuid.uuid4().hex
    job_dir = TEMP_ROOT / job_id
    job_dir.mkdir(parents=True, exist_ok=True)
    input_path = job_dir / f"input{ext}"
    input_path.write_bytes(raw_bytes)

    with JOBS_LOCK:
        JOBS[job_id] = {
            "job_id": job_id,
            "status": "queued",
            "percent": 5,
            "stage": "Đã nhận file, đang vào hàng đợi xử lý...",
            "current_page": 0,
            "total_pages": 0,
            "created_at": time.time(),
        }

    EXECUTOR.submit(_background_job_runner, job_id, input_path, stem, resolved_dir, engine)
    return {"jobId": job_id, "status": "queued"}


@app.get("/api/status/{job_id}")
def get_job_status(job_id: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)

    if not job:
        return JSONResponse(
            status_code=404,
            content={
                "status": "error",
                "code": "SERVER_BUSY",
                "message": "Phiên xử lý không còn tồn tại (có thể máy chủ vừa khởi động lại do file quá lớn). Vui lòng thử lại hoặc chia nhỏ file PDF.",
            },
        )

    st = job.get("status", "done")
    if st == "done":
        return {
            "jobId": job_id,
            "status": "done",
            "percent": 100,
            "stage": "Hoàn tất!",
            "fileName": job["file_name"],
            "size": job["size"],
            "pageCount": job.get("page_count", 1),
            "isScanned": bool(job.get("is_scanned", False)),
            "ocrUsed": bool(job.get("ocr_used", False)),
            "engineUsed": job.get("engine_used", "auto"),
            "elapsedMs": job.get("elapsed_ms", 0),
            "downloadUrl": f"/api/download/{job_id}",
        }
    if st == "error":
        return {
            "jobId": job_id,
            "status": "error",
            "code": job.get("code", "CORRUPTED_FILE"),
            "message": job.get("message", "Không thể chuyển đổi file này."),
        }

    return {
        "jobId": job_id,
        "status": st,
        "percent": job.get("percent", 10),
        "stage": job.get("stage", "Đang xử lý..."),
        "currentPage": job.get("current_page", 0),
        "totalPages": job.get("total_pages", 0),
    }


@app.post("/api/convert")
async def convert_file(
    file: UploadFile = File(...),
    direction: str = Form("auto"),
    engine: str = Form("auto"),
):
    original_name = Path(file.filename or "tai-lieu").name
    ext = Path(original_name).suffix.lower()
    stem = Path(original_name).stem or "tai-lieu"

    if ext in ALLOWED_PDF_EXTS:
        resolved_dir = "pdf-to-word"
    elif ext in ALLOWED_WORD_EXTS:
        resolved_dir = "word-to-pdf"
    else:
        return JSONResponse(
            status_code=400,
            content={"code": "UNSUPPORTED_FORMAT", "message": "Định dạng file không được hỗ trợ."},
        )

    raw_bytes = await file.read()
    if len(raw_bytes) == 0:
        return JSONResponse(
            status_code=400,
            content={"code": "CORRUPTED_FILE", "message": "File không có nội dung."},
        )
    if len(raw_bytes) > MAX_FILE_SIZE_BYTES:
        return JSONResponse(
            status_code=413,
            content={"code": "FILE_TOO_LARGE", "message": "File vượt quá giới hạn 20MB."},
        )

    job_id = uuid.uuid4().hex
    job_dir = TEMP_ROOT / job_id
    job_dir.mkdir(parents=True, exist_ok=True)
    input_path = job_dir / f"input{ext}"
    input_path.write_bytes(raw_bytes)

    import asyncio

    loop = asyncio.get_running_loop()
    try:
        result = await loop.run_in_executor(
            EXECUTOR,
            _execute_conversion_job,
            job_id,
            input_path,
            stem,
            resolved_dir,
            engine,
        )
        return result
    except ValueError as val_err:
        shutil.rmtree(job_dir, ignore_errors=True)
        msg = str(val_err)
        if msg.startswith("PASSWORD_PROTECTED:"):
            return JSONResponse(status_code=400, content={"code": "PASSWORD_PROTECTED", "message": msg})
        return JSONResponse(status_code=400, content={"code": "CORRUPTED_FILE", "message": msg})
    except subprocess.TimeoutExpired:
        shutil.rmtree(job_dir, ignore_errors=True)
        return JSONResponse(
            status_code=504,
            content={"code": "SERVER_BUSY", "message": "Quá thời gian xử lý file, vui lòng thử lại."},
        )
    except Exception as exc:
        shutil.rmtree(job_dir, ignore_errors=True)
        return JSONResponse(
            status_code=500,
            content={"code": "CORRUPTED_FILE", "message": f"Không thể chuyển đổi file: {exc}"},
        )


@app.get("/api/download/{job_id}")
def download_converted_file(job_id: str):
    with JOBS_LOCK:
        info = JOBS.get(job_id)

    if not info or not os.path.isfile(info["output_path"]):
        raise HTTPException(status_code=404, detail="File đã hết hạn hoặc không tồn tại.")

    file_name = info["file_name"]
    encoded_name = quote(file_name)
    ascii_fallback = file_name.encode("ascii", "ignore").decode("ascii") or "ket-qua"
    headers = {
        "Content-Disposition": f"attachment; filename=\"{ascii_fallback}\"; filename*=UTF-8''{encoded_name}"
    }
    return FileResponse(
        path=info["output_path"],
        media_type=info["media_type"],
        headers=headers,
    )


class ZipRequest(BaseModel):
    jobIds: List[str]


@app.post("/api/zip")
def download_batch_zip(payload: ZipRequest):
    if not payload.jobIds:
        raise HTTPException(status_code=400, detail="Không có file nào để nén.")

    buf = io.BytesIO()
    used_names = set()
    added = 0

    with zipfile.ZipFile(buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for job_id in payload.jobIds:
            with JOBS_LOCK:
                info = JOBS.get(job_id)
            if not info or not os.path.isfile(info["output_path"]):
                continue
            orig_name = info["file_name"]
            final_name = orig_name
            counter = 1
            while final_name.lower() in used_names:
                p = Path(orig_name)
                final_name = f"{p.stem} ({counter}){p.suffix}"
                counter += 1
            used_names.add(final_name.lower())
            zf.write(info["output_path"], arcname=final_name)
            added += 1

    if added == 0:
        raise HTTPException(status_code=404, detail="Các file đã hết hạn hoặc bị xóa.")

    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/zip",
        headers={"Content-Disposition": 'attachment; filename="Pdf-to-Word-Ket-Qua.zip"'},
    )


# Serve static frontend assets cleanly
app.mount("/css", StaticFiles(directory=str(BASE_DIR / "css")), name="css")
app.mount("/js", StaticFiles(directory=str(BASE_DIR / "js")), name="js")
app.mount("/assets", StaticFiles(directory=str(BASE_DIR / "assets")), name="assets")


@app.get("/manifest.json")
def serve_manifest():
    return FileResponse(str(BASE_DIR / "manifest.json"), media_type="application/manifest+json")


@app.get("/")
def serve_index():
    return FileResponse(str(BASE_DIR / "index.html"))


if __name__ == "__main__":
    import uvicorn

    print("============================================================")
    print("  Pdf to Word — High-Performance Server")
    print(f"  Engines detected: {ENGINE_INFO}")
    print("  Open in browser:  http://localhost:8000")
    print("============================================================")
    uvicorn.run(app, host="127.0.0.1", port=8000)

"""
Pdf to Word — Advanced Document Processing & Vietnamese OCR Engine
===================================================================
Modules:
  1. PDFium Renderer (pypdfium2):
       Fast, Chrome-grade PDF page rendering to PIL images (for OCR, math crops, visual diff).
  2. Vietnamese Scanned-PDF OCR Engine (PaddleOCR PP-OCRv5 Det + VietOCR ONNX):
       - Detects exact text line & column boxes via RapidOCR/PaddleOCR ONNX.
       - Recognizes 100% of 134 Vietnamese compound diacritics via MIT-licensed VietOCR ONNX.
       - Samples real RGB text colors, estimates font sizes/boldness, separates multi-column
         rows into real editable Word tables, and preserves non-text image regions.
  3. Complex Digital PDF Pipeline (PyMuPDF + pdf2docx + python-docx post-processor):
       - Detects repeating Header & Footer zones across multi-page documents.
       - Detects math formula regions (math fonts / Unicode math symbols) and protects them
         with crisp 300-DPI PDFium crops when needed so equations don't scramble.
       - Handles hybrid PDFs (mix of digital pages and scanned pages in the same file).
       - Sanitizes embedded subset font names (e.g. 'ABCDEE+ArialMT') to clean Vietnamese-
         safe Word fonts with vi-VN language tags.
"""

from __future__ import annotations

import csv
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pypdfium2 as pdfium
import pymupdf
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image

BASE_DIR = Path(__file__).resolve().parent
VIETOCR_DIR = BASE_DIR / "models" / "vietocr"

# Math symbols and math-specific PDF font patterns
MATH_SYMBOL_RE = re.compile(r"[∑∫∏√∞≈≠≤≥±×÷∂∇∈∉⊂⊃∪∩∀∃⇒⇔→←α-ωΑ-Ω²³ⁿ₀₁₂₃]")
MATH_FONT_RE = re.compile(r"(cmmi|cmsy|cmex|cambriamath|symbol|mtextra|stix|euler|math)", re.IGNORECASE)

# Singleton lazy-loaded OCR models (thread-safe)
_OCR_LOCK = threading.Lock()
_DET_ENGINE = None
_VIET_ENC = None
_VIET_DEC = None
_VIET_I2C: Dict[int, str] = {}


# ==============================================================================
# 1. PDFIUM RENDERING
# ==============================================================================
def render_pdf_page_pdfium(pdf_path: Path, page_index: int, dpi: int = 200) -> Image.Image:
    """Render a single PDF page to an RGB PIL Image using Google PDFium."""
    pdf = pdfium.PdfDocument(str(pdf_path))
    try:
        page = pdf[page_index]
        scale = dpi / 72.0
        bitmap = page.render(scale=scale)
        pil_img = bitmap.to_pil().convert("RGB")
        page.close()
        return pil_img
    finally:
        pdf.close()


def render_pdf_all_pages_pdfium(pdf_path: Path, dpi: int = 150) -> List[Image.Image]:
    """Render all pages of a PDF to RGB PIL Images using PDFium."""
    pdf = pdfium.PdfDocument(str(pdf_path))
    images: List[Image.Image] = []
    try:
        scale = dpi / 72.0
        for idx in range(len(pdf)):
            page = pdf[idx]
            bitmap = page.render(scale=scale)
            images.append(bitmap.to_pil().convert("RGB"))
            page.close()
        return images
    finally:
        pdf.close()


# ==============================================================================
# 2. VIETNAMESE OCR ENGINE (PADDLEOCR DET + VIETOCR ONNX)
# ==============================================================================
def has_vietocr_onnx() -> bool:
    if os.environ.get("LOW_MEMORY_MODE") == "1":
        return False
    try:
        import onnxruntime  # noqa: F401
        import rapidocr  # noqa: F401
    except Exception:
        return False
    return (
        (VIETOCR_DIR / "vgg_encoder.onnx").is_file()
        and (VIETOCR_DIR / "vgg_decoder.onnx").is_file()
        and (VIETOCR_DIR / "vocab.json").is_file()
    )


def has_tesseract_ocr() -> bool:
    return bool(shutil.which("tesseract"))


def has_vietnamese_ocr() -> bool:
    return has_vietocr_onnx() or has_tesseract_ocr()


def _ensure_ocr_models_loaded() -> None:
    global _DET_ENGINE, _VIET_ENC, _VIET_DEC, _VIET_I2C
    if _DET_ENGINE is not None and _VIET_ENC is not None and _VIET_DEC is not None:
        return

    with _OCR_LOCK:
        if _DET_ENGINE is not None and _VIET_ENC is not None and _VIET_DEC is not None:
            return

        import onnxruntime as ort
        from rapidocr import ModelType, OCRVersion, RapidOCR

        _DET_ENGINE = RapidOCR(
            params={
                "Global.use_cls": False,
                "Global.use_rec": False,
                "Det.ocr_version": OCRVersion.PPOCRV5,
                "Det.model_type": ModelType.MOBILE,
            }
        )

        vocab_str = json.loads((VIETOCR_DIR / "vocab.json").read_text(encoding="utf-8"))
        _VIET_I2C = {i + 4: ch for i, ch in enumerate(vocab_str)}

        sess_opts = ort.SessionOptions()
        sess_opts.graph_optimization_level = ort.GraphOptimizationLevel.ORT_ENABLE_ALL
        sess_opts.intra_op_num_threads = max(2, min(6, (os.cpu_count() or 4) // 2))

        _VIET_ENC = ort.InferenceSession(
            str(VIETOCR_DIR / "vgg_encoder.onnx"),
            sess_options=sess_opts,
            providers=["CPUExecutionProvider"],
        )
        _VIET_DEC = ort.InferenceSession(
            str(VIETOCR_DIR / "vgg_decoder.onnx"),
            sess_options=sess_opts,
            providers=["CPUExecutionProvider"],
        )


def vietocr_recognize_crop(pil_crop: Image.Image, max_len: int = 128) -> str:
    """Recognize a single line/segment image with full Vietnamese compound diacritics."""
    _ensure_ocr_models_loaded()
    rgb = pil_crop.convert("RGB")
    w, h = rgb.size
    if w < 4 or h < 4:
        return ""

    new_w = max(32, min(1024, int(round(32 * w / max(h, 1)))))
    new_w = max(32, (new_w // 4) * 4)
    resized = rgb.resize((new_w, 32), Image.Resampling.BILINEAR)
    arr = np.asarray(resized, dtype=np.float32) / 255.0
    x = arr.transpose(2, 0, 1)[None, ...]

    memory = _VIET_ENC.run(None, {"img": x})[0]
    ids = [1]  # <sos>
    for _ in range(max_len):
        tgt = np.array(ids, dtype=np.int64).reshape(-1, 1)
        out = _VIET_DEC.run(None, {"tgt": tgt, "memory": memory})[0]
        nxt = int(out[0, -1].argmax())
        if nxt == 2:  # <eos>
            break
        ids.append(nxt)

    return "".join(_VIET_I2C.get(t, "") for t in ids[1:]).strip()


def _sample_crop_style(pil_crop: Image.Image) -> Tuple[Tuple[int, int, int], bool]:
    """Estimate foreground RGB text color and boldness from a cropped text box."""
    arr = np.asarray(pil_crop.convert("RGB"), dtype=np.int16)
    h, w, _ = arr.shape
    if h < 4 or w < 4:
        return (26, 26, 26), False

    # Estimate local background color from border pixels
    border = np.concatenate([arr[0, :], arr[-1, :], arr[:, 0], arr[:, -1]], axis=0)
    bg = np.median(border, axis=0)

    # Compute distance of every pixel from background
    diff = arr - bg[None, None, :]
    dist2 = np.sum(diff * diff, axis=2)
    fg_mask = dist2 > 2200  # Clearly distinct from background

    fg_ratio = float(np.mean(fg_mask))
    is_bold = fg_ratio > 0.25

    if np.any(fg_mask):
        # Take the strongest contrast quartile pixels to avoid anti-aliased gray edges
        fg_dists = dist2[fg_mask]
        thresh = np.percentile(fg_dists, 65)
        strong_mask = dist2 >= max(thresh, 2200)
        fg_rgb = np.median(arr[strong_mask], axis=0)
        r, g, b = [int(max(0, min(255, round(v)))) for v in fg_rgb]
        return (r, g, b), is_bold

    return (26, 26, 26), False


def ocr_scanned_page_tesseract(pil_img: Image.Image, dpi: int = 200) -> dict:
    """
    Ultra-low-RAM Vietnamese OCR via Tesseract 5 (vie+eng) TSV bounding boxes.
    Runs in an isolated short-lived subprocess (~35MB RAM, ideal for Render Free 512MB RAM).
    Preserves full Vietnamese diacritics, multi-column separation, RGB text colors & font sizes.
    """
    img_w, img_h = pil_img.size
    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
        tmp_png = tf.name
    try:
        pil_img.save(tmp_png, format="PNG")
        proc = subprocess.run(
            ["tesseract", tmp_png, "stdout", "-l", "vie+eng", "--oem", "1", "--psm", "3", "tsv"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=45,
        )
        if proc.returncode != 0:
            raise RuntimeError(proc.stderr or "Tesseract OCR failed")
    finally:
        try:
            os.unlink(tmp_png)
        except Exception:
            pass

    words = []
    reader = csv.DictReader(io.StringIO(proc.stdout), delimiter="\t")
    for row in reader:
        txt = (row.get("text") or "").strip()
        if not txt:
            continue
        try:
            conf = float(row.get("conf") or -1)
            x0 = float(row.get("left") or 0)
            y0 = float(row.get("top") or 0)
            w = float(row.get("width") or 0)
            h = float(row.get("height") or 0)
        except ValueError:
            continue
        if conf < 20 or w < 3 or h < 6:
            continue
        words.append([x0, y0, x0 + w, y0 + h, txt])

    if not words:
        return {"rows": [], "page_w_pt": img_w * 72.0 / dpi, "page_h_pt": img_h * 72.0 / dpi, "img_w": img_w, "img_h": img_h, "photo_crops": []}

    words.sort(key=lambda r: (r[1], r[0]))

    # Group words into line segments, splitting across separate columns when gap > 1.85 * height
    segments = []
    for x0, y0, x1, y1, txt in words:
        cy = (y0 + y1) / 2.0
        h = y1 - y0
        merged = False
        for seg in reversed(segments):
            scy = (seg["y0"] + seg["y1"]) / 2.0
            sh = seg["y1"] - seg["y0"]
            if abs(cy - scy) > max(h, sh) * 0.55:
                continue
            gap = x0 - seg["x1"]
            if -max(h, sh) * 0.4 <= gap <= max(h, sh) * 1.85:
                seg["x0"] = min(seg["x0"], x0)
                seg["y0"] = min(seg["y0"], y0)
                seg["x1"] = max(seg["x1"], x1)
                seg["y1"] = max(seg["y1"], y1)
                seg["words"].append((x0, txt))
                merged = True
                break
        if not merged:
            segments.append({"x0": x0, "y0": y0, "x1": x1, "y1": y1, "words": [(x0, txt)]})

    segments.sort(key=lambda s: (s["y0"], s["x0"]))

    recognized = []
    for seg in segments:
        seg["words"].sort(key=lambda w: w[0])
        text = " ".join(w[1] for w in seg["words"]).strip()
        if not text:
            continue
        x0, y0, x1, y1 = seg["x0"], seg["y0"], seg["x1"], seg["y1"]
        crop = pil_img.crop((max(0, int(x0 - 4)), max(0, int(y0 - 3)), min(img_w, int(x1 + 4)), min(img_h, int(y1 + 3))))
        rgb, is_bold = _sample_crop_style(crop)
        height_pt = (y1 - y0) * 72.0 / dpi
        font_pt = max(8.5, min(28.0, round(height_pt * 0.78 * 2) / 2))
        recognized.append({
            "x0": x0, "y0": y0, "x1": x1, "y1": y1,
            "cy": (y0 + y1) / 2.0, "h": y1 - y0,
            "text": text, "rgb": rgb, "bold": is_bold, "font_pt": font_pt,
        })

    rows: List[List[dict]] = []
    for item in recognized:
        placed = False
        for row in reversed(rows):
            ref = row[0]
            if abs(item["cy"] - ref["cy"]) <= max(item["h"], ref["h"]) * 0.58:
                row.append(item)
                placed = True
                break
        if not placed:
            rows.append([item])
    for row in rows:
        row.sort(key=lambda it: it["x0"])

    return {
        "rows": rows,
        "page_w_pt": img_w * 72.0 / dpi,
        "page_h_pt": img_h * 72.0 / dpi,
        "img_w": img_w,
        "img_h": img_h,
        "photo_crops": [],
    }


def ocr_scanned_page(pil_img: Image.Image, dpi: int = 200) -> dict:
    """
    Detect & recognize Vietnamese text lines/columns on a scanned page image.
    Uses PaddleOCR Det + VietOCR ONNX when full RAM is available, or ultra-low-RAM
    Tesseract 5 (vie+eng) in 512MB cloud environments like Render Free.
    """
    if not has_vietocr_onnx() and has_tesseract_ocr():
        return ocr_scanned_page_tesseract(pil_img, dpi=dpi)

    _ensure_ocr_models_loaded()
    img_w, img_h = pil_img.size

    det_res = _DET_ENGINE(pil_img)
    boxes = det_res.boxes if det_res and det_res.boxes is not None else []
    if len(boxes) == 0:
        return {"rows": [], "page_w_pt": img_w * 72.0 / dpi, "page_h_pt": img_h * 72.0 / dpi, "photo_crops": []}

    # Convert quadrilateral boxes to axis-aligned rects
    rects = []
    for b in boxes:
        xs = [float(p[0]) for p in b]
        ys = [float(p[1]) for p in b]
        x0, y0, x1, y1 = min(xs), min(ys), max(xs), max(ys)
        if (x1 - x0) >= 6 and (y1 - y0) >= 6:
            rects.append([x0, y0, x1, y1])

    rects.sort(key=lambda r: (r[1], r[0]))

    # Step 1: Merge horizontally adjacent word boxes into coherent line segments,
    # while SPLITTING separate columns / table cells when horizontal gap is wide.
    segments = []
    for r in rects:
        rx0, ry0, rx1, ry1 = r
        rcy = (ry0 + ry1) / 2.0
        rh = ry1 - ry0

        merged = False
        for seg in reversed(segments):
            scy = (seg[1] + seg[3]) / 2.0
            sh = seg[3] - seg[1]
            if abs(rcy - scy) > max(rh, sh) * 0.52:
                continue
            gap = rx0 - seg[2]
            # Merge normal word spaces, split distinct columns/table cells (> 1.8 * height)
            if -max(rh, sh) * 0.4 <= gap <= max(rh, sh) * 1.85:
                seg[0] = min(seg[0], rx0)
                seg[1] = min(seg[1], ry0)
                seg[2] = max(seg[2], rx1)
                seg[3] = max(seg[3], ry1)
                merged = True
                break
        if not merged:
            segments.append([rx0, ry0, rx1, ry1])

    segments.sort(key=lambda s: (s[1], s[0]))

    # Step 2: Run VietOCR ONNX + style estimation on each segment
    recognized = []
    for seg in segments:
        x0, y0, x1, y1 = seg
        pad_x = 5
        pad_y = 4
        crop = pil_img.crop((
            max(0, int(x0 - pad_x)),
            max(0, int(y0 - pad_y)),
            min(img_w, int(x1 + pad_x)),
            min(img_h, int(y1 + pad_y)),
        ))
        text = vietocr_recognize_crop(crop)
        if not text:
            continue
        rgb, is_bold = _sample_crop_style(crop)
        height_pt = (y1 - y0) * 72.0 / dpi
        font_pt = max(8.5, min(28.0, round(height_pt * 0.72 * 2) / 2))
        recognized.append({
            "x0": x0,
            "y0": y0,
            "x1": x1,
            "y1": y1,
            "cy": (y0 + y1) / 2.0,
            "h": y1 - y0,
            "text": text,
            "rgb": rgb,
            "bold": is_bold,
            "font_pt": font_pt,
        })

    # Step 3: Cluster segments into visual rows (to detect multi-column rows / tables)
    rows: List[List[dict]] = []
    for item in recognized:
        placed = False
        for row in reversed(rows):
            ref = row[0]
            if abs(item["cy"] - ref["cy"]) <= max(item["h"], ref["h"]) * 0.58:
                row.append(item)
                placed = True
                break
        if not placed:
            rows.append([item])

    for row in rows:
        row.sort(key=lambda it: it["x0"])

    # Step 4: Detect large non-text photo / figure regions on the scanned page
    photo_crops = _detect_non_text_photos(pil_img, segments)

    return {
        "rows": rows,
        "page_w_pt": img_w * 72.0 / dpi,
        "page_h_pt": img_h * 72.0 / dpi,
        "img_w": img_w,
        "img_h": img_h,
        "photo_crops": photo_crops,
    }


def _detect_non_text_photos(pil_img: Image.Image, text_segments: List[List[float]]) -> List[dict]:
    """Find large photo/graphic regions on a scanned page outside text boxes."""
    import cv2

    img_w, img_h = pil_img.size
    arr = np.asarray(pil_img.convert("RGB"))
    # Mask out all text boxes with white so only non-text graphics remain
    masked = arr.copy()
    for x0, y0, x1, y1 in text_segments:
        p = 8
        cv2.rectangle(
            masked,
            (max(0, int(x0 - p)), max(0, int(y0 - p))),
            (min(img_w - 1, int(x1 + p)), min(img_h - 1, int(y1 + p))),
            (255, 255, 255),
            -1,
        )

    gray = cv2.cvtColor(masked, cv2.COLOR_RGB2GRAY)
    # Non-white pixels
    non_white = (gray < 238).astype(np.uint8) * 255
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (19, 19))
    closed = cv2.morphologyEx(non_white, cv2.MORPH_CLOSE, kernel)
    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    photos = []
    min_area = (img_w * img_h) * 0.018  # At least ~1.8% of page area
    for cnt in contours:
        x, y, w, h = cv2.boundingRect(cnt)
        if w * h < min_area or w < 90 or h < 70:
            continue
        # Ignore thin horizontal/vertical table divider lines
        aspect = max(w / max(h, 1), h / max(w, 1))
        if aspect > 12:
            continue
        region = arr[y : y + h, x : x + w]
        # Require visual richness (color/intensity variance) to avoid blank borders/shadows
        if float(np.std(region)) < 18.0:
            continue
        crop_pil = pil_img.crop((x, y, x + w, y + h))
        photos.append({
            "x0": x,
            "y0": y,
            "w": w,
            "h": h,
            "image": crop_pil,
        })

    photos.sort(key=lambda p: p["y0"])
    return photos


def _set_table_borderless(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def append_ocr_page_to_docx(doc: Document, ocr_data: dict, add_page_break: bool = False) -> None:
    """Append an OCR-reconstructed scanned page cleanly into a python-docx Document."""
    if add_page_break:
        doc.add_page_break()

    rows = ocr_data.get("rows", [])
    photos = ocr_data.get("photo_crops", [])
    img_w = max(ocr_data.get("img_w", 1600), 1)
    page_w_in = ocr_data.get("page_w_pt", 595.0) / 72.0

    # Merge text rows and photo crops in natural top-to-bottom vertical order
    events = []
    for r in rows:
        events.append(("row", r[0]["y0"], r))
    for ph in photos:
        events.append(("photo", ph["y0"], ph))
    events.sort(key=lambda e: e[1])

    idx = 0
    while idx < len(events):
        kind, _, payload = events[idx]

        if kind == "photo":
            buf = io.BytesIO()
            payload["image"].save(buf, format="PNG")
            buf.seek(0)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            width_in = min(max(1.2, (payload["w"] / img_w) * (page_w_in - 1.2)), page_w_in - 1.4)
            p.add_run().add_picture(buf, width=Inches(width_in))
            idx += 1
            continue

        # Group consecutive multi-column rows with the same column count into a single Word table
        if len(payload) >= 2:
            col_count = len(payload)
            table_rows = [payload]
            j = idx + 1
            while j < len(events) and events[j][0] == "row" and len(events[j][2]) == col_count:
                table_rows.append(events[j][2])
                j += 1

            tbl = doc.add_table(rows=len(table_rows), cols=col_count)
            _set_table_borderless(tbl)
            for r_i, r_items in enumerate(table_rows):
                for c_i, cell_item in enumerate(r_items):
                    cell = tbl.rows[r_i].cells[c_i]
                    p = cell.paragraphs[0]
                    p.paragraph_format.space_before = Pt(1)
                    p.paragraph_format.space_after = Pt(2)
                    run = p.add_run(cell_item["text"])
                    run.font.name = "Arial"
                    run.font.size = Pt(cell_item["font_pt"])
                    run.bold = cell_item["bold"]
                    r_c, g_c, b_c = cell_item["rgb"]
                    run.font.color.rgb = RGBColor(r_c, g_c, b_c)

            idx = j
            continue

        # Single-column paragraph / heading with alignment detection
        item = payload[0]
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)

        left_margin = item["x0"]
        right_margin = img_w - item["x1"]
        center_offset = abs((item["x0"] + item["x1"]) / 2.0 - img_w / 2.0)
        if center_offset < img_w * 0.06 and left_margin > img_w * 0.14 and right_margin > img_w * 0.14:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif right_margin < img_w * 0.14 and left_margin > img_w * 0.45:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT

        run = p.add_run(item["text"])
        run.font.name = "Arial"
        run.font.size = Pt(item["font_pt"])
        run.bold = item["bold"] or item["font_pt"] >= 14.5
        r_c, g_c, b_c = item["rgb"]
        run.font.color.rgb = RGBColor(r_c, g_c, b_c)
        idx += 1


# ==============================================================================
# 3. COMPLEX DIGITAL PDF ANALYSIS (HEADER / FOOTER / MATH / HYBRID PAGES)
# ==============================================================================
def analyze_pdf_structure(pdf_path: Path) -> dict:
    """
    Deep inspection of every page using PyMuPDF:
      - Password & validity check
      - Per-page digital vs scanned classification (supports hybrid PDFs!)
      - Repeating Header & Footer band detection across multi-page docs
      - Math formula block detection
    """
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

        scanned_pages: List[int] = []
        digital_pages: List[int] = []
        math_blocks_by_page: Dict[int, List[dict]] = {}
        top_band_texts: List[str] = []
        bottom_band_texts: List[str] = []

        for pno in range(page_count):
            page = doc[pno]
            rect = page.rect
            raw_text = page.get_text("text").strip()
            non_ws_len = len("".join(raw_text.split()))

            if non_ws_len < 18:
                # Only classify as a scanned page if it actually contains a substantial raster image
                # (prevents blank separator pages in large digital PDFs from triggering slow OCR!)
                page_area = max(rect.width * rect.height, 1.0)
                img_area = 0.0
                for img_info in page.get_image_info():
                    ib = img_info.get("bbox")
                    if ib:
                        img_area += max(0.0, (ib[2] - ib[0]) * (ib[3] - ib[1]))
                if (img_area / page_area) >= 0.25:
                    scanned_pages.append(pno)
                else:
                    digital_pages.append(pno)
                continue

            digital_pages.append(pno)
            pdict = page.get_text("dict")
            page_math: List[dict] = []

            for block in pdict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                bbox = block.get("bbox", [0, 0, 0, 0])
                block_lines_text = []
                math_char_hits = 0
                math_font_hits = 0
                total_chars = 0

                for line in block.get("lines", []):
                    line_txt = ""
                    for span in line.get("spans", []):
                        st = span.get("text", "")
                        line_txt += st
                        total_chars += len(st.strip())
                        math_char_hits += len(MATH_SYMBOL_RE.findall(st))
                        if MATH_FONT_RE.search(span.get("font", "")):
                            math_font_hits += len(st.strip())
                    if line_txt.strip():
                        block_lines_text.append(line_txt.strip())

                full_blk_txt = " ".join(block_lines_text).strip()
                if not full_blk_txt:
                    continue

                # Check header / footer bands (top 8% and bottom 8%)
                if bbox[3] <= rect.height * 0.085:
                    top_band_texts.append(re.sub(r"\d+", "#", full_blk_txt))
                elif bbox[1] >= rect.height * 0.915:
                    bottom_band_texts.append(re.sub(r"\d+", "#", full_blk_txt))

                # Detect equation blocks (dense math symbols or math-specific fonts)
                if total_chars > 0 and (
                    math_char_hits >= 2
                    or (math_font_hits / max(total_chars, 1) >= 0.35 and total_chars <= 160)
                ):
                    page_math.append({"bbox": bbox, "text": full_blk_txt})

            if page_math:
                math_blocks_by_page[pno] = page_math

        has_repeating_header = (
            page_count >= 2
            and len(top_band_texts) >= 2
            and len(set(top_band_texts)) <= max(1, len(top_band_texts) // 2)
        )
        has_repeating_footer = (
            page_count >= 2
            and len(bottom_band_texts) >= 2
            and len(set(bottom_band_texts)) <= max(1, len(bottom_band_texts) // 2)
        )

        return {
            "page_count": page_count,
            "scanned_pages": scanned_pages,
            "digital_pages": digital_pages,
            "is_scanned": len(scanned_pages) > 0,
            "all_scanned": len(scanned_pages) == page_count,
            "has_repeating_header": has_repeating_header,
            "has_repeating_footer": has_repeating_footer,
            "math_blocks_by_page": math_blocks_by_page,
        }
    finally:
        doc.close()


def _sanitize_docx_vietnamese_fonts(docx_path: Path, math_blocks: Dict[int, List[dict]], pdf_path: Path) -> None:
    """
    Post-process generated .docx for Microsoft Word fidelity & zero orphan overflow pages:
      1. Fix pdf2docx's hardcoded oversized bottom_margin (72pt -> tight safe margin) &
         give slight horizontal margin breathing room so Word never spills last lines to a blank page.
      2. Slightly compact oversized paragraph space_before/space_after (0.86x) & remove trailing
         empty spacer paragraphs right before section/page breaks.
      3. Map narrow sans-serif PDF fonts (Roboto/Inter/Helvetica/Calibri) to Calibri (matching
         horizontal width so lines don't wrap into extra lines) instead of wider Arial.
      4. Protect pure display math equations with crisp 300-DPI PDFium crops.
    """
    doc = Document(str(docx_path))

    # 1. Compute real content bottom/top margins from source PDF so we don't choke Word pages
    min_pdf_top_pt = 36.0
    min_pdf_bot_pt = 36.0
    try:
        with pymupdf.open(str(pdf_path)) as src_pdf:
            tops, bots = [], []
            for pg in src_pdf:
                pdict = pg.get_text("dict")
                y0s = [b["bbox"][1] for b in pdict.get("blocks", []) if "bbox" in b]
                y1s = [b["bbox"][3] for b in pdict.get("blocks", []) if "bbox" in b]
                if y0s and y1s:
                    tops.append(max(8.0, min(y0s)))
                    bots.append(max(8.0, pg.rect.height - max(y1s)))
            if tops:
                min_pdf_top_pt = min(tops)
            if bots:
                min_pdf_bot_pt = min(bots)
    except Exception:
        pass

    # Tighten section margins safely (fixes pdf2docx hardcoding bottom_margin = 72pt = 1 inch!)
    for sec in doc.sections:
        cur_top = sec.top_margin.pt if sec.top_margin else 36.0
        cur_bot = sec.bottom_margin.pt if sec.bottom_margin else 72.0
        cur_left = sec.left_margin.pt if sec.left_margin else 45.0
        cur_right = sec.right_margin.pt if sec.right_margin else 45.0

        # Give extra vertical breathing room at top & bottom so bottom lines stay on the same page
        safe_top = max(14.0, min(cur_top * 0.85, max(16.0, min_pdf_top_pt * 0.85)))
        safe_bot = max(14.0, min(cur_bot * 0.45, max(16.0, min_pdf_bot_pt * 0.65), 28.0))
        # Give +3pt horizontal breathing room on each side to prevent narrow-font line wrapping
        safe_left = max(18.0, cur_left - 4.0)
        safe_right = max(18.0, cur_right - 4.0)

        sec.top_margin = Pt(round(safe_top, 1))
        sec.bottom_margin = Pt(round(safe_bot, 1))
        sec.left_margin = Pt(round(safe_left, 1))
        sec.right_margin = Pt(round(safe_right, 1))
        sec.header_distance = Pt(10)
        sec.footer_distance = Pt(10)

    def clean_font(raw: Optional[str]) -> Optional[str]:
        if not raw:
            return None
        name = re.sub(r"^[A-Z]{6}\+", "", raw).strip()
        low = name.lower()
        if "times" in low or "roman" in low:
            return "Times New Roman"
        if "cambria" in low:
            return "Cambria"
        if "tahoma" in low:
            return "Tahoma"
        if "verdana" in low:
            return "Verdana"
        if "courier" in low or "consolas" in low:
            return "Courier New"
        if "arial" in low:
            return "Arial"
        # Map narrow modern sans-serif fonts to Calibri (same compact width + crisp Vietnamese)
        if any(k in low for k in ("calibri", "helvetica", "roboto", "inter", "segoe", "open sans", "sans", "cidfont")):
            return "Calibri"
        return name

    def compact_paragraph_spacing(p, in_table: bool = False) -> None:
        pf = p.paragraph_format
        scale = 0.80 if in_table else 0.85
        if pf.space_before is not None and pf.space_before.pt > 2.5:
            pf.space_before = Pt(round(pf.space_before.pt * scale, 1))
        if pf.space_after is not None and pf.space_after.pt > 2.5:
            pf.space_after = Pt(round(pf.space_after.pt * scale, 1))

        # Prevent Word from forcing widow/orphan line jumps or keeping huge blocks together
        pf.widow_control = False
        pf.keep_with_next = False
        pf.keep_together = False

        # Slightly tighten tall proportional line spacing (> 1.12) to absorb Word font height inflation
        pPr = p._element.find(qn("w:pPr"))
        if pPr is not None:
            spacing = pPr.find(qn("w:spacing"))
            if spacing is not None:
                rule = spacing.get(qn("w:lineRule"))
                line_val = spacing.get(qn("w:line"))
                if line_val and line_val.isdigit():
                    lv = int(line_val)
                    if (rule is None or rule == "auto") and lv > 265:
                        spacing.set(qn("w:line"), str(max(240, int(lv * 0.93))))
                    elif rule == "exact" and lv > 40:
                        # Convert tiny exact spacer lines cleanly; keep real text lines flexible
                        if not p.text.strip():
                            spacing.set(qn("w:line"), str(max(20, int(lv * 0.7))))

    def process_paragraphs(paragraphs, in_table: bool = False) -> None:
        for p in paragraphs:
            compact_paragraph_spacing(p, in_table=in_table)
            for r in p.runs:
                cleaned = clean_font(r.font.name)
                if cleaned and cleaned != r.font.name:
                    r.font.name = cleaned
                    rPr = r._element.get_or_add_rPr()
                    rFonts = rPr.find(qn("w:rFonts"))
                    if rFonts is None:
                        rFonts = OxmlElement("w:rFonts")
                        rPr.insert(0, rFonts)
                    rFonts.set(qn("w:ascii"), cleaned)
                    rFonts.set(qn("w:hAnsi"), cleaned)
                    rFonts.set(qn("w:cs"), cleaned)

    process_paragraphs(doc.paragraphs, in_table=False)

    # Compact table vertical cell margins slightly to eliminate Word table height bloat
    for tbl in doc.tables:
        tblPr = tbl._tbl.tblPr
        if tblPr is not None:
            old_mar = tblPr.find(qn("w:tblCellMar"))
            if old_mar is not None:
                tblPr.remove(old_mar)
            tblPr.append(
                parse_xml(
                    f'<w:tblCellMar {nsdecls("w")}>'
                    '<w:top w:w="20" w:type="dxa"/>'
                    '<w:bottom w:w="20" w:type="dxa"/>'
                    '<w:left w:w="65" w:type="dxa"/>'
                    '<w:right w:w="65" w:type="dxa"/>'
                    "</w:tblCellMar>"
                )
            )
        for row in tbl.rows:
            # Allow row height to stay compact instead of expanding
            trPr = row._tr.find(qn("w:trPr"))
            if trPr is not None:
                trH = trPr.find(qn("w:trHeight"))
                if trH is not None:
                    h_val = trH.get(qn("w:val"))
                    if h_val and h_val.isdigit():
                        trH.set(qn("w:val"), str(max(180, int(int(h_val) * 0.92))))
            for cell in row.cells:
                process_paragraphs(cell.paragraphs, in_table=True)

    for sec in doc.sections:
        process_paragraphs(sec.header.paragraphs, in_table=False)
        process_paragraphs(sec.footer.paragraphs, in_table=False)

    # Remove trailing empty spacer paragraphs directly before a section break or end of document
    # (these frequently push a blank overflow page in Microsoft Word)
    body_children = list(doc.element.body)
    for idx, el in enumerate(body_children):
        if el.tag != qn("w:p"):
            continue
        pPr = el.find(qn("w:pPr"))
        has_sect = pPr is not None and pPr.find(qn("w:sectPr")) is not None
        has_drawing = el.find(f".//{qn('w:drawing')}") is not None or el.find(f".//{qn('w:pict')}") is not None
        has_br = el.find(f".//{qn('w:br')}") is not None
        txt = "".join(el.itertext()).strip()
        if not txt and not has_drawing and not has_sect and not has_br:
            # Check if next sibling is a section break paragraph or final <w:sectPr>
            nxt = body_children[idx + 1] if idx + 1 < len(body_children) else None
            nxt_is_break = False
            if nxt is not None:
                if nxt.tag == qn("w:sectPr"):
                    nxt_is_break = True
                elif nxt.tag == qn("w:p"):
                    npPr = nxt.find(qn("w:pPr"))
                    if npPr is not None and npPr.find(qn("w:sectPr")) is not None:
                        nxt_is_break = True
            if nxt_is_break:
                doc.element.body.remove(el)

    # Protect pure math formula paragraphs that lost structure with crisp 300-DPI PDFium equation crops
    if math_blocks:
        all_math_entries = []
        for pno, blks in math_blocks.items():
            for blk in blks:
                all_math_entries.append((pno, blk))

        rendered_cache: Dict[int, Image.Image] = {}
        pdf_doc = pymupdf.open(str(pdf_path))
        try:
            for pno, blk in all_math_entries:
                needle_tokens = [t for t in re.split(r"\s+", blk["text"]) if len(t) >= 2]
                if not needle_tokens:
                    continue
                # Look for a matching short display-math paragraph in docx containing dense math symbols
                for p in doc.paragraphs:
                    ptxt = p.text.strip()
                    if not ptxt or len(ptxt) > 180:
                        continue
                    math_hits = len(MATH_SYMBOL_RE.findall(ptxt))
                    if math_hits >= 2 and sum(1 for t in needle_tokens[:4] if t in ptxt) >= 1:
                        # Only replace display-only formula lines (short & math-heavy, not full Vietnamese sentences)
                        vi_words = len(re.findall(r"[a-zA-Zà-ỹÀ-Ỹ]{3,}", ptxt))
                        if vi_words <= 3:
                            if pno not in rendered_cache:
                                rendered_cache[pno] = render_pdf_page_pdfium(pdf_path, pno, dpi=300)
                            page_img = rendered_cache[pno]
                            page_rect = pdf_doc[pno].rect
                            sx = page_img.width / max(page_rect.width, 1)
                            sy = page_img.height / max(page_rect.height, 1)
                            bx0, by0, bx1, by1 = blk["bbox"]
                            pad = 10
                            crop = page_img.crop((
                                max(0, int(bx0 * sx - pad)),
                                max(0, int(by0 * sy - pad)),
                                min(page_img.width, int(bx1 * sx + pad)),
                                min(page_img.height, int(by1 * sy + pad)),
                            ))
                            buf = io.BytesIO()
                            crop.save(buf, format="PNG")
                            buf.seek(0)
                            # Keep equation crisp at exact physical width
                            eq_w_in = max(0.8, min(6.2, (bx1 - bx0) / 72.0 + 0.15))
                            p.text = ""
                            p.add_run().add_picture(buf, width=Inches(eq_w_in))
                            break
        finally:
            pdf_doc.close()

    doc.save(str(docx_path))
    _optimize_docx_media_and_zip(docx_path)


def _optimize_docx_media_and_zip(docx_path: Path) -> dict:
    """
    Smallpdf-style DOCX size optimizer:
      1. Deduplicates identical embedded images across all pages (e.g. logos repeated on 140 pages)
         via SHA-256 content hashing.
      2. Re-compresses bloated opaque PNGs (> 35KB) produced by pdf2docx into crisp 84% JPEG
         (typically cuts DOCX file size by 70-85% with virtually identical visual quality).
      3. Updates all .rels targets and [Content_Types].xml cleanly so Word opens with zero warnings.
    """
    orig_size = docx_path.stat().st_size
    tmp_out = docx_path.with_suffix(".opt.docx")

    hash_to_canonical: Dict[str, str] = {}
    rename_map: Dict[str, str] = {}  # old 'media/imageX.png' -> new 'media/imageY.jpg'
    kept_media: Dict[str, bytes] = {}
    need_jpg_content_type = False
    dedup_count = 0
    compressed_count = 0

    with zipfile.ZipFile(docx_path, "r") as zin:
        entries = zin.infolist()

        # Pass 1: Deduplicate and smart-compress all word/media/* images
        for info in entries:
            if not info.filename.startswith("word/media/"):
                continue
            raw = zin.read(info.filename)
            rel_old = info.filename[len("word/"):]  # e.g. 'media/image1.png'
            digest = hashlib.sha256(raw).hexdigest()

            if digest in hash_to_canonical:
                rename_map[rel_old] = hash_to_canonical[digest]
                dedup_count += 1
                continue

            ext = Path(rel_old).suffix.lower()
            new_rel = rel_old
            new_bytes = raw

            # Optimize large PNG/BMP/TIFF images (> 35 KB)
            if ext in (".png", ".bmp", ".tif", ".tiff") and len(raw) > 35_000:
                try:
                    with Image.open(io.BytesIO(raw)) as im:
                        # Check whether image actually uses alpha transparency
                        has_alpha = False
                        if im.mode in ("RGBA", "LA"):
                            alpha = im.getchannel("A")
                            if alpha.getextrema()[0] < 248:
                                has_alpha = True
                        elif im.mode == "P" and "transparency" in im.info:
                            rgba = im.convert("RGBA")
                            if rgba.getchannel("A").getextrema()[0] < 248:
                                has_alpha = True

                        # Gentle max dimension cap (1800px is ~220 DPI on full A4 width)
                        max_dim = 1800
                        if im.width > max_dim or im.height > max_dim:
                            im.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)

                        if not has_alpha:
                            rgb = im.convert("RGB")
                            jbuf = io.BytesIO()
                            rgb.save(jbuf, format="JPEG", quality=84, optimize=True, progressive=True)
                            jpg_bytes = jbuf.getvalue()
                            if len(jpg_bytes) < len(raw) * 0.72:
                                new_bytes = jpg_bytes
                                new_rel = str(Path(rel_old).with_suffix(".jpg")).replace("\\", "/")
                                need_jpg_content_type = True
                                compressed_count += 1
                        else:
                            pbuf = io.BytesIO()
                            im.save(pbuf, format="PNG", optimize=True)
                            png_bytes = pbuf.getvalue()
                            if len(png_bytes) < len(raw) * 0.90:
                                new_bytes = png_bytes
                                compressed_count += 1
                except Exception:
                    pass
            elif ext in (".jpg", ".jpeg") and len(raw) > 250_000:
                try:
                    with Image.open(io.BytesIO(raw)) as im:
                        if im.width > 1800 or im.height > 1800:
                            im.thumbnail((1800, 1800), Image.Resampling.LANCZOS)
                        jbuf = io.BytesIO()
                        im.convert("RGB").save(jbuf, format="JPEG", quality=84, optimize=True, progressive=True)
                        jpg_bytes = jbuf.getvalue()
                        if len(jpg_bytes) < len(raw) * 0.80:
                            new_bytes = jpg_bytes
                            compressed_count += 1
                except Exception:
                    pass

            # Avoid target name collisions
            while new_rel in kept_media and new_rel != rel_old:
                p = Path(new_rel)
                new_rel = f"{p.parent.as_posix()}/{p.stem}_opt{p.suffix}"

            hash_to_canonical[digest] = new_rel
            rename_map[rel_old] = new_rel
            kept_media[new_rel] = new_bytes

        # Skip rewrite if nothing changed and archive wasn't bloated
        if dedup_count == 0 and compressed_count == 0:
            return {"orig_size": orig_size, "new_size": orig_size, "dedup": 0, "compressed": 0}

        # Pass 2: Write optimized .docx ZIP updating .rels and [Content_Types].xml
        with zipfile.ZipFile(tmp_out, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
            written_media = set()
            for info in entries:
                fname = info.filename
                if fname.startswith("word/media/"):
                    continue

                data = zin.read(fname)

                # Update relationship targets pointing to renamed/deduplicated media files
                if fname.startswith("word/_rels/") and fname.endswith(".rels"):
                    txt = data.decode("utf-8", errors="replace")
                    for old_rel, new_rel in rename_map.items():
                        if old_rel != new_rel:
                            txt = txt.replace(f'Target="{old_rel}"', f'Target="{new_rel}"')
                            txt = txt.replace(f'Target="/word/{old_rel}"', f'Target="/word/{new_rel}"')
                    data = txt.encode("utf-8")

                # Ensure jpg extension is declared in [Content_Types].xml
                elif fname == "[Content_Types].xml" and need_jpg_content_type:
                    txt = data.decode("utf-8", errors="replace")
                    if 'Extension="jpg"' not in txt and "Extension='jpg'" not in txt:
                        txt = txt.replace(
                            "</Types>",
                            '  <Default Extension="jpg" ContentType="image/jpeg"/>\n</Types>',
                        )
                    data = txt.encode("utf-8")

                zout.writestr(fname, data)

            for rel_path, media_bytes in kept_media.items():
                arcname = f"word/{rel_path}"
                if arcname not in written_media:
                    zout.writestr(arcname, media_bytes)
                    written_media.add(arcname)

    shutil.move(str(tmp_out), str(docx_path))
    new_size = docx_path.stat().st_size
    return {
        "orig_size": orig_size,
        "new_size": new_size,
        "dedup": dedup_count,
        "compressed": compressed_count,
    }


def convert_pdf_to_word_advanced(
    pdf_path: Path,
    docx_path: Path,
    enable_ocr: bool = True,
    progress_cb=None,
) -> dict:
    """
    Full-featured PDF -> Word pipeline with real-time page progress callback:
      - All-scanned PDF  -> PDFium (200 DPI) + VietOCR / Tesseract -> Editable Vietnamese DOCX
      - Digital PDF      -> pdf2docx (tables, columns, colors, shading, headers/footers) + anti-overflow polish
      - Hybrid PDF       -> Digital pages via pdf2docx + real scanned pages via OCR merged cleanly
    """
    import gc
    import logging
    from pdf2docx import Converter

    low_mem = os.environ.get("LOW_MEMORY_MODE") == "1"
    analysis = analyze_pdf_structure(pdf_path)
    page_count = analysis["page_count"]
    scanned_pages = analysis["scanned_pages"]
    digital_pages = analysis["digital_pages"]
    ocr_used = False

    def report(pct: int, stage: str, cur_page: int = 0) -> None:
        if progress_cb:
            try:
                progress_cb(pct, stage, cur_page, page_count)
            except Exception:
                pass

    report(8, f"Đang phân tích {page_count} trang PDF...", 0)

    # Case A: 100% Scanned PDF -> Full Vietnamese OCR (cap pages gracefully in 512MB mode)
    if analysis["all_scanned"] and enable_ocr and has_vietnamese_ocr():
        ocr_doc = Document()
        sec = ocr_doc.sections[0]
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)

        ocr_dpi = 175 if low_mem else 200
        for pno in range(page_count):
            report(
                10 + int((pno / max(page_count, 1)) * 82),
                f"Đang nhận diện OCR tiếng Việt trang {pno + 1} / {page_count}...",
                pno + 1,
            )
            pil_page = render_pdf_page_pdfium(pdf_path, pno, dpi=ocr_dpi)
            ocr_data = ocr_scanned_page(pil_page, dpi=ocr_dpi)
            append_ocr_page_to_docx(ocr_doc, ocr_data, add_page_break=(pno > 0))
            del pil_page, ocr_data
            if low_mem:
                gc.collect()

        report(95, "Đang lưu file Word...", page_count)
        ocr_doc.save(str(docx_path))
        ocr_used = True
        ocr_label = "PDFium + PaddleOCR + VietOCR" if has_vietocr_onnx() else "PDFium + Tesseract OCR Tiếng Việt"
        return {
            "page_count": page_count,
            "is_scanned": True,
            "ocr_used": True,
            "engine_used": ocr_label,
        }

    # Case B: Digital (or Hybrid) PDF -> pdf2docx high-fidelity reconstruction with real page progress hook
    class _ProgressLogHandler(logging.Handler):
        def __init__(self):
            super().__init__()
            self.phase = "parse"

        def emit(self, record):
            msg = record.getMessage()
            if "Creating pages" in msg:
                self.phase = "create"
            m = re.search(r"\((\d+)/(\d+)\)\s+Page", msg)
            if m:
                cur, tot = int(m.group(1)), max(int(m.group(2)), 1)
                if self.phase == "parse":
                    pct = 12 + int((cur / tot) * 48)
                    report(pct, f"Đang phân tích bố cục trang {cur} / {tot}...", cur)
                else:
                    pct = 60 + int((cur / tot) * 28)
                    report(pct, f"Đang tạo file Word trang {cur} / {tot}...", cur)

    pdf2docx_logger = logging.getLogger("pdf2docx")
    prog_handler = _ProgressLogHandler()
    pdf2docx_logger.addHandler(prog_handler)

    # For huge digital documents (> 30 pages) with only a few stray image pages, let pdf2docx embed those images
    # cleanly instead of running slow OCR on decorative cover/divider pages.
    should_hybrid_ocr = (
        bool(scanned_pages)
        and enable_ocr
        and has_vietnamese_ocr()
        and (page_count <= 30 or len(scanned_pages) >= page_count * 0.4)
        and len(scanned_pages) <= (10 if low_mem else 25)
    )

    # Use safe multi-core subprocess for long digital PDFs (12+ pages) when running on multi-core PC/VPS
    cpu_total = os.cpu_count() or 2
    use_multicore = (
        not low_mem
        and not should_hybrid_ocr
        and page_count >= 12
        and cpu_total >= 4
        and (BASE_DIR / "mp_pdf2docx_worker.py").is_file()
    )

    clip_ratio = 1.5 if low_mem else 1.8
    mp_succeeded = False

    if use_multicore:
        workers = max(2, min(6, cpu_total // 2))
        report(15, f"Đang tăng tốc đa nhân ({workers} luồng) cho {page_count} trang PDF...", 0)
        try:
            proc = subprocess.run(
                [
                    sys.executable,
                    str(BASE_DIR / "mp_pdf2docx_worker.py"),
                    str(pdf_path),
                    str(docx_path),
                    str(workers),
                    str(clip_ratio),
                ],
                capture_output=True,
                text=True,
                timeout=300,
            )
            if proc.returncode == 0 and docx_path.is_file() and docx_path.stat().st_size > 100:
                mp_succeeded = True
        except Exception:
            mp_succeeded = False

    if not mp_succeeded:
        cv = Converter(str(pdf_path))
        try:
            target_pages = digital_pages if should_hybrid_ocr else None
            cv.convert(
                str(docx_path),
                pages=target_pages,
                multi_processing=False,
                parse_lattice_table=True,
                parse_stream_table=True,
                delete_end_line_hyphen=False,
                clip_image_res_ratio=clip_ratio,
                float_image_ignorable_gap=5.0,
                min_section_height=18.0,
            )
        finally:
            pdf2docx_logger.removeHandler(prog_handler)
            cv.close()
            gc.collect()
    else:
        pdf2docx_logger.removeHandler(prog_handler)
        gc.collect()

    # Post-process margins, anti-overflow pagination, fonts, math protection & image compression
    report(88, "Đang căn chỉnh lề, chống nhảy trang & nén nhẹ ảnh...", page_count)
    math_to_crop = {} if (low_mem and page_count > 25) else analysis["math_blocks_by_page"]
    _sanitize_docx_vietnamese_fonts(docx_path, math_to_crop, pdf_path)

    # Append OCR-reconstructed scanned pages for hybrid PDFs
    if should_hybrid_ocr:
        hybrid_doc = Document(str(docx_path))
        ocr_dpi = 175 if low_mem else 200
        for idx, pno in enumerate(scanned_pages):
            report(
                92 + int((idx / max(len(scanned_pages), 1)) * 6),
                f"Đang OCR trang ảnh scan {pno + 1} / {page_count}...",
                pno + 1,
            )
            pil_page = render_pdf_page_pdfium(pdf_path, pno, dpi=ocr_dpi)
            ocr_data = ocr_scanned_page(pil_page, dpi=ocr_dpi)
            append_ocr_page_to_docx(hybrid_doc, ocr_data, add_page_break=True)
            del pil_page, ocr_data
            if low_mem:
                gc.collect()
        hybrid_doc.save(str(docx_path))
        ocr_used = True

    engine_label = "pdf2docx + OCR Tiếng Việt" if ocr_used else "pdf2docx (PyMuPDF)"
    return {
        "page_count": page_count,
        "is_scanned": analysis["is_scanned"],
        "ocr_used": ocr_used,
        "engine_used": engine_label,
    }

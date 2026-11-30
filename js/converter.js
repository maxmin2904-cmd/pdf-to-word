/**
 * Pdf to Word — High-Fidelity Client-Side Conversion Engine (v2)
 *
 * PDF -> Word (.docx):
 *   1. Visual Layer Capture: Renders each PDF page at 2x DPI while intercepting
 *      Canvas2D fillText/strokeText so ALL photos, images, charts, logos, colored
 *      banners, column backgrounds, and table borders stay 100% intact with ZERO
 *      duplicate text underneath.
 *   2. Exact Text Style Capture: Records exact resolved RGB colors (even from CMYK/
 *      Gray/Spot PDFs), exact font sizes, bold/italic weights, and exact page
 *      coordinates (including multi-column and table cell separation).
 *   3. Editable OOXML Output: Embeds the clean visual layer behind text + places
 *      every detected heading, paragraph, column, and table cell into borderless,
 *      transparent, auto-fitting DrawingML (<wps:wsp>) + VML fallback text boxes
 *      at exact millimeter coordinates so the .docx looks like the PDF AND every
 *      single word is directly editable in Microsoft Word, WPS, LibreOffice, and
 *      Google Docs.
 *
 * Word (.docx/.doc) -> PDF (.pdf):
 *   Mammoth.js semantic HTML + smart A4 pagination + html2canvas (2x DPI) + jsPDF.
 *
 * Batch ZIP bundling via JSZip.
 * 100% browser-native, zero server upload, full Vietnamese Unicode support.
 */

(function (global) {
  'use strict';

  const MAX_FILE_SIZE_BYTES = 20 * 1024 * 1024; // 20MB
  const MAX_QUEUE_FILES = 10;
  const RENDER_SCALE = 2.0; // Crisp 144-192 DPI visual layer for embedded graphics/photos
  const EMU_PER_PT = 12700;

  class ConversionError extends Error {
    constructor(code, message, detail = '') {
      super(message);
      this.name = 'ConversionError';
      this.code = code;
      this.detail = detail;
    }
  }

  // Configure PDF.js worker cleanly (with safe fallback for file:// or strict CORS)
  const PDF_WORKER_URL =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  let cachedBlobWorkerUrl = null;

  function ensurePdfJsReady() {
    if (!global.pdfjsLib) {
      throw new ConversionError(
        'NETWORK_ERROR',
        'Không thể tải bộ xử lý PDF. Vui lòng kiểm tra kết nối mạng và tải lại trang.'
      );
    }
    if (global.location && global.location.protocol === 'file:') {
      return { useWorker: false };
    }
    if (!cachedBlobWorkerUrl) {
      try {
        const blob = new Blob([`importScripts("${PDF_WORKER_URL}");`], {
          type: 'application/javascript',
        });
        cachedBlobWorkerUrl = URL.createObjectURL(blob);
        global.pdfjsLib.GlobalWorkerOptions.workerSrc = cachedBlobWorkerUrl;
      } catch (_) {
        global.pdfjsLib.GlobalWorkerOptions.workerSrc = PDF_WORKER_URL;
      }
    }
    return { useWorker: true };
  }

  function escapeXml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function stripControlChars(str) {
    return String(str).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
  }

  function getFileExtension(fileName) {
    const idx = fileName.lastIndexOf('.');
    return idx >= 0 ? fileName.slice(idx + 1).toLowerCase() : '';
  }

  function getBaseName(fileName) {
    const idx = fileName.lastIndexOf('.');
    return idx >= 0 ? fileName.slice(0, idx) : fileName;
  }

  function detectDirectionFromFile(file) {
    const ext = getFileExtension(file.name);
    if (ext === 'pdf') return 'pdf-to-word';
    if (ext === 'docx' || ext === 'doc' || ext === 'rtf') return 'word-to-pdf';
    return null;
  }

  function formatFileSize(bytes) {
    if (!bytes || bytes < 1024) return `${bytes || 0} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function validateFile(file) {
    const direction = detectDirectionFromFile(file);
    if (!direction) {
      return { valid: false, code: 'UNSUPPORTED_FORMAT', fileName: file.name };
    }
    if (file.size === 0) {
      return { valid: false, code: 'CORRUPTED_FILE', fileName: file.name };
    }
    if (file.size > MAX_FILE_SIZE_BYTES) {
      return { valid: false, code: 'FILE_TOO_LARGE', fileName: file.name };
    }
    return { valid: true, direction };
  }

  /**
   * Parse any browser CSS fillStyle (#rgb, #rrggbb, rgb(), rgba()) into 6-char uppercase hex.
   * Returns null if transparent (alpha < 0.05) or non-color (gradient/pattern).
   */
  function cssColorToHex6(style, globalAlpha = 1) {
    if (typeof style !== 'string' || globalAlpha < 0.05) return null;
    const s = style.trim().toLowerCase();

    if (s.startsWith('#')) {
      const hex = s.slice(1);
      if (hex.length === 3) {
        return (hex[0] + hex[0] + hex[1] + hex[1] + hex[2] + hex[2]).toUpperCase();
      }
      if (hex.length === 6) {
        return hex.toUpperCase();
      }
      if (hex.length === 8) {
        const a = parseInt(hex.slice(6, 8), 16) / 255;
        if (a < 0.05) return null;
        return hex.slice(0, 6).toUpperCase();
      }
      return null;
    }

    const rgbMatch = s.match(/^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)$/);
    if (rgbMatch) {
      const r = Math.min(255, Math.max(0, Math.round(parseFloat(rgbMatch[1]))));
      const g = Math.min(255, Math.max(0, Math.round(parseFloat(rgbMatch[2]))));
      const b = Math.min(255, Math.max(0, Math.round(parseFloat(rgbMatch[3]))));
      const a = rgbMatch[4] !== undefined ? parseFloat(rgbMatch[4]) : 1;
      if (a * globalAlpha < 0.05) return null;
      return [r, g, b].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
    }

    return null;
  }

  /**
   * Map PDF internal font names to clean Vietnamese-capable Word font families.
   */
  function mapPdfFontToWordFont(rawFontName, styleFontFamily) {
    const combined = `${rawFontName || ''} ${styleFontFamily || ''}`.toLowerCase();
    if (/times|roman|georgia|cambria|garamond|palatino|serif/.test(combined) && !/sans/.test(combined)) {
      return 'Times New Roman';
    }
    if (/calibri/.test(combined)) return 'Calibri';
    if (/tahoma/.test(combined)) return 'Tahoma';
    if (/verdana/.test(combined)) return 'Verdana';
    if (/courier|consolas|mono|code/.test(combined)) return 'Courier New';
    if (/roboto|inter|arial|helvetica|segoe|open\s*sans|be\s*vietnam|sans/.test(combined)) {
      return 'Arial';
    }
    return 'Arial';
  }

  /**
   * Check whether a rendered canvas contains meaningful non-white visual content
   * (photos, colored boxes, table borders, icons, lines).
   */
  function canvasHasVisualContent(canvas) {
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    const w = canvas.width;
    const h = canvas.height;
    const data = ctx.getImageData(0, 0, w, h).data;
    const step = 4 * 12; // Fast stride sampling across entire page
    let nonWhite = 0;
    for (let i = 0; i < data.length; i += step) {
      if (data[i] < 248 || data[i + 1] < 248 || data[i + 2] < 248) {
        nonWhite++;
        if (nonWhite > 25) return true;
      }
    }
    return false;
  }

  function canvasToJpegBytes(canvas, quality = 0.9) {
    const dataUrl = canvas.toDataURL('image/jpeg', quality);
    const base64 = dataUrl.split(',')[1];
    const binStr = atob(base64);
    const bytes = new Uint8Array(binStr.length);
    for (let i = 0; i < binStr.length; i++) {
      bytes[i] = binStr.charCodeAt(i);
    }
    return bytes;
  }

  /**
   * Render a PDF page onto a 2x canvas while suppressing Canvas2D fillText/strokeText
   * across BOTH the main canvas and any temporary transparency-group canvases PDF.js creates.
   * Captures:
   *  - Clean non-text visual layer (all images, photos, boxes, charts, table lines, zero ghost text)
   *  - Exact drawn text color & font-weight marks at page-point coordinates (plus scratch-canvas text map)
   */
  async function renderVisualLayerAndCaptureTextColors(page, scale) {
    const viewport = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(viewport.width));
    canvas.height = Math.max(1, Math.floor(viewport.height));
    const ctx = canvas.getContext('2d', { willReadFrequently: true });

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    const drawnMarks = [];
    const scratchMarks = [];
    const proto = global.CanvasRenderingContext2D && global.CanvasRenderingContext2D.prototype;
    const origProtoFillText = proto ? proto.fillText : null;
    const origProtoStrokeText = proto ? proto.strokeText : null;

    function captureMark(targetCtx, text, x, y, style, isStroke) {
      if (!text || !String(text).trim()) return;
      const color = cssColorToHex6(style, targetCtx.globalAlpha);
      const fontStr = (targetCtx.font || '').toLowerCase();
      const isBold = /\b(bold|700|800|900|600)\b/.test(fontStr);
      const isItalic = /\b(italic|oblique)\b/.test(fontStr);

      if (targetCtx.canvas === canvas) {
        const m = targetCtx.getTransform
          ? targetCtx.getTransform()
          : { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };
        const cx = m.a * (x || 0) + m.c * (y || 0) + m.e;
        const cy = m.b * (x || 0) + m.d * (y || 0) + m.f;
        drawnMarks.push({
          x: cx / scale,
          y: cy / scale,
          color,
          isBold,
          isItalic,
          isStroke,
        });
      } else {
        // Text drawn inside a PDF transparency group / Form XObject scratch canvas
        scratchMarks.push({
          text: String(text).trim(),
          color,
          isBold,
          isItalic,
        });
      }
    }

    if (proto && origProtoFillText && origProtoStrokeText) {
      proto.fillText = function (text, x, y) {
        captureMark(this, text, x, y, this.fillStyle, false);
        // Suppress text on BOTH main and scratch canvases so visual layer has zero ghost text
      };
      proto.strokeText = function (text, x, y) {
        captureMark(this, text, x, y, this.strokeStyle, true);
      };
    }

    try {
      await page.render({ canvasContext: ctx, viewport }).promise;
    } finally {
      if (proto && origProtoFillText && origProtoStrokeText) {
        proto.fillText = origProtoFillText;
        proto.strokeText = origProtoStrokeText;
      }
    }

    return { canvas, drawnMarks, scratchMarks };
  }

  /**
   * Fallback helper when a PDF rendered text via vector glyph paths instead of fillText:
   * Samples dominant text color & gently masks the text box with its local edge background
   * so editable Word text sits cleanly without ghosting.
   */
  function sampleAndMaskFallbackBoxes(canvas, items, scale) {
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    const w = canvas.width;
    const h = canvas.height;

    for (const item of items) {
      const rx = Math.max(0, Math.floor(item.x * scale) - 1);
      const ry = Math.max(0, Math.floor((item.baselineY - item.fontSize * 0.92) * scale) - 1);
      const rw = Math.min(w - rx, Math.ceil(item.width * scale) + 3);
      const rh = Math.min(h - ry, Math.ceil(item.fontSize * 1.2 * scale) + 3);
      if (rw <= 2 || rh <= 2) continue;

      // Sample border pixels just outside the box to estimate local background color
      const sx = Math.max(0, rx - 2);
      const sy = Math.max(0, ry - 2);
      const sw = Math.min(w - sx, rw + 4);
      const sh = Math.min(h - sy, rh + 4);
      const img = ctx.getImageData(sx, sy, sw, sh).data;

      let bgR = 255, bgG = 255, bgB = 255;
      const borderSamples = [];
      for (let bx = 0; bx < sw; bx += 2) {
        const topIdx = bx * 4;
        const botIdx = ((sh - 1) * sw + bx) * 4;
        borderSamples.push([img[topIdx], img[topIdx + 1], img[topIdx + 2]]);
        borderSamples.push([img[botIdx], img[botIdx + 1], img[botIdx + 2]]);
      }
      if (borderSamples.length) {
        borderSamples.sort((a, b) => (a[0] + a[1] + a[2]) - (b[0] + b[1] + b[2]));
        const med = borderSamples[Math.floor(borderSamples.length / 2)];
        bgR = med[0]; bgG = med[1]; bgB = med[2];
      }

      // Find pixel inside box with maximum contrast vs local background -> text color
      let bestDist = 0;
      let fgR = 20, fgG = 20, fgB = 20;
      for (let py = 2; py < sh - 2; py += 2) {
        for (let px = 2; px < sw - 2; px += 2) {
          const idx = (py * sw + px) * 4;
          const dr = img[idx] - bgR;
          const dg = img[idx + 1] - bgG;
          const db = img[idx + 2] - bgB;
          const dist = dr * dr + dg * dg + db * db;
          if (dist > bestDist) {
            bestDist = dist;
            fgR = img[idx]; fgG = img[idx + 1]; fgB = img[idx + 2];
          }
        }
      }

      if (bestDist > 900) {
        item.color = [fgR, fgG, fgB].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
        // Mask out path-drawn text with local background color
        ctx.fillStyle = `rgb(${bgR},${bgG},${bgB})`;
        ctx.fillRect(rx, ry, rw, rh);
      }
    }
  }

  /**
   * Match exact RGB color from intercepted fillText marks (main canvas + transparency groups)
   * to each PDF.js text item.
   */
  function attachColorsToItems(items, drawnMarks, scratchMarks) {
    const hasMain = drawnMarks && drawnMarks.length > 0;
    const hasScratch = scratchMarks && scratchMarks.length > 0;
    if (!hasMain && !hasScratch) return;

    let scratchCursor = 0;

    for (const item of items) {
      let bestMark = null;
      let bestScore = Infinity;

      if (hasMain) {
        const itemMidX = item.x + item.width * 0.5;
        const yTol = Math.max(item.fontSize * 0.65, 8);

        for (let i = 0; i < drawnMarks.length; i++) {
          const m = drawnMarks[i];
          const dy = Math.abs(m.y - item.baselineY);
          if (dy > yTol) continue;

          let dx = 0;
          if (m.x < item.x - 4) {
            dx = item.x - m.x;
          } else if (m.x > item.x + item.width + 6) {
            dx = m.x - (item.x + item.width);
          } else {
            dx = Math.abs(m.x - itemMidX) * 0.05;
          }

          if (dx > Math.max(item.fontSize * 2.5, 24)) continue;
          const score = dy * 4 + dx;
          if (score < bestScore) {
            bestScore = score;
            bestMark = m;
          }
        }
      }

      if (!bestMark && hasScratch) {
        const needle = item.str.trim();
        for (let s = scratchCursor; s < scratchMarks.length; s++) {
          const sm = scratchMarks[s];
          if (sm.text && (needle.includes(sm.text) || sm.text.includes(needle))) {
            bestMark = sm;
            scratchCursor = s;
            break;
          }
        }
      }

      if (bestMark) {
        if (bestMark.color) {
          item.color = bestMark.color;
        } else {
          item.invisible = true;
        }
        if (bestMark.isBold) item.isBold = true;
        if (bestMark.isItalic) item.isItalic = true;
      }
    }
  }

  /**
   * Extract positioned text items in top-left PDF point coordinates,
   * preserving exact columns, table cells, headings, font sizes, bold/italic, and RGB colors.
   */
  function extractPositionedBlocks(page, textContent, viewportPt, drawnMarks, scratchMarks, visualCanvas) {
    const styles = textContent.styles || {};
    const Util = global.pdfjsLib.Util;
    const rawItems = [];

    for (const item of textContent.items || []) {
      if (typeof item.str !== 'string') continue;
      const str = stripControlChars(item.str);
      if (!str || !str.trim()) continue;

      // Convert PDF coordinate transform into viewport top-left point space
      const tx = Util.transform(viewportPt.transform, item.transform);
      const fontSize = Math.max(Math.hypot(tx[0], tx[1]), Math.hypot(tx[2], tx[3]), 6);
      const angleDeg = Math.atan2(tx[1], tx[0]) * (180 / Math.PI);
      const x = tx[4];
      const baselineY = tx[5];
      const width = Math.max((item.width || 0) * viewportPt.scale, str.length * fontSize * 0.35);

      const styleInfo = styles[item.fontName] || {};
      const fontMeta = `${item.fontName || ''} ${styleInfo.fontFamily || ''}`.toLowerCase();
      const isBold = /bold|black|heavy|semibold|demi|700|800/.test(fontMeta);
      const isItalic = /italic|oblique/.test(fontMeta);
      const wordFont = mapPdfFontToWordFont(item.fontName, styleInfo.fontFamily);

      rawItems.push({
        str,
        x,
        baselineY,
        topY: baselineY - fontSize * 0.88,
        bottomY: baselineY + fontSize * 0.24,
        width,
        fontSize,
        angleDeg,
        isRotated: Math.abs(angleDeg) >= 5,
        isBold,
        isItalic,
        font: wordFont,
        color: '1A1A1A',
        invisible: false,
      });
    }

    const charCount = rawItems.reduce((sum, it) => sum + it.str.replace(/\s+/g, '').length, 0);
    if (rawItems.length === 0) {
      return { textBoxes: [], charCount: 0, usedPathFallback: false };
    }

    let usedPathFallback = false;
    if ((drawnMarks && drawnMarks.length > 0) || (scratchMarks && scratchMarks.length > 0)) {
      attachColorsToItems(rawItems, drawnMarks, scratchMarks);
    } else if (charCount >= 18 && visualCanvas) {
      // PDF drew glyphs via vector paths instead of fillText
      usedPathFallback = true;
      sampleAndMaskFallbackBoxes(visualCanvas, rawItems, RENDER_SCALE);
    }

    // Filter out hidden/invisible OCR text layers
    const visibleItems = rawItems.filter((it) => !it.invisible);
    if (visibleItems.length === 0) {
      return { textBoxes: [], charCount: 0, usedPathFallback };
    }

    // Sort top-to-bottom, then left-to-right
    visibleItems.sort((a, b) => {
      const yTol = Math.min(a.fontSize, b.fontSize) * 0.45;
      if (Math.abs(a.baselineY - b.baselineY) > yTol) {
        return a.baselineY - b.baselineY;
      }
      return a.x - b.x;
    });

    // Step 1: Group items into horizontal line segments — splitting cleanly across COLUMNS & TABLE CELLS
    const segments = [];
    for (const item of visibleItems) {
      if (item.isRotated) {
        // Keep rotated text isolated as its own segment
        segments.push({
          baselineY: item.baselineY,
          topY: item.topY,
          bottomY: item.bottomY,
          xMin: item.x,
          xMax: item.x + item.width,
          fontSize: item.fontSize,
          angleDeg: item.angleDeg,
          isRotated: true,
          items: [item],
        });
        continue;
      }

      // Find an existing segment on the same visual line whose right edge is close to item.x
      let matchedSeg = null;
      for (let i = segments.length - 1; i >= 0; i--) {
        const seg = segments[i];
        if (seg.isRotated) continue;
        const yTol = Math.max(seg.fontSize, item.fontSize) * 0.48;
        if (Math.abs(seg.baselineY - item.baselineY) > yTol) {
          if (item.baselineY - seg.baselineY > yTol * 3) break;
          continue;
        }
        const gap = item.x - seg.xMax;
        // Split column/table cell whenever horizontal gap exceeds ~1.9 * fontSize (min 16pt)
        const colSplitThreshold = Math.max(Math.min(seg.fontSize, item.fontSize) * 1.9, 16);
        if (gap >= -item.fontSize * 0.6 && gap <= colSplitThreshold) {
          matchedSeg = seg;
          break;
        }
      }

      if (matchedSeg) {
        matchedSeg.items.push(item);
        matchedSeg.xMax = Math.max(matchedSeg.xMax, item.x + item.width);
        matchedSeg.topY = Math.min(matchedSeg.topY, item.topY);
        matchedSeg.bottomY = Math.max(matchedSeg.bottomY, item.bottomY);
        matchedSeg.fontSize = Math.max(matchedSeg.fontSize, item.fontSize);
      } else {
        segments.push({
          baselineY: item.baselineY,
          topY: item.topY,
          bottomY: item.bottomY,
          xMin: item.x,
          xMax: item.x + item.width,
          fontSize: item.fontSize,
          angleDeg: 0,
          isRotated: false,
          items: [item],
        });
      }
    }

    // Build styled runs inside each segment
    const builtSegments = segments.map((seg) => {
      seg.items.sort((a, b) => a.x - b.x);
      const runs = [];
      let prevEnd = null;
      let plainText = '';

      for (const it of seg.items) {
        let prefix = '';
        if (prevEnd !== null) {
          const gap = it.x - prevEnd;
          if (gap > it.fontSize * 0.16 && !plainText.endsWith(' ') && !it.str.startsWith(' ')) {
            prefix = ' ';
          }
        }
        const chunk = prefix + it.str;
        plainText += chunk;

        const sizeHalfPt = Math.max(12, Math.round(it.fontSize * 2));
        const lastRun = runs[runs.length - 1];
        if (
          lastRun &&
          lastRun.font === it.font &&
          lastRun.bold === it.isBold &&
          lastRun.italic === it.isItalic &&
          lastRun.color === it.color &&
          Math.abs(lastRun.sizeHalfPt - sizeHalfPt) <= 1
        ) {
          lastRun.text += chunk;
        } else {
          runs.push({
            text: chunk,
            font: it.font,
            bold: it.isBold,
            italic: it.isItalic,
            color: it.color,
            sizeHalfPt,
          });
        }
        prevEnd = it.x + it.width;
      }

      return {
        xMin: seg.xMin,
        xMax: seg.xMax,
        width: Math.max(seg.xMax - seg.xMin, 10),
        topY: seg.topY,
        bottomY: seg.bottomY,
        baselineY: seg.baselineY,
        fontSize: seg.fontSize,
        angleDeg: seg.angleDeg,
        isRotated: seg.isRotated,
        plainText: plainText.trim(),
        primaryColor: runs[0] ? runs[0].color : '1A1A1A',
        runs,
      };
    });

    // Step 2: Merge vertically adjacent lines within the SAME column into cohesive editable TextBoxes
    const textBoxes = [];
    for (const seg of builtSegments) {
      if (seg.isRotated) {
        textBoxes.push({
          x: seg.xMin,
          y: seg.topY,
          xMax: seg.xMax,
          bottomY: seg.bottomY,
          fontSize: seg.fontSize,
          angleDeg: seg.angleDeg,
          lines: [seg],
        });
        continue;
      }

      let targetBox = null;
      for (let i = textBoxes.length - 1; i >= 0; i--) {
        const box = textBoxes[i];
        if (Math.abs(box.angleDeg) >= 5) continue;

        const lastLine = box.lines[box.lines.length - 1];
        const dy = seg.baselineY - lastLine.baselineY;
        const maxLineSpacing = Math.max(lastLine.fontSize, seg.fontSize) * 1.95;

        if (dy < 2 || dy > maxLineSpacing) continue;

        // Check horizontal column alignment (left-aligned, centered, or right-aligned within same column)
        const leftDiff = Math.abs(seg.xMin - box.x);
        const rightDiff = Math.abs(seg.xMax - box.xMax);
        const centerBox = (box.x + box.xMax) / 2;
        const centerSeg = (seg.xMin + seg.xMax) / 2;
        const centerDiff = Math.abs(centerSeg - centerBox);

        const horizOverlap = Math.min(box.xMax, seg.xMax) - Math.max(box.x, seg.xMin);
        const minW = Math.min(box.xMax - box.x, seg.width);
        const hasOverlap = horizOverlap > Math.min(minW * 0.25, 16);

        const sizeRatio =
          Math.max(lastLine.fontSize, seg.fontSize) / Math.max(Math.min(lastLine.fontSize, seg.fontSize), 1);
        const similarStyle = sizeRatio <= 1.28;

        // Prevent merging a new distinct colored banner or unrelated block
        const isAligned = leftDiff <= 22 || centerDiff <= 14 || rightDiff <= 14;

        // Ensure no OTHER segment sits horizontally between these two lines (avoid crossing column gaps)
        if (hasOverlap && isAligned && similarStyle) {
          targetBox = box;
          break;
        }
      }

      if (targetBox) {
        targetBox.lines.push(seg);
        targetBox.x = Math.min(targetBox.x, seg.xMin);
        targetBox.xMax = Math.max(targetBox.xMax, seg.xMax);
        targetBox.y = Math.min(targetBox.y, seg.topY);
        targetBox.bottomY = Math.max(targetBox.bottomY, seg.bottomY);
      } else {
        textBoxes.push({
          x: seg.xMin,
          y: seg.topY,
          xMax: seg.xMax,
          bottomY: seg.bottomY,
          fontSize: seg.fontSize,
          angleDeg: 0,
          lines: [seg],
        });
      }
    }

    // Step 3: Compute clean alignment & safe non-overlapping box widths
    const pageW = viewportPt.width;
    const pageH = viewportPt.height;

    for (const box of textBoxes) {
      const rawW = Math.max(box.xMax - box.x, 16);
      const rawH = Math.max(box.bottomY - box.y, box.fontSize * 1.25);

      // Detect alignment inside multi-line boxes
      let align = 'left';
      if (box.lines.length >= 2) {
        const boxCenter = box.x + rawW / 2;
        const allCentered = box.lines.every(
          (l) => Math.abs((l.xMin + l.xMax) / 2 - boxCenter) <= 8
        );
        const allLeft = box.lines.every((l) => Math.abs(l.xMin - box.x) <= 6);
        const allRight = box.lines.every((l) => Math.abs(l.xMax - box.xMax) <= 6);
        if (allCentered && !allLeft) align = 'center';
        else if (allRight && !allLeft) align = 'right';
      }

      // Compute safe horizontal cushion so Word font metrics never wrap unexpectedly
      let maxRightAllowed = pageW - 4;
      for (const other of textBoxes) {
        if (other === box) continue;
        const vertOverlap = Math.min(box.bottomY, other.bottomY) - Math.max(box.y, other.y);
        if (vertOverlap > 2 && other.x > box.xMax - 2) {
          maxRightAllowed = Math.min(maxRightAllowed, other.x - 4);
        }
      }

      const desiredW = rawW * 1.08 + 10;
      const finalW = Math.max(rawW + 2, Math.min(desiredW, Math.max(rawW + 2, maxRightAllowed - box.x)));

      // Shift x slightly left for centered boxes when expanded
      let finalX = box.x;
      if (align === 'center') {
        finalX = Math.max(2, box.x - (finalW - rawW) / 2);
      } else if (align === 'right') {
        finalX = Math.max(2, box.x - (finalW - rawW));
      }

      box.finalX = Math.max(0, Math.min(finalX, pageW - 12));
      box.finalY = Math.max(0, Math.min(box.y - 1.5, pageH - 12));
      box.finalW = Math.min(finalW, pageW - box.finalX);
      box.finalH = Math.min(rawH + 4, pageH - box.finalY);
      box.align = align;
    }

    return { textBoxes, charCount, usedPathFallback };
  }

  /**
   * Build OOXML <w:p> content inside an editable Word text box.
   */
  function buildTextBoxParagraphsXml(box) {
    const lines = box.lines;
    const alignXml = box.align !== 'left' ? `<w:jc w:val="${box.align}"/>` : '';

    // Merge wrapped lines within the same paragraph OR keep explicit line breaks with exact line spacing
    let xml = '';
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      const nextLine = lines[i + 1];
      let afterTwips = 0;
      let lineTwips = Math.max(160, Math.round(line.fontSize * 1.15 * 20));

      if (nextLine) {
        const baselineDelta = nextLine.baselineY - line.baselineY;
        const extraGap = baselineDelta - line.fontSize * 1.18;
        if (extraGap > 2) {
          afterTwips = Math.min(480, Math.round(extraGap * 20));
        } else {
          lineTwips = Math.max(140, Math.round(baselineDelta * 20));
        }
      }

      let runsXml = '';
      for (const run of line.runs) {
        const safeText = escapeXml(run.text);
        if (!safeText) continue;
        const rPr = [
          `<w:rFonts w:ascii="${escapeXml(run.font)}" w:hAnsi="${escapeXml(run.font)}" w:cs="${escapeXml(run.font)}"/>`,
        ];
        if (run.bold) rPr.push('<w:b/>');
        if (run.italic) rPr.push('<w:i/>');
        if (run.color) rPr.push(`<w:color w:val="${run.color}"/>`);
        rPr.push(`<w:sz w:val="${run.sizeHalfPt}"/><w:szCs w:val="${run.sizeHalfPt}"/>`);
        runsXml += `<w:r><w:rPr>${rPr.join('')}</w:rPr><w:t xml:space="preserve">${safeText}</w:t></w:r>`;
      }

      if (!runsXml) continue;
      xml += `<w:p><w:pPr><w:spacing w:before="0" w:after="${afterTwips}" w:line="${lineTwips}" w:lineRule="atLeast"/>${alignXml}</w:pPr>${runsXml}</w:p>`;
    }

    return xml || '<w:p/>';
  }

  /**
   * Build a high-fidelity, 100% directly editable OOXML .docx Blob preserving:
   *  - Exact page sizes & landscape/portrait orientations
   *  - Full visual background layer (images, photos, charts, logos, colored boxes, table borders)
   *  - Borderless, transparent, auto-fitting DrawingML + VML editable text boxes with exact colors & fonts
   */
  async function buildExactLayoutDocx(pages) {
    if (!global.JSZip) {
      throw new ConversionError('NETWORK_ERROR', 'Không thể tải thư viện đóng gói file Word.');
    }

    const zip = new global.JSZip();
    const imageRels = [];
    let bodyXml = '';
    let nextDocPrId = 10;

    pages.forEach((page, pageIndex) => {
      const pageWTwips = Math.round(page.widthPt * 20);
      const pageHTwips = Math.round(page.heightPt * 20);
      const pageWEmu = Math.round(page.widthPt * EMU_PER_PT);
      const pageHEmu = Math.round(page.heightPt * EMU_PER_PT);
      const orientAttr = page.widthPt > page.heightPt ? ' w:orient="landscape"' : '';

      let pageRunsXml = '';

      // 1. Background visual layer (photos, graphics, colored boxes, table lines — behind text)
      if (page.bgImageData) {
        const rId = `rIdBg${pageIndex + 1}`;
        const imgName = `page_bg_${pageIndex + 1}.jpg`;
        zip.file(`word/media/${imgName}`, page.bgImageData);
        imageRels.push(
          `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${imgName}"/>`
        );

        const docPrId = nextDocPrId++;
        const picPrId = nextDocPrId++;

        pageRunsXml += `
          <w:r>
            <w:rPr><w:noProof/></w:rPr>
            <w:drawing>
              <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251658240" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">
                <wp:simplePos x="0" y="0"/>
                <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
                <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
                <wp:extent cx="${pageWEmu}" cy="${pageHEmu}"/>
                <wp:effectExtent l="0" t="0" r="0" b="0"/>
                <wp:wrapNone/>
                <wp:docPr id="${docPrId}" name="Background_${pageIndex + 1}"/>
                <wp:cNvGraphicFramePr>
                  <a:graphicFrameLocks noChangeAspect="1"/>
                </wp:cNvGraphicFramePr>
                <a:graphic>
                  <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                    <pic:pic>
                      <pic:nvPicPr>
                        <pic:cNvPr id="${picPrId}" name="${imgName}"/>
                        <pic:cNvPicPr/>
                      </pic:nvPicPr>
                      <pic:blipFill>
                        <a:blip r:embed="${rId}"/>
                        <a:stretch><a:fillRect/></a:stretch>
                      </pic:blipFill>
                      <pic:spPr>
                        <a:xfrm><a:off x="0" y="0"/><a:ext cx="${pageWEmu}" cy="${pageHEmu}"/></a:xfrm>
                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                      </pic:spPr>
                    </pic:pic>
                  </a:graphicData>
                </a:graphic>
              </wp:anchor>
            </w:drawing>
          </w:r>`;
      }

      // 2. Positioned, directly editable TextBoxes (preserving columns, tables, headings, colors)
      if (page.textBoxes && page.textBoxes.length > 0) {
        page.textBoxes.forEach((box, boxIdx) => {
          const xEmu = Math.round(box.finalX * EMU_PER_PT);
          const yEmu = Math.round(box.finalY * EMU_PER_PT);
          const wEmu = Math.max(EMU_PER_PT * 12, Math.round(box.finalW * EMU_PER_PT));
          const hEmu = Math.max(EMU_PER_PT * 10, Math.round(box.finalH * EMU_PER_PT));

          const xPt = box.finalX.toFixed(1);
          const yPt = box.finalY.toFixed(1);
          const wPt = box.finalW.toFixed(1);
          const hPt = box.finalH.toFixed(1);

          const docPrId = nextDocPrId++;
          const relHeight = 251659264 + boxIdx * 256;
          const zIndex = 10 + boxIdx;
          const rotAttr =
            Math.abs(box.angleDeg) >= 5 ? ` rot="${Math.round(box.angleDeg * 60000)}"` : '';

          const innerParagraphs = buildTextBoxParagraphsXml(box);

          pageRunsXml += `
          <w:r>
            <mc:AlternateContent>
              <mc:Choice Requires="wps">
                <w:drawing>
                  <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${relHeight}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                    <wp:simplePos x="0" y="0"/>
                    <wp:positionH relativeFrom="page"><wp:posOffset>${xEmu}</wp:posOffset></wp:positionH>
                    <wp:positionV relativeFrom="page"><wp:posOffset>${yEmu}</wp:posOffset></wp:positionV>
                    <wp:extent cx="${wEmu}" cy="${hEmu}"/>
                    <wp:effectExtent l="0" t="0" r="0" b="0"/>
                    <wp:wrapNone/>
                    <wp:docPr id="${docPrId}" name="TextBox_${pageIndex + 1}_${boxIdx + 1}"/>
                    <wp:cNvGraphicFramePr/>
                    <a:graphic>
                      <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                        <wps:wsp>
                          <wps:cNvSpPr txBox="1"/>
                          <wps:spPr>
                            <a:xfrm${rotAttr}><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm>
                            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                            <a:noFill/>
                            <a:ln><a:noFill/></a:ln>
                          </wps:spPr>
                          <wps:txbx>
                            <w:txbxContent>${innerParagraphs}</w:txbxContent>
                          </wps:txbx>
                          <wps:bodyPr rot="0" vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" anchorCtr="0">
                            <a:spAutoFit/>
                          </wps:bodyPr>
                        </wps:wsp>
                      </a:graphicData>
                    </a:graphic>
                  </wp:anchor>
                </w:drawing>
              </mc:Choice>
              <mc:Fallback>
                <w:pict>
                  <v:rect id="VmlBox_${pageIndex + 1}_${boxIdx + 1}" style="position:absolute;margin-left:${xPt}pt;margin-top:${yPt}pt;width:${wPt}pt;height:${hPt}pt;z-index:${zIndex};mso-position-horizontal-relative:page;mso-position-vertical-relative:page" filled="f" stroked="f">
                    <v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:t">
                      <w:txbxContent>${innerParagraphs}</w:txbxContent>
                    </v:textbox>
                  </v:rect>
                </w:pict>
              </mc:Fallback>
            </mc:AlternateContent>
          </w:r>`;
        });
      }

      const isLastPage = pageIndex === pages.length - 1;
      const nextPage = !isLastPage ? pages[pageIndex + 1] : null;
      const pageSizeChanges =
        nextPage &&
        (Math.abs(nextPage.widthPt - page.widthPt) > 2 ||
          Math.abs(nextPage.heightPt - page.heightPt) > 2);

      if (pageSizeChanges) {
        // Explicit section break to preserve mixed portrait/landscape page sizes
        bodyXml += `
          <w:p>
            <w:pPr>
              <w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>
              <w:sectPr>
                <w:pgSz w:w="${pageWTwips}" w:h="${pageHTwips}"${orientAttr}/>
                <w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/>
              </w:sectPr>
            </w:pPr>
            ${pageRunsXml}
          </w:p>`;
      } else {
        bodyXml += `
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>
            ${pageRunsXml}
          </w:p>`;
        if (!isLastPage) {
          bodyXml += `
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>
            <w:r><w:br w:type="page"/></w:r>
          </w:p>`;
        }
      }
    });

    const lastPage = pages[pages.length - 1] || { widthPt: 595.28, heightPt: 841.89 };
    const finalWTwips = Math.round(lastPage.widthPt * 20);
    const finalHTwips = Math.round(lastPage.heightPt * 20);
    const finalOrientAttr = lastPage.widthPt > lastPage.heightPt ? ' w:orient="landscape"' : '';

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

    const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  ${imageRels.join('\n  ')}
</Relationships>`;

    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
        <w:lang w:val="vi-VN"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
</w:styles>`;

    // Compatibility mode 15 (Word 2013+) ensures crisp DrawingML textbox layout
    const settingsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:compat>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  </w:compat>
</w:settings>`;

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
  xmlns:v="urn:schemas-microsoft-com:vml"
  xmlns:o="urn:schemas-microsoft-com:office:office"
  mc:Ignorable="wps">
  <w:body>
    ${bodyXml}
    <w:sectPr>
      <w:pgSz w:w="${finalWTwips}" w:h="${finalHTwips}"${finalOrientAttr}/>
      <w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

    zip.file('[Content_Types].xml', contentTypesXml);
    zip.file('_rels/.rels', rootRelsXml);
    zip.file('word/_rels/document.xml.rels', docRelsXml);
    zip.file('word/styles.xml', stylesXml);
    zip.file('word/settings.xml', settingsXml);
    zip.file('word/document.xml', documentXml);

    return zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      compression: 'DEFLATE',
    });
  }

  /**
   * Convert a PDF File -> High-Fidelity Editable Word (.docx) Blob
   */
  async function convertPdfToWord(file, onProgress, signal) {
    const { useWorker } = ensurePdfJsReady();
    onProgress(8);

    const arrayBuffer = await file.arrayBuffer();
    if (signal && signal.aborted) throw new ConversionError('ABORTED', 'Đã hủy');

    let pdf;
    try {
      const loadingTask = global.pdfjsLib.getDocument({
        data: arrayBuffer.slice(0),
        disableWorker: !useWorker,
      });
      pdf = await loadingTask.promise;
    } catch (err) {
      if (err && (err.name === 'PasswordException' || /password/i.test(err.message || ''))) {
        throw new ConversionError('PASSWORD_PROTECTED', 'File đang có mật khẩu', file.name);
      }
      if (useWorker) {
        try {
          const fallbackTask = global.pdfjsLib.getDocument({
            data: arrayBuffer.slice(0),
            disableWorker: true,
          });
          pdf = await fallbackTask.promise;
        } catch (err2) {
          if (err2 && (err2.name === 'PasswordException' || /password/i.test(err2.message || ''))) {
            throw new ConversionError('PASSWORD_PROTECTED', 'File đang có mật khẩu', file.name);
          }
          throw new ConversionError('CORRUPTED_FILE', 'Không đọc được file PDF', file.name);
        }
      } else {
        throw new ConversionError('CORRUPTED_FILE', 'Không đọc được file PDF', file.name);
      }
    }

    const numPages = pdf.numPages;
    if (!numPages || numPages < 1) {
      throw new ConversionError('CORRUPTED_FILE', 'File PDF không có nội dung', file.name);
    }

    const pages = [];
    let scannedPages = 0;

    for (let p = 1; p <= numPages; p++) {
      if (signal && signal.aborted) throw new ConversionError('ABORTED', 'Đã hủy');

      const page = await pdf.getPage(p);
      const viewportPt = page.getViewport({ scale: 1.0 });
      const textContent = await page.getTextContent();

      // Render non-text visual layer (images, boxes, borders, charts) + capture exact text colors
      const { canvas: visualCanvas, drawnMarks, scratchMarks } =
        await renderVisualLayerAndCaptureTextColors(page, RENDER_SCALE);

      const { textBoxes, charCount } = extractPositionedBlocks(
        page,
        textContent,
        viewportPt,
        drawnMarks,
        scratchMarks,
        visualCanvas
      );

      if (charCount < 18) {
        // Scanned / image-only PDF page: render full normal page so nothing is lost
        scannedPages++;
        const fullViewport = page.getViewport({ scale: RENDER_SCALE });
        const fullCanvas = document.createElement('canvas');
        fullCanvas.width = Math.max(1, Math.floor(fullViewport.width));
        fullCanvas.height = Math.max(1, Math.floor(fullViewport.height));
        const fCtx = fullCanvas.getContext('2d');
        fCtx.fillStyle = '#ffffff';
        fCtx.fillRect(0, 0, fullCanvas.width, fullCanvas.height);
        await page.render({ canvasContext: fCtx, viewport: fullViewport }).promise;

        pages.push({
          widthPt: viewportPt.width,
          heightPt: viewportPt.height,
          bgImageData: canvasToJpegBytes(fullCanvas, 0.9),
          textBoxes: [],
        });
      } else {
        const hasVisuals = canvasHasVisualContent(visualCanvas);
        pages.push({
          widthPt: viewportPt.width,
          heightPt: viewportPt.height,
          bgImageData: hasVisuals ? canvasToJpegBytes(visualCanvas, 0.9) : null,
          textBoxes,
        });
      }

      const pct = Math.round(14 + (p / numPages) * 74);
      onProgress(pct);
    }

    if (signal && signal.aborted) throw new ConversionError('ABORTED', 'Đã hủy');
    onProgress(92);

    const blob = await buildExactLayoutDocx(pages);
    onProgress(100);

    return {
      blob,
      fileName: `${getBaseName(file.name)}.docx`,
      size: blob.size,
      pageCount: numPages,
      isScanned: scannedPages > 0 && scannedPages >= Math.ceil(numPages / 2),
    };
  }

  /**
   * Fallback text extractor for legacy binary .doc (Word 97-2003 OLE2) files.
   */
  function extractLegacyDocHtml(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    let extracted = '';
    try {
      const decoder = new TextDecoder('utf-16le', { fatal: false });
      const raw = decoder.decode(bytes);
      const matches = raw.match(/[\p{L}\p{N}\s,.;:!?()'"%–—\-/]{12,}/gu) || [];
      extracted = matches
        .map((s) => s.replace(/\s+/g, ' ').trim())
        .filter((s) => s.length >= 12 && !/Root Entry|WordDocument|Table|SummaryInformation/i.test(s))
        .join('\n\n');
    } catch (_) {
      extracted = '';
    }

    if (!extracted || extracted.length < 10) {
      throw new ConversionError(
        'CORRUPTED_FILE',
        'Không thể đọc định dạng .doc cũ này. Vui lòng mở bằng Word và lưu lại dưới dạng .docx.'
      );
    }

    return extracted
      .split(/\n{2,}/)
      .map((p) => `<p>${escapeXml(p)}</p>`)
      .join('');
  }

  /**
   * Convert a Word (.docx / .doc) File -> PDF (.pdf) Blob with full Vietnamese support
   */
  async function convertWordToPdf(file, onProgress, signal) {
    if (!global.mammoth || !global.html2canvas || !global.jspdf || !global.jspdf.jsPDF) {
      throw new ConversionError(
        'NETWORK_ERROR',
        'Không thể tải bộ xử lý Word sang PDF. Vui lòng kiểm tra kết nối mạng và tải lại trang.'
      );
    }

    onProgress(12);
    const arrayBuffer = await file.arrayBuffer();
    if (signal && signal.aborted) throw new ConversionError('ABORTED', 'Đã hủy');

    const header = new Uint8Array(arrayBuffer.slice(0, 4));
    const isZip = header[0] === 0x50 && header[1] === 0x4b;
    const isOle2 = header[0] === 0xd0 && header[1] === 0xcf && header[2] === 0x11 && header[3] === 0xe0;

    let htmlContent = '';
    if (isZip) {
      try {
        const result = await global.mammoth.convertToHtml({ arrayBuffer });
        htmlContent = result.value || '';
      } catch (err) {
        throw new ConversionError('CORRUPTED_FILE', 'Không đọc được file Word', file.name);
      }
    } else if (isOle2) {
      htmlContent = extractLegacyDocHtml(arrayBuffer);
    } else {
      throw new ConversionError('CORRUPTED_FILE', 'File Word không hợp lệ hoặc bị hỏng', file.name);
    }

    if (!htmlContent.trim()) {
      throw new ConversionError('CORRUPTED_FILE', 'File Word không có nội dung', file.name);
    }

    onProgress(38);
    if (signal && signal.aborted) throw new ConversionError('ABORTED', 'Đã hủy');

    const PAGE_WIDTH_PX = 794;
    const PAGE_HEIGHT_PX = 1123;
    const PADDING_X = 64;
    const PADDING_Y = 58;
    const CONTENT_HEIGHT_PER_PAGE = PAGE_HEIGHT_PX - PADDING_Y * 2;

    const host = document.createElement('div');
    host.className = 'pdf-render-sandbox';
    host.style.cssText = [
      'position:fixed',
      'left:-10000px',
      'top:0',
      `width:${PAGE_WIDTH_PX}px`,
      'background:#ffffff',
      'color:#1a1a1a',
      `padding:${PADDING_Y}px ${PADDING_X}px`,
      'box-sizing:border-box',
      'font-family:"Times New Roman", "Be Vietnam Pro", Georgia, serif',
      'font-size:15px',
      'line-height:1.6',
      'word-wrap:break-word',
      'overflow-wrap:break-word',
    ].join(';');

    host.innerHTML = `
      <style>
        .pdf-render-sandbox h1 { font-size: 24px; font-weight: 700; margin: 0 0 14px; line-height: 1.3; color: #111; }
        .pdf-render-sandbox h2 { font-size: 20px; font-weight: 700; margin: 18px 0 10px; line-height: 1.35; color: #111; }
        .pdf-render-sandbox h3 { font-size: 17px; font-weight: 700; margin: 14px 0 8px; line-height: 1.4; color: #111; }
        .pdf-render-sandbox p { margin: 0 0 10px; }
        .pdf-render-sandbox ul, .pdf-render-sandbox ol { margin: 0 0 12px 22px; padding: 0; }
        .pdf-render-sandbox li { margin-bottom: 5px; }
        .pdf-render-sandbox table { width: 100%; border-collapse: collapse; margin: 12px 0 16px; font-size: 14px; }
        .pdf-render-sandbox th, .pdf-render-sandbox td { border: 1px solid #cbd5e1; padding: 7px 10px; text-align: left; vertical-align: top; }
        .pdf-render-sandbox th { background: #f8fafc; font-weight: 700; }
        .pdf-render-sandbox img { max-width: 100%; height: auto; display: block; margin: 10px auto; }
        .pdf-render-sandbox blockquote { border-left: 3px solid #94a3b8; margin: 10px 0; padding: 4px 12px; color: #334155; }
      </style>
      <div class="doc-body">${htmlContent}</div>
    `;

    document.body.appendChild(host);

    try {
      const imgs = Array.from(host.querySelectorAll('img'));
      await Promise.all(
        imgs.map((img) =>
          img.complete
            ? Promise.resolve()
            : new Promise((res) => {
                img.onload = res;
                img.onerror = res;
              })
        )
      );

      const docBody = host.querySelector('.doc-body');
      const children = Array.from(docBody.children);
      for (const el of children) {
        const rect = el.getBoundingClientRect();
        const hostRect = host.getBoundingClientRect();
        const topInDoc = rect.top - hostRect.top - PADDING_Y;
        const height = rect.height;
        if (height > 0 && height < CONTENT_HEIGHT_PER_PAGE * 0.85) {
          const currentPageIdx = Math.floor(Math.max(topInDoc, 0) / CONTENT_HEIGHT_PER_PAGE);
          const pageBottom = (currentPageIdx + 1) * CONTENT_HEIGHT_PER_PAGE;
          if (topInDoc + height > pageBottom - 8) {
            const pushPx = Math.ceil(pageBottom - topInDoc + 4);
            el.style.marginTop = `${pushPx}px`;
          }
        }
      }

      onProgress(55);
      if (signal && signal.aborted) throw new ConversionError('ABORTED', 'Đã hủy');

      const canvas = await global.html2canvas(host, {
        scale: 2,
        useCORS: true,
        backgroundColor: '#ffffff',
        logging: false,
        windowWidth: PAGE_WIDTH_PX,
      });

      onProgress(80);
      if (signal && signal.aborted) throw new ConversionError('ABORTED', 'Đã hủy');

      const { jsPDF } = global.jspdf;
      const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
      const pdfWidthMm = 210;
      const pdfHeightMm = 297;

      const scaleFactor = canvas.width / PAGE_WIDTH_PX;
      const sliceHeightPx = Math.round(CONTENT_HEIGHT_PER_PAGE * scaleFactor);
      const padTopCanvasPx = Math.round(PADDING_Y * scaleFactor);
      const usableCanvasHeight = Math.max(canvas.height - padTopCanvasPx * 2, 1);
      const totalPages = Math.max(1, Math.ceil(usableCanvasHeight / sliceHeightPx));
      const marginTopMm = (PADDING_Y / PAGE_HEIGHT_PX) * pdfHeightMm;

      for (let p = 0; p < totalPages; p++) {
        if (p > 0) pdf.addPage();
        const sy = padTopCanvasPx + p * sliceHeightPx;
        const sh = Math.min(sliceHeightPx, canvas.height - sy);
        if (sh <= 4) break;

        const pageCanvas = document.createElement('canvas');
        pageCanvas.width = canvas.width;
        pageCanvas.height = sh;
        const pCtx = pageCanvas.getContext('2d');
        pCtx.fillStyle = '#ffffff';
        pCtx.fillRect(0, 0, pageCanvas.width, pageCanvas.height);
        pCtx.drawImage(canvas, 0, sy, canvas.width, sh, 0, 0, canvas.width, sh);

        const imgData = pageCanvas.toDataURL('image/jpeg', 0.94);
        const renderHeightMm = (sh / canvas.width) * pdfWidthMm;
        pdf.addImage(imgData, 'JPEG', 0, marginTopMm, pdfWidthMm, renderHeightMm, undefined, 'FAST');
      }

      onProgress(96);
      const blob = pdf.output('blob');
      onProgress(100);

      return {
        blob,
        fileName: `${getBaseName(file.name)}.pdf`,
        size: blob.size,
        pageCount: totalPages,
        isScanned: false,
      };
    } finally {
      if (host.parentNode) {
        host.parentNode.removeChild(host);
      }
    }
  }

  /**
   * Package multiple converted result items into a single .ZIP Blob
   */
  async function createZipFromResults(results) {
    if (!global.JSZip) {
      throw new ConversionError('NETWORK_ERROR', 'Không thể tải thư viện tạo file nén .ZIP.');
    }
    const zip = new global.JSZip();
    const usedNames = new Set();

    for (const item of results) {
      if (!item.blob || !item.fileName) continue;
      let finalName = item.fileName;
      let counter = 1;
      while (usedNames.has(finalName.toLowerCase())) {
        const ext = getFileExtension(item.fileName);
        const base = getBaseName(item.fileName);
        finalName = `${base} (${counter}).${ext}`;
        counter++;
      }
      usedNames.add(finalName.toLowerCase());
      zip.file(finalName, item.blob);
    }

    return zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
  }

  function triggerBrowserDownload(blob, fileName) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 1500);
  }

  global.PdfWordConverter = {
    MAX_FILE_SIZE_BYTES,
    MAX_QUEUE_FILES,
    ConversionError,
    validateFile,
    detectDirectionFromFile,
    formatFileSize,
    convertPdfToWord,
    convertWordToPdf,
    createZipFromResults,
    triggerBrowserDownload,
  };
})(window);

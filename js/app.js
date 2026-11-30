/**
 * Pdf to Word — High-Performance UI Controller & Hybrid API Client (v3)
 * - Auto-detects Python Multi-Engine Server (pdf2docx + LibreOffice + Edge/Chrome + MS Word COM)
 * - Concurrent batch processing (up to 2 parallel server conversions for blazing speed)
 * - Real upload & processing progress bars, direct server downloads, server-side ZIP bundling
 * - Seamless fallback to browser-only conversion if opened as a static file without server
 */

(function () {
  'use strict';

  const Converter = window.PdfWordConverter;
  const AUTO_CLEANUP_MS = 30 * 60 * 1000; // 30 minutes
  const MAX_CONCURRENT_SERVER_JOBS = 2;

  const MODE_COPY = {
    'pdf-to-word': {
      title: 'Chuyển PDF sang Word',
      subtitle: 'Biến file PDF thành file Word dễ chỉnh sửa — giữ nguyên hình ảnh, cột, màu chữ và font tiếng Việt.',
      from: 'PDF',
      to: 'WORD',
    },
    'word-to-pdf': {
      title: 'Chuyển Word sang PDF',
      subtitle: 'Chuyển file Word sang PDF sắc nét để gửi và in ấn — không lo xô lệch chữ hay vỡ trang.',
      from: 'WORD',
      to: 'PDF',
    },
  };

  // App State
  const state = {
    mode: 'pdf-to-word',
    view: 'empty', // 'empty' | 'queue' | 'processing' | 'result'
    queue: [], // { id, file, direction, status, progress, result, error, downloaded }
    selectedEngine: 'auto', // 'auto' | 'msword'
    backend: {
      available: false,
      baseUrl: '',
      engines: { pdf2docx: false, libreoffice: false, browser: false, msword: false },
    },
    abortController: null,
    activeXhrs: [],
    cleanupTimer: null,
  };

  // DOM References
  const els = {
    body: document.body,
    brandReset: document.getElementById('brandReset'),
    modeButtons: document.querySelectorAll('[data-switch-mode]'),
    heroTitle: document.getElementById('heroTitle'),
    heroSubtitle: document.getElementById('heroSubtitle'),
    visualFrom: document.getElementById('visualFrom'),
    visualTo: document.getElementById('visualTo'),

    converterCard: document.getElementById('converterCard'),
    fileInput: document.getElementById('fileInput'),
    dropzone: document.getElementById('dropzone'),
    chooseFileBtn: document.getElementById('chooseFileBtn'),
    engineStatusPill: document.getElementById('engineStatusPill'),
    engineBar: document.getElementById('engineBar'),
    engineMsWordBtn: document.getElementById('engineMsWordBtn'),
    enginePills: document.querySelectorAll('[data-engine]'),

    smartBanner: document.getElementById('smartBanner'),
    smartBannerText: document.getElementById('smartBannerText'),
    closeSmartBanner: document.getElementById('closeSmartBanner'),

    errorBanner: document.getElementById('errorBanner'),
    errorTitle: document.getElementById('errorTitle'),
    errorDesc: document.getElementById('errorDesc'),
    errorActionBtn: document.getElementById('errorActionBtn'),

    scanWarnBanner: document.getElementById('scanWarnBanner'),
    dismissScanWarn: document.getElementById('dismissScanWarn'),

    stateEmpty: document.getElementById('stateEmpty'),
    stateQueue: document.getElementById('stateQueue'),
    stateProcessing: document.getElementById('stateProcessing'),
    stateResult: document.getElementById('stateResult'),

    queueTitle: document.getElementById('queueTitle'),
    queueList: document.getElementById('queueList'),
    queueDropArea: document.getElementById('queueDropArea'),
    clearQueueBtn: document.getElementById('clearQueueBtn'),
    addMoreBtn: document.getElementById('addMoreBtn'),
    startConvertBtn: document.getElementById('startConvertBtn'),

    processingTitle: document.getElementById('processingTitle'),
    processingStage: document.getElementById('processingStage'),
    overallProgressAria: document.getElementById('overallProgressAria'),
    overallProgressBar: document.getElementById('overallProgressBar'),
    overallProgressPct: document.getElementById('overallProgressPct'),
    processingList: document.getElementById('processingList'),
    cancelConvertBtn: document.getElementById('cancelConvertBtn'),

    resultTitle: document.getElementById('resultTitle'),
    singleResultBox: document.getElementById('singleResultBox'),
    singleResultExt: document.getElementById('singleResultExt'),
    singleResultName: document.getElementById('singleResultName'),
    singleResultSize: document.getElementById('singleResultSize'),
    singleDownloadBtn: document.getElementById('singleDownloadBtn'),

    multiResultBox: document.getElementById('multiResultBox'),
    downloadAllZipBtn: document.getElementById('downloadAllZipBtn'),
    resultList: document.getElementById('resultList'),
    convertAnotherBtn: document.getElementById('convertAnotherBtn'),

    openPrivacyModal: document.getElementById('openPrivacyModal'),
    openFeedbackModal: document.getElementById('openFeedbackModal'),
    privacyModal: document.getElementById('privacyModal'),
    feedbackModal: document.getElementById('feedbackModal'),
    feedbackForm: document.getElementById('feedbackForm'),
    feedbackMessage: document.getElementById('feedbackMessage'),
    feedbackEmail: document.getElementById('feedbackEmail'),
    feedbackSuccess: document.getElementById('feedbackSuccess'),
  };

  let idCounter = 1;

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  /* =========================================================================
     BACKEND AUTO-DISCOVERY (FASTAPI MULTI-ENGINE SERVER)
     ========================================================================= */
  async function detectBackendServer() {
    const candidates = [];
    if (window.location.protocol === 'http:' || window.location.protocol === 'https:') {
      candidates.push(''); // Same-origin (e.g. http://localhost:8000 or deployed domain)
    }
    if (!window.location.origin.includes('127.0.0.1:8000') && !window.location.origin.includes('localhost:8000')) {
      candidates.push('http://127.0.0.1:8000');
    }

    for (const base of candidates) {
      try {
        const ctrl = new AbortController();
        const timer = setTimeout(() => ctrl.abort(), 1600);
        const res = await fetch(`${base}/api/health`, { signal: ctrl.signal });
        clearTimeout(timer);
        if (res.ok) {
          const data = await res.json();
          if (data && data.status === 'ok') {
            state.backend.available = true;
            state.backend.baseUrl = base;
            state.backend.engines = data.engines || {};
            updateEngineStatusUi();
            return;
          }
        }
      } catch (_) {
        // Try next candidate
      }
    }

    state.backend.available = false;
    updateEngineStatusUi();
  }

  function updateEngineStatusUi() {
    if (state.backend.available) {
      const eng = state.backend.engines;
      const activeNames = [];
      if (eng.pdf2docx) activeNames.push('pdf2docx');
      if (eng.pdfium) activeNames.push('PDFium');
      if (eng.vietocr) activeNames.push('OCR Tiếng Việt');
      if (eng.libreoffice) activeNames.push('LibreOffice');
      else if (eng.browser) activeNames.push('Edge/Chrome PDF');
      if (eng.msword) activeNames.push('Microsoft Word');

      if (els.engineStatusPill) {
        els.engineStatusPill.innerHTML = `<span>⚡ <strong>Chế độ chuẩn nguyên tác đang bật</strong> • Engine: ${escapeHtml(
          activeNames.join(' + ') || 'Tự động'
        )}</span>`;
      }
      if (els.engineBar) {
        els.engineBar.hidden = !eng.msword;
      }
      if (els.engineMsWordBtn) {
        els.engineMsWordBtn.hidden = !eng.msword;
      }
    } else {
      if (els.engineStatusPill) {
        els.engineStatusPill.innerHTML =
          '<span>💡 Mẹo: Bấm đúp file <strong>start.bat</strong> để bật Engine chuẩn nguyên tác (giữ nguyên bảng, cột, ảnh &amp; màu chữ).</span>';
      }
      if (els.engineBar) els.engineBar.hidden = true;
    }
  }

  /* =========================================================================
     ASYNC SERVER CONVERSION (UPLOAD -> LIVE PAGE-BY-PAGE POLLING, ZERO 100s TIMEOUT)
     ========================================================================= */
  function uploadForAsyncJob(item, onProgress) {
    return new Promise((resolve, reject) => {
      const xhr = new XMLHttpRequest();
      state.activeXhrs.push(xhr);
      xhr.timeout = 60000;

      function cleanup() {
        state.activeXhrs = state.activeXhrs.filter((x) => x !== xhr);
      }

      xhr.open('POST', `${state.backend.baseUrl}/api/convert/start`, true);

      xhr.upload.onprogress = (evt) => {
        if (evt.lengthComputable && evt.total > 0) {
          const uploadPct = Math.round((evt.loaded / evt.total) * 15);
          onProgress(Math.min(18, 3 + uploadPct), 'Đang tải file lên hệ thống...');
        }
      };

      xhr.onload = () => {
        cleanup();
        let data = null;
        try {
          data = JSON.parse(xhr.responseText);
        } catch (_) {}

        if (xhr.status >= 200 && xhr.status < 300 && data && data.jobId) {
          resolve(data.jobId);
        } else {
          const code = (data && data.code) || (xhr.status === 504 ? 'SERVER_BUSY' : 'CORRUPTED_FILE');
          const msg = (data && data.message) || 'Không thể gửi file lên máy chủ.';
          reject({ code, message: msg });
        }
      };

      xhr.ontimeout = () => {
        cleanup();
        reject({ code: 'SERVER_BUSY', message: 'Tải file lên quá chậm, vui lòng thử lại.' });
      };

      xhr.onerror = () => {
        cleanup();
        reject({ code: 'NETWORK_ERROR', message: 'Mất kết nối tới máy chủ chuyển đổi.' });
      };

      xhr.onabort = () => {
        cleanup();
        reject({ code: 'ABORTED', message: 'Đã hủy' });
      };

      const formData = new FormData();
      formData.append('file', item.file);
      formData.append('direction', item.direction);
      formData.append('engine', state.selectedEngine);
      xhr.send(formData);
    });
  }

  async function convertViaServer(item, onProgress, signal) {
    const jobId = await uploadForAsyncJob(item, onProgress);
    if (signal && signal.aborted) throw { code: 'ABORTED', message: 'Đã hủy' };

    onProgress(18, 'Máy chủ đang bắt đầu xử lý...');

    let consecutiveErrors = 0;
    const maxWaitMs = 6 * 60 * 1000; // Up to 6 minutes for huge 100+ page documents
    const startedAt = Date.now();

    while (true) {
      if (signal && signal.aborted) throw { code: 'ABORTED', message: 'Đã hủy' };
      if (Date.now() - startedAt > maxWaitMs) {
        throw {
          code: 'SERVER_BUSY',
          message: 'File quá lớn nên vượt quá thời gian chờ. Bạn hãy tách nhỏ bớt số trang rồi thử lại.',
        };
      }

      await new Promise((r) => setTimeout(r, 1200));
      if (signal && signal.aborted) throw { code: 'ABORTED', message: 'Đã hủy' };

      try {
        const res = await fetch(`${state.backend.baseUrl}/api/status/${jobId}`, { signal });
        let data = null;
        try {
          data = await res.json();
        } catch (_) {}

        if (res.status === 404) {
          throw {
            code: 'SERVER_BUSY',
            message:
              (data && data.message) ||
              'Máy chủ vừa khởi động lại do file quá nặng cho gói miễn phí. Bạn hãy thử file nhỏ hơn (dưới 40 trang) nhé.',
          };
        }

        if (!res.ok || !data) {
          consecutiveErrors++;
          if (consecutiveErrors >= 4) {
            throw { code: 'NETWORK_ERROR', message: 'Mất kết nối khi theo dõi tiến trình chuyển đổi.' };
          }
          continue;
        }

        consecutiveErrors = 0;

        if (data.status === 'done') {
          onProgress(100, 'Hoàn tất!');
          return {
            jobId: data.jobId,
            fileName: data.fileName,
            size: data.size,
            pageCount: data.pageCount || 1,
            isScanned: Boolean(data.isScanned),
            ocrUsed: Boolean(data.ocrUsed),
            engineUsed: data.engineUsed || 'auto',
            elapsedMs: data.elapsedMs || 0,
            downloadUrl: `${state.backend.baseUrl}${data.downloadUrl}`,
            blob: null,
          };
        }

        if (data.status === 'error') {
          throw {
            code: data.code || 'CORRUPTED_FILE',
            message: data.message || 'Không thể chuyển đổi file này.',
          };
        }

        // Update real live page progress!
        const pct = Math.max(18, Math.min(98, Number(data.percent) || 20));
        const stageText = data.stage || 'Đang tái tạo bố cục, hình ảnh, bảng & màu chữ...';
        onProgress(pct, stageText);
      } catch (err) {
        if (err && (err.name === 'AbortError' || err.code === 'ABORTED')) {
          throw { code: 'ABORTED', message: 'Đã hủy' };
        }
        if (err && err.code) {
          throw err;
        }
        consecutiveErrors++;
        if (consecutiveErrors >= 4) {
          throw { code: 'NETWORK_ERROR', message: 'Mất kết nối tới máy chủ xử lý.' };
        }
      }
    }
  }

  /* =========================================================================
     MODE SWITCHING & VIEW TRANSITIONS
     ========================================================================= */
  function setMode(mode) {
    if (!MODE_COPY[mode]) return;
    state.mode = mode;
    els.body.setAttribute('data-mode', mode);

    const copy = MODE_COPY[mode];
    els.heroTitle.textContent = copy.title;
    els.heroSubtitle.textContent = copy.subtitle;
    els.visualFrom.textContent = copy.from;
    els.visualTo.textContent = copy.to;

    els.modeButtons.forEach((btn) => {
      const isMatch = btn.getAttribute('data-switch-mode') === mode;
      btn.classList.toggle('is-active', isMatch);
      if (btn.getAttribute('role') === 'tab') {
        btn.setAttribute('aria-selected', String(isMatch));
      } else {
        btn.setAttribute('aria-pressed', String(isMatch));
      }
    });
  }

  function setView(viewName) {
    state.view = viewName;
    els.stateEmpty.hidden = viewName !== 'empty';
    els.stateQueue.hidden = viewName !== 'queue';
    els.stateProcessing.hidden = viewName !== 'processing';
    els.stateResult.hidden = viewName !== 'result';
  }

  function showSmartBanner(message) {
    els.smartBannerText.textContent = message;
    els.smartBanner.hidden = false;
  }

  function hideSmartBanner() {
    els.smartBanner.hidden = true;
  }

  function showError(code, fileName = '') {
    const safeName = fileName ? `"${fileName}"` : 'này';
    const map = {
      UNSUPPORTED_FORMAT: {
        title: 'Không hỗ trợ file này',
        desc: 'Rất tiếc, hệ thống chỉ nhận file PDF (.pdf) và Word (.docx, .doc, .rtf). Bạn vui lòng chọn lại nhé.',
        action: 'Chọn file khác',
      },
      FILE_TOO_LARGE: {
        title: 'File quá nặng',
        desc: `File ${safeName} lớn hơn mức tối đa 20MB. Bạn hãy nén nhỏ bớt hoặc tách file trước khi tải lên.`,
        action: 'Đã hiểu',
      },
      QUEUE_LIMIT: {
        title: 'Đã đạt giới hạn hàng đợi',
        desc: `Bạn chỉ có thể chuyển tối đa ${Converter.MAX_QUEUE_FILES} file trong một lần. Hãy chuyển đổi nhóm hiện tại trước rồi thêm tiếp nhé.`,
        action: 'Đã hiểu',
      },
      PASSWORD_PROTECTED: {
        title: 'File đang có mật khẩu',
        desc: `File ${safeName} đang được bảo vệ bằng mật khẩu nên không thể mở để chuyển đổi. Vui lòng gỡ mật khẩu rồi thử lại.`,
        action: 'Đã hiểu',
      },
      CORRUPTED_FILE: {
        title: 'Không đọc được file',
        desc: `File ${safeName} có thể bị lỗi hoặc không có nội dung. Bạn hãy kiểm tra xem file có mở bình thường trên máy không.`,
        action: 'Thử lại',
      },
      NETWORK_ERROR: {
        title: 'Mất kết nối mạng',
        desc: 'Đường truyền đang bị gián đoạn hoặc máy chủ chưa chạy. Vui lòng kiểm tra rồi bấm thử lại.',
        action: 'Thử lại',
      },
      SERVER_BUSY: {
        title: 'Hệ thống đang hơi bận',
        desc: 'Quá thời gian xử lý file. Bạn vui lòng đợi vài giây rồi bấm thử lại nhé.',
        action: 'Thử lại',
      },
    };

    const info = map[code] || map.CORRUPTED_FILE;
    els.errorTitle.textContent = info.title;
    els.errorDesc.textContent = info.desc;
    els.errorActionBtn.textContent = info.action;
    els.errorBanner.hidden = false;
  }

  function hideError() {
    els.errorBanner.hidden = true;
  }

  function clearCleanupTimer() {
    if (state.cleanupTimer) {
      clearTimeout(state.cleanupTimer);
      state.cleanupTimer = null;
    }
  }

  function abortActiveJobs() {
    if (state.abortController) {
      state.abortController.abort();
      state.abortController = null;
    }
    state.activeXhrs.forEach((xhr) => {
      try {
        xhr.abort();
      } catch (_) {}
    });
    state.activeXhrs = [];
  }

  function resetAll() {
    abortActiveJobs();
    clearCleanupTimer();
    state.queue = [];
    els.fileInput.value = '';
    hideError();
    hideSmartBanner();
    els.scanWarnBanner.hidden = true;
    setView('empty');
  }

  /* =========================================================================
     ADDING & VALIDATING FILES (WITH SMART AUTO-DETECT)
     ========================================================================= */
  function handleIncomingFiles(fileList) {
    if (!fileList || fileList.length === 0) return;
    if (state.view === 'processing') return;

    if (state.view === 'result') {
      state.queue = [];
      els.scanWarnBanner.hidden = true;
      clearCleanupTimer();
    }

    hideError();
    const files = Array.from(fileList);
    let firstError = null;
    let hitQueueLimit = false;

    for (const file of files) {
      if (state.queue.length >= Converter.MAX_QUEUE_FILES) {
        hitQueueLimit = true;
        break;
      }

      const check = Converter.validateFile(file);
      if (!check.valid) {
        if (!firstError) firstError = check;
        continue;
      }

      const isDuplicate = state.queue.some(
        (item) =>
          item.file.name === file.name &&
          item.file.size === file.size &&
          item.file.lastModified === file.lastModified
      );
      if (isDuplicate) continue;

      state.queue.push({
        id: `f_${idCounter++}`,
        file,
        direction: check.direction,
        status: 'waiting',
        progress: 0,
        result: null,
        error: null,
        downloaded: false,
      });
    }

    if (hitQueueLimit) {
      showError('QUEUE_LIMIT');
    } else if (firstError) {
      showError(firstError.code, firstError.fileName);
    }

    if (state.queue.length === 0) {
      setView('empty');
      return;
    }

    // Smart Auto-Detect feedback
    const allDirsInQueue = new Set(state.queue.map((i) => i.direction));
    if (allDirsInQueue.size > 1) {
      showSmartBanner(
        '💡 Bạn đang chọn cả file PDF và Word — hệ thống sẽ tự chuyển đổi đúng chiều cho từng file!'
      );
    } else {
      const onlyDir = Array.from(allDirsInQueue)[0];
      if (onlyDir && onlyDir !== state.mode) {
        setMode(onlyDir);
        if (onlyDir === 'word-to-pdf') {
          showSmartBanner('💡 Đã nhận diện file Word — hệ thống sẽ tự chuyển sang PDF cho bạn.');
        } else {
          showSmartBanner('💡 Đã nhận diện file PDF — hệ thống sẽ tự chuyển sang Word cho bạn.');
        }
      }
    }

    renderQueue();
    setView('queue');
    els.fileInput.value = '';
  }

  function renderQueue() {
    const count = state.queue.length;
    els.queueTitle.textContent = `Danh sách chờ chuyển đổi (${count} file)`;
    els.startConvertBtn.textContent =
      count > 1 ? `CHUYỂN ĐỔI TẤT CẢ (${count} FILE)` : 'BẮT ĐẦU CHUYỂN ĐỔI';

    els.queueList.innerHTML = state.queue
      .map((item) => {
        const isPdf = item.direction === 'pdf-to-word';
        const extLabel = isPdf ? 'PDF' : 'WORD';
        const extClass = isPdf ? 'file-ext-pill--pdf' : 'file-ext-pill--word';
        const dirText = isPdf ? 'PDF → Word' : 'Word → PDF';
        const dirClass = isPdf ? 'dir-badge--pdf' : 'dir-badge--word';
        return `
          <li class="file-row" data-file-id="${item.id}">
            <div class="file-row-left">
              <span class="file-ext-pill ${extClass}">${extLabel}</span>
              <div class="file-meta">
                <span class="file-name" title="${escapeHtml(item.file.name)}">${escapeHtml(item.file.name)}</span>
                <div class="file-sub">
                  <span>${Converter.formatFileSize(item.file.size)}</span>
                  <span class="dir-badge ${dirClass}">${dirText}</span>
                </div>
              </div>
            </div>
            <button type="button" class="remove-file-btn" data-remove-id="${item.id}" title="Bỏ file này" aria-label="Bỏ file ${escapeHtml(item.file.name)}">×</button>
          </li>
        `;
      })
      .join('');
  }

  /* =========================================================================
     CONVERSION EXECUTION (CONCURRENT SERVER QUEUE OR CLIENT FALLBACK)
     ========================================================================= */
  function getStageLabel(percent) {
    if (percent <= 35) return 'Đang tải file lên hệ thống...';
    if (percent <= 88) return 'Đang tái tạo bố cục, hình ảnh, bảng & màu chữ...';
    return 'Đang hoàn thiện file để bạn tải về...';
  }

  function renderProcessingList() {
    els.processingList.innerHTML = state.queue
      .map((item) => {
        const isPdf = item.direction === 'pdf-to-word';
        const extLabel = isPdf ? 'PDF' : 'WORD';
        const extClass = isPdf ? 'file-ext-pill--pdf' : 'file-ext-pill--word';

        let pillClass = 'file-status-pill--waiting';
        let statusText = 'Đang chờ...';
        if (item.status === 'processing') {
          pillClass = 'file-status-pill--active';
          statusText = `Đang xử lý... ${item.progress}%`;
        } else if (item.status === 'done') {
          pillClass = 'file-status-pill--done';
          statusText = '✓ Hoàn tất';
        } else if (item.status === 'error') {
          pillClass = 'file-status-pill--error';
          statusText = 'Không thể chuyển';
        }

        return `
          <li class="file-row">
            <div class="file-row-left">
              <span class="file-ext-pill ${extClass}">${extLabel}</span>
              <div class="file-meta">
                <span class="file-name">${escapeHtml(item.file.name)}</span>
                <div class="file-sub">
                  <span>${Converter.formatFileSize(item.file.size)}</span>
                </div>
              </div>
            </div>
            <span class="file-status-pill ${pillClass}">${statusText}</span>
          </li>
        `;
      })
      .join('');
  }

  function updateOverallProgress(liveStage = '') {
    const total = state.queue.length;
    const completedCount = state.queue.filter(
      (i) => i.status === 'done' || i.status === 'error'
    ).length;
    const sumPct = state.queue.reduce((acc, item) => {
      if (item.status === 'done' || item.status === 'error') return acc + 100;
      return acc + (item.progress || 0);
    }, 0);
    const overall = Math.min(100, Math.round(sumPct / Math.max(total, 1)));

    els.overallProgressBar.style.width = `${overall}%`;
    els.overallProgressPct.textContent = `${overall}%`;
    els.overallProgressAria.setAttribute('aria-valuenow', String(overall));
    els.processingStage.textContent = liveStage || getStageLabel(overall);

    if (total === 1) {
      els.processingTitle.textContent = 'Đang chuyển đổi file của bạn...';
    } else {
      const displayIdx = Math.min(completedCount + 1, total);
      els.processingTitle.textContent = `Đang chuyển đổi ${displayIdx} / ${total} file...`;
    }
  }

  async function processSingleItem(item, signal) {
    item.status = 'processing';
    item.progress = 6;
    updateOverallProgress();
    renderProcessingList();

    const onProgress = (pct, liveStage) => {
      if (signal.aborted) return;
      item.progress = pct;
      if (liveStage) {
        item.stage = liveStage;
      }
      updateOverallProgress(liveStage);
      renderProcessingList();
    };

    try {
      let result;
      if (state.backend.available) {
        result = await convertViaServer(item, onProgress, signal);
      } else {
        result =
          item.direction === 'pdf-to-word'
            ? await Converter.convertPdfToWord(item.file, onProgress, signal)
            : await Converter.convertWordToPdf(item.file, onProgress, signal);
      }
      if (signal.aborted) return;
      item.status = 'done';
      item.progress = 100;
      item.result = result;
    } catch (err) {
      if (signal.aborted || (err && err.code === 'ABORTED')) return;
      item.status = 'error';
      item.progress = 100;
      item.error = {
        code: (err && err.code) || 'CORRUPTED_FILE',
        message: (err && err.message) || 'Không thể chuyển đổi file này.',
      };
    }

    updateOverallProgress();
    renderProcessingList();
  }

  async function startBatchConversion() {
    if (state.queue.length === 0) return;

    hideError();
    hideSmartBanner();
    els.scanWarnBanner.hidden = true;

    // Re-check backend quickly if not yet detected
    if (!state.backend.available) {
      await detectBackendServer();
    }

    state.abortController = new AbortController();
    const signal = state.abortController.signal;

    state.queue.forEach((item) => {
      item.status = 'waiting';
      item.progress = 0;
      item.result = null;
      item.error = null;
      item.downloaded = false;
    });

    setView('processing');
    updateOverallProgress();
    renderProcessingList();

    // Run concurrently on server (up to 2 parallel), or sequentially in browser-only fallback
    const concurrency = state.backend.available ? MAX_CONCURRENT_SERVER_JOBS : 1;
    let nextIndex = 0;

    async function workerLoop() {
      while (nextIndex < state.queue.length && !signal.aborted) {
        const idx = nextIndex++;
        await processSingleItem(state.queue[idx], signal);
      }
    }

    const workers = Array.from({ length: Math.min(concurrency, state.queue.length) }, () => workerLoop());
    await Promise.all(workers);

    if (signal.aborted) {
      state.queue.forEach((item) => {
        item.status = 'waiting';
        item.progress = 0;
      });
      renderQueue();
      setView('queue');
      return;
    }

    state.abortController = null;

    const anyOcrUsed = state.queue.some((i) => i.result && i.result.ocrUsed);
    const anyScannedWithoutOcr = state.queue.some(
      (i) => i.result && i.result.isScanned && !i.result.ocrUsed
    );
    if (anyOcrUsed) {
      showSmartBanner(
        '✨ Đã tự động chạy nhận diện OCR tiếng Việt (PDFium + PaddleOCR + VietOCR) cho file ảnh scan — bạn có thể sửa chữ trực tiếp trong Word!'
      );
    } else if (anyScannedWithoutOcr) {
      els.scanWarnBanner.hidden = false;
    }

    renderResults();
    setView('result');

    clearCleanupTimer();
    state.cleanupTimer = setTimeout(() => {
      resetAll();
      showSmartBanner('🔒 Các file trước đó đã được tự động xóa sau 30 phút để bảo vệ quyền riêng tư của bạn.');
    }, AUTO_CLEANUP_MS);
  }

  /* =========================================================================
     RESULTS & DOWNLOADS (DIRECT SERVER DOWNLOAD + SERVER ZIP + FALLBACK)
     ========================================================================= */
  function getFriendlyItemError(err) {
    if (!err) return 'Không đọc được file này.';
    if (err.code === 'PASSWORD_PROTECTED') {
      return 'File đang có mật khẩu — vui lòng gỡ mật khẩu trước khi chuyển.';
    }
    if (err.code === 'NETWORK_ERROR') {
      return 'Mất kết nối tới máy chủ xử lý file.';
    }
    if (err.code === 'SERVER_BUSY') {
      return 'Quá thời gian xử lý file — vui lòng thử lại.';
    }
    return 'File bị lỗi hoặc không có nội dung để chuyển đổi.';
  }

  function formatMetaLine(res) {
    const parts = [Converter.formatFileSize(res.size), `${res.pageCount} trang`];
    if (res.elapsedMs) {
      parts.push(`${(res.elapsedMs / 1000).toFixed(1)} giây`);
    }
    if (res.engineUsed) {
      parts.push(res.engineUsed);
    }
    return parts.join(' • ');
  }

  function triggerItemDownload(item) {
    if (!item || !item.result) return;
    if (item.result.downloadUrl) {
      const a = document.createElement('a');
      a.href = item.result.downloadUrl;
      a.download = item.result.fileName;
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      setTimeout(() => document.body.removeChild(a), 500);
    } else if (item.result.blob) {
      Converter.triggerBrowserDownload(item.result.blob, item.result.fileName);
    }
    item.downloaded = true;
  }

  function renderResults() {
    const total = state.queue.length;
    const succeeded = state.queue.filter((i) => i.status === 'done' && i.result);
    const failed = state.queue.filter((i) => i.status === 'error');

    if (succeeded.length === 0) {
      const firstFail = failed[0];
      showError(
        (firstFail && firstFail.error && firstFail.error.code) || 'CORRUPTED_FILE',
        firstFail ? firstFail.file.name : ''
      );
      els.resultTitle.textContent = 'Không thể chuyển đổi file';
      els.singleResultBox.hidden = true;
      els.multiResultBox.hidden = true;
      return;
    }

    if (total === 1 && succeeded.length === 1) {
      const item = succeeded[0];
      const outExt = item.direction === 'pdf-to-word' ? 'DOCX' : 'PDF';
      els.resultTitle.textContent = 'Chuyển đổi thành công!';
      els.singleResultExt.textContent = outExt;
      els.singleResultExt.className = `file-ext-pill ${
        outExt === 'DOCX' ? 'file-ext-pill--word' : 'file-ext-pill--pdf'
      }`;
      els.singleResultName.textContent = item.result.fileName;
      els.singleResultSize.textContent = formatMetaLine(item.result);

      els.singleResultBox.hidden = false;
      els.multiResultBox.hidden = true;
    } else {
      if (failed.length === 0) {
        els.resultTitle.textContent = `Đã chuyển đổi xong ${succeeded.length}/${total} file!`;
      } else {
        els.resultTitle.textContent = `Đã xong ${succeeded.length}/${total} file (${failed.length} file không thể chuyển đổi)`;
      }

      els.singleResultBox.hidden = true;
      els.multiResultBox.hidden = false;
      els.downloadAllZipBtn.hidden = succeeded.length < 2;

      els.resultList.innerHTML = state.queue
        .map((item) => {
          if (item.status === 'done' && item.result) {
            const outExt = item.direction === 'pdf-to-word' ? 'DOCX' : 'PDF';
            const extClass = outExt === 'DOCX' ? 'file-ext-pill--word' : 'file-ext-pill--pdf';
            const btnLabel = item.downloaded ? '✓ Đã tải' : 'Tải về';
            const btnClass = item.downloaded ? 'pill-btn--outline' : 'pill-btn--green';
            return `
              <li class="file-row">
                <div class="file-row-left">
                  <span class="file-ext-pill ${extClass}">${outExt}</span>
                  <div class="file-meta">
                    <span class="file-name" title="${escapeHtml(item.result.fileName)}">${escapeHtml(item.result.fileName)}</span>
                    <div class="file-sub">
                      <span>${escapeHtml(formatMetaLine(item.result))}</span>
                    </div>
                  </div>
                </div>
                <button type="button" class="pill-btn pill-btn--sm ${btnClass}" data-download-id="${item.id}">
                  ${btnLabel}
                </button>
              </li>
            `;
          }

          return `
            <li class="file-row">
              <div class="file-row-left">
                <span class="file-ext-pill file-ext-pill--pdf">LỖI</span>
                <div class="file-meta">
                  <span class="file-name">${escapeHtml(item.file.name)}</span>
                  <div class="file-sub">
                    <span style="color:#C62828;font-weight:600">${escapeHtml(getFriendlyItemError(item.error))}</span>
                  </div>
                </div>
              </div>
            </li>
          `;
        })
        .join('');
    }
  }

  /* =========================================================================
     EVENT LISTENERS
     ========================================================================= */
  els.modeButtons.forEach((btn) => {
    btn.addEventListener('click', () => {
      const targetMode = btn.getAttribute('data-switch-mode');
      setMode(targetMode);
      if (window.scrollY > 180) {
        els.converterCard.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    });
  });

  els.enginePills.forEach((pill) => {
    pill.addEventListener('click', () => {
      const eng = pill.getAttribute('data-engine');
      state.selectedEngine = eng;
      els.enginePills.forEach((p) => {
        const active = p === pill;
        p.classList.toggle('is-active', active);
        p.setAttribute('aria-checked', String(active));
      });
    });
  });

  els.brandReset.addEventListener('click', (e) => {
    if (state.view !== 'empty') {
      e.preventDefault();
      resetAll();
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }
  });

  els.chooseFileBtn.addEventListener('click', (e) => {
    e.stopPropagation();
    els.fileInput.click();
  });

  els.dropzone.addEventListener('click', () => {
    els.fileInput.click();
  });

  els.dropzone.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      els.fileInput.click();
    }
  });

  els.addMoreBtn.addEventListener('click', () => {
    els.fileInput.click();
  });

  els.fileInput.addEventListener('change', (e) => {
    handleIncomingFiles(e.target.files);
  });

  function bindDragEvents(zoneEl) {
    ['dragenter', 'dragover'].forEach((evt) => {
      zoneEl.addEventListener(evt, (e) => {
        e.preventDefault();
        e.stopPropagation();
        zoneEl.classList.add('is-dragover');
      });
    });

    ['dragleave', 'drop'].forEach((evt) => {
      zoneEl.addEventListener(evt, (e) => {
        e.preventDefault();
        e.stopPropagation();
        zoneEl.classList.remove('is-dragover');
      });
    });

    zoneEl.addEventListener('drop', (e) => {
      const dt = e.dataTransfer;
      if (dt && dt.files && dt.files.length > 0) {
        handleIncomingFiles(dt.files);
      }
    });
  }

  bindDragEvents(els.dropzone);
  bindDragEvents(els.queueDropArea);

  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => e.preventDefault());

  els.queueList.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-remove-id]');
    if (!btn) return;
    const id = btn.getAttribute('data-remove-id');
    state.queue = state.queue.filter((item) => item.id !== id);
    if (state.queue.length === 0) {
      resetAll();
    } else {
      renderQueue();
    }
  });

  els.clearQueueBtn.addEventListener('click', resetAll);
  els.startConvertBtn.addEventListener('click', startBatchConversion);
  els.cancelConvertBtn.addEventListener('click', abortActiveJobs);

  els.closeSmartBanner.addEventListener('click', hideSmartBanner);
  els.errorActionBtn.addEventListener('click', hideError);
  els.dismissScanWarn.addEventListener('click', () => {
    els.scanWarnBanner.hidden = true;
  });

  els.singleDownloadBtn.addEventListener('click', () => {
    const item = state.queue.find((i) => i.status === 'done' && i.result);
    triggerItemDownload(item);
  });

  els.resultList.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-download-id]');
    if (!btn) return;
    const id = btn.getAttribute('data-download-id');
    const item = state.queue.find((i) => i.id === id);
    triggerItemDownload(item);
    renderResults();
  });

  els.downloadAllZipBtn.addEventListener('click', async () => {
    const succeeded = state.queue.filter((i) => i.status === 'done' && i.result);
    if (succeeded.length === 0) return;

    const btn = els.downloadAllZipBtn;
    const origHtml = btn.innerHTML;
    btn.disabled = true;
    btn.textContent = 'Đang nén file .ZIP...';

    try {
      const serverJobIds = succeeded.map((i) => i.result.jobId).filter(Boolean);
      if (state.backend.available && serverJobIds.length === succeeded.length) {
        const res = await fetch(`${state.backend.baseUrl}/api/zip`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ jobIds: serverJobIds }),
        });
        if (!res.ok) throw new Error('ZIP failed');
        const zipBlob = await res.blob();
        Converter.triggerBrowserDownload(zipBlob, 'Pdf-to-Word-Ket-Qua.zip');
      } else {
        const zipBlob = await Converter.createZipFromResults(succeeded.map((i) => i.result));
        Converter.triggerBrowserDownload(zipBlob, 'Pdf-to-Word-Ket-Qua.zip');
      }
    } catch (_) {
      showError('NETWORK_ERROR');
    } finally {
      btn.disabled = false;
      btn.innerHTML = origHtml;
    }
  });

  els.convertAnotherBtn.addEventListener('click', () => {
    resetAll();
    els.converterCard.scrollIntoView({ behavior: 'smooth', block: 'center' });
  });

  /* =========================================================================
     MODALS (PRIVACY & FEEDBACK)
     ========================================================================= */
  function openModal(modalEl) {
    modalEl.hidden = false;
    document.body.style.overflow = 'hidden';
  }

  function closeModal(modalEl) {
    modalEl.hidden = true;
    document.body.style.overflow = '';
  }

  els.openPrivacyModal.addEventListener('click', () => openModal(els.privacyModal));
  els.openFeedbackModal.addEventListener('click', () => {
    els.feedbackSuccess.hidden = true;
    els.feedbackForm.reset();
    openModal(els.feedbackModal);
  });

  document.querySelectorAll('[data-close-modal]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const modalId = btn.getAttribute('data-close-modal');
      const modal = document.getElementById(modalId);
      if (modal) closeModal(modal);
    });
  });

  [els.privacyModal, els.feedbackModal].forEach((backdrop) => {
    backdrop.addEventListener('click', (e) => {
      if (e.target === backdrop) closeModal(backdrop);
    });
  });

  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      if (!els.privacyModal.hidden) closeModal(els.privacyModal);
      if (!els.feedbackModal.hidden) closeModal(els.feedbackModal);
    }
  });

  els.feedbackForm.addEventListener('submit', (e) => {
    e.preventDefault();
    const msg = els.feedbackMessage.value.trim();
    if (!msg) return;
    els.feedbackSuccess.hidden = false;
    els.feedbackMessage.value = '';
    els.feedbackEmail.value = '';
  });

  // Init
  setMode('pdf-to-word');
  setView('empty');
  detectBackendServer();
})();

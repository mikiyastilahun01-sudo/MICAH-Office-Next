/**
 * MICAH Office Next — Unlimited Native PDF Reader, Converters & Pro Tools Module
 * Connects to PdfNativeBridge (Android PdfRenderer on dedicated background thread)
 * and offline pdf-lib (lossless Merge, Split, Highlight, Pen, Underline & E-Signature).
 * Supports 1,000+ pages & 100MB+ files via IntersectionObserver lazy rendering,
 * bounded in-memory page eviction, lazy thumbnails, streaming print, and bilingual OCR.
 */
(function (global) {
  'use strict';

  // Register PDF Reader & Pro Tools bilingual strings
  if (global.MicahI18n && typeof global.MicahI18n.extendDictionary === 'function') {
    global.MicahI18n.extendDictionary(
      {
        'pdf.noFileMeta': '1,000+ Page Native Engine',
        'pdf.tools': 'Tools',
        'pdf.nightMode': 'Night',
        'pdf.emptyTitle': 'Universal Native PDF Reader',
        'pdf.emptyDesc': 'Open 1,000+ page & 100MB+ PDFs smoothly with lazy rendering, Merge/Split, Highlight/Sign, streaming print, and bilingual offline OCR.',
        'pdf.openPdfBtn': 'Open PDF File',
        'pdf.pagesTitle': 'Pages',
        'pdf.toolsTitle': 'PDF Tools & Converters',
        'pdf.ocrGroupTitle': 'PDF to Word (Offline OCR)',
        'pdf.ocrGroupDesc': 'Extract Amharic/English text from PDF pages offline and open directly in Word Studio.',
        'pdf.ocrLangLabel': 'OCR Language:',
        'pdf.ocrEthiopicMissing': '(EN only)',
        'pdf.fromPage': 'From',
        'pdf.toPage': 'To',
        'pdf.ocrCurrent': 'Current Page → Word',
        'pdf.ocrRange': 'Range → Word',
        'pdf.imgGroupTitle': 'Export Current Page as Image',
        'pdf.savePageImg': 'Save JPG',
        'pdf.sharePageImg': 'Share JPG',
        'pdf.quickActions': 'Document Actions',
        'pdf.proGroupTitle': 'PDF Pro Tools (Offline Vector)',
        'pdf.proAnnotateBtn': '✎ Highlight / Draw / Sign',
        'pdf.proMergeBtn': 'Merge PDFs',
        'pdf.proSplitBtn': 'Split Pages',
        'pdf.mergeTitle': 'Merge PDFs (Lossless)',
        'pdf.mergeAddBtn': '+ Add PDF',
        'pdf.mergeSaveBtn': 'Merge & Save PDF',
        'pdf.mergeShareBtn': 'Merge & Share',
        'pdf.annotTitle': 'Annotate & Sign Page',
        'pdf.toolHighlight': 'Highlight',
        'pdf.toolPen': 'Pen',
        'pdf.toolUnderline': 'Underline',
        'pdf.toolSign': 'E-Sign',
        'pdf.sigPadTitle': 'Draw Your Signature',
        'pdf.sigClear': 'Clear',
        'pdf.sigUse': 'Place on Page'
      },
      {
        'pdf.noFileMeta': '1,000+ ገጽ ፈጣን አንባቢ',
        'pdf.tools': 'መሣሪያዎች',
        'pdf.nightMode': 'የማታ ዕይታ',
        'pdf.emptyTitle': 'ሁለገብ የPDF አንባቢ',
        'pdf.emptyDesc': '1,000+ ገጽ እና 100MB+ PDF ፋይሎችን በፍጥነት ይክፈቱ፣ ያጣምሩ/ይከፋፍሉ፣ ይፈርሙ እና ያለ ኢንተርኔት ወደ Word ይቀይሩ።',
        'pdf.openPdfBtn': 'የPDF ፋይል ክፈት',
        'pdf.pagesTitle': 'ገጾች',
        'pdf.toolsTitle': 'የPDF መሣሪያዎች እና መቀየሪያዎች',
        'pdf.ocrGroupTitle': 'PDF ወደ Word (Offline OCR)',
        'pdf.ocrGroupDesc': 'ከPDF ገጾች አማርኛ/እንግሊዝኛ ጽሑፍ ያለ ኢንተርኔት አውጥቶ በቀጥታ ወደ Word ስቱዲዮ ይልካል።',
        'pdf.ocrLangLabel': 'የOCR ቋንቋ፦',
        'pdf.ocrEthiopicMissing': '(EN ብቻ)',
        'pdf.fromPage': 'ከገጽ',
        'pdf.toPage': 'እስከ ገጽ',
        'pdf.ocrCurrent': 'የአሁኑ ገጽ → Word',
        'pdf.ocrRange': 'ክልል → Word',
        'pdf.imgGroupTitle': 'የአሁኑን ገጽ እንደ ምስል ላክ',
        'pdf.savePageImg': 'JPG አስቀምጥ',
        'pdf.sharePageImg': 'JPG አጋራ',
        'pdf.quickActions': 'የሰነድ ተግባራት',
        'pdf.proGroupTitle': 'የPDF ፕሮ መሣሪያዎች (Offline)',
        'pdf.proAnnotateBtn': '✎ ምልክት / ፊርማ (Sign)',
        'pdf.proMergeBtn': 'PDF አጣምር (Merge)',
        'pdf.proSplitBtn': 'ገጾች ክፈል (Split)',
        'pdf.mergeTitle': 'PDF ማጣመሪያ (Merge)',
        'pdf.mergeAddBtn': '+ PDF ጨምር',
        'pdf.mergeSaveBtn': 'አጣምር እና አስቀምጥ',
        'pdf.mergeShareBtn': 'አጣምር እና አጋራ',
        'pdf.annotTitle': 'ማስታወሻ እና ፊርማ',
        'pdf.toolHighlight': 'አድምቅ',
        'pdf.toolPen': 'ብዕር',
        'pdf.toolUnderline': 'አስምር',
        'pdf.toolSign': 'ፊርማ',
        'pdf.sigPadTitle': 'ፊርማዎን ይሳሉ',
        'pdf.sigClear': 'አጽዳ',
        'pdf.sigUse': 'በገጹ ላይ አስቀምጥ'
      }
    );
  }

  const MAX_RENDERED_PAGES_IN_DOM = 14;
  const MAX_RENDERED_THUMBS_IN_DOM = 36;
  const MAX_PDFLIB_FILE_BYTES = 45 * 1024 * 1024; // Protect WebView heap on huge PDFs
  const SAVED_SIGNATURE_KEY = 'micah_pdf_saved_sig_v1';

  let pdfLibLoadPromise = null;

  let rootEl = null;
  let docSession = null; // { docId, uri, fileName, fileSize, pageCount, aspectRatio }
  let currentPage = 1;
  let zoomLevel = 1.0;
  let nightMode = false;

  // Shared OCR Language State
  let currentOcrLang = 'amh+eng';
  let ocrCaps = { ethiopicReady: true };
  let ocrInProgress = false;

  // Virtualized Rendering State
  let pageObserver = null;
  let thumbObserver = null;
  const renderedPages = new Map();
  const renderingPages = new Set();
  const renderedThumbs = new Map();
  const renderingThumbs = new Set();

  let scrollSyncTimer = null;
  let resizeHandler = null;
  let ocrProgressUnsub = null;

  // PDF Pro Tools State (Merge Queue + Annotate/Sign Studio)
  let mergeQueue = []; // [{ id, uri, name, size }]
  let annotState = {
    open: false,
    pageIndex: 0,
    tool: 'highlight', // 'highlight' | 'pen' | 'underline'
    color: '#FACC15',
    size: 24,
    bgImg: null,
    naturalW: 0,
    naturalH: 0,
    strokes: [], // [{ tool, color, width, points:[{x,y}] }]
    activeStroke: null,
    signatures: [], // [{ id, dataUrl, img, x, y, w, h }] (normalized 0..1)
    selectedSigId: null,
    sigDrag: null
  };
  let sigPadState = {
    open: false,
    color: '#06142B',
    drawing: false,
    hasInk: false
  };

  const $ = (id) => (rootEl ? rootEl.querySelector(`#${id}`) : null);

  function t(key, fallback) {
    if (global.MicahI18n && typeof global.MicahI18n.t === 'function') {
      const val = global.MicahI18n.t(key);
      if (val && val !== key) return val;
    }
    return fallback;
  }

  function yieldFrame() {
    return new Promise((resolve) => setTimeout(resolve, 0));
  }

  function resolveAssetUrl(relPath) {
    try {
      return new URL(relPath, global.location.href).href;
    } catch (_) {
      return relPath;
    }
  }

  function ensurePdfLib() {
    if (global.PDFLib && global.PDFLib.PDFDocument) {
      return Promise.resolve(global.PDFLib);
    }
    if (pdfLibLoadPromise) return pdfLibLoadPromise;

    pdfLibLoadPromise = new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = resolveAssetUrl('vendor/pdf-lib/pdf-lib.min.js');
      s.async = false;
      s.onload = () => {
        if (global.PDFLib && global.PDFLib.PDFDocument) {
          resolve(global.PDFLib);
        } else {
          pdfLibLoadPromise = null;
          reject(new Error('pdf-lib engine failed to initialize'));
        }
      };
      s.onerror = () => {
        pdfLibLoadPromise = null;
        reject(new Error('Unable to load offline pdf-lib engine'));
      };
      document.head.appendChild(s);
    });
    return pdfLibLoadPromise;
  }

  function loadImageEl(src) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => reject(new Error('Failed to decode image'));
      img.src = src;
    });
  }

  // =========================================================================
  // Shared Bilingual OCR Language Selector & Phase 2.1 Dynamic Styles/UI
  // =========================================================================

  function normalizeOcrLang(lang) {
    const clean = String(lang || '').trim().toLowerCase();
    if (clean === 'amh' || clean === 'am' || clean === 'ethiopic') return 'amh';
    if (clean === 'eng' || clean === 'en') return 'eng';
    return 'amh+eng';
  }

  function langLabel(lang) {
    const norm = normalizeOcrLang(lang);
    if (norm === 'amh') return 'አማ';
    if (norm === 'eng') return 'EN';
    return 'EN+አማ';
  }

  function syncOcrLanguageFromNative() {
    try {
      const scanApi = global.MicahBridge && global.MicahBridge.scan;
      if (scanApi && typeof scanApi.getOcrCapabilities === 'function') {
        const caps = scanApi.getOcrCapabilities();
        if (caps) {
          currentOcrLang = normalizeOcrLang(caps.language || currentOcrLang);
          ocrCaps = { ethiopicReady: Boolean(caps.ethiopicReady) };
          return;
        }
      }
      if (scanApi && typeof scanApi.getOcrLanguage === 'function') {
        currentOcrLang = normalizeOcrLang(scanApi.getOcrLanguage());
      }
    } catch (_) {
      currentOcrLang = 'amh+eng';
    }
  }

  function setOcrLanguage(lang) {
    currentOcrLang = normalizeOcrLang(lang);
    try {
      const scanApi = global.MicahBridge && global.MicahBridge.scan;
      if (scanApi && typeof scanApi.setOcrLanguage === 'function') {
        scanApi.setOcrLanguage(currentOcrLang);
      }
    } catch (_) {
      // Ignore on older APK builds
    }
    syncOcrLangPillsUI();
  }

  function syncOcrLangPillsUI() {
    if (!rootEl) return;
    rootEl.querySelectorAll('[data-pdf-ocr-lang]').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-pdf-ocr-lang') === currentOcrLang);
    });
    const lbl = $('pdf-ocr-lang-label');
    if (lbl) {
      const suffix = ocrCaps.ethiopicReady ? '' : ` ${t('pdf.ocrEthiopicMissing', '(EN only)')}`;
      lbl.textContent = `${t('pdf.ocrLangLabel', 'OCR Language:')}${suffix}`;
    }
  }

  function injectPdfProStylesOnce() {
    if (document.getElementById('micah-pdf-pro-css')) return;
    const style = document.createElement('style');
    style.id = 'micah-pdf-pro-css';
    style.textContent = `
      .pdf-ocr-lang-bar {
        display: flex; align-items: center; justify-content: space-between; gap: 8px;
        padding: 7px 10px; margin: 6px 0 8px 0; border-radius: 10px;
        background: #0C2144; border: 1px solid rgba(0, 200, 240, 0.28);
        font-size: 12px; color: #91A5BD; flex-wrap: wrap;
      }
      .pdf-ocr-lang-group { display: flex; align-items: center; gap: 6px; }
      .pdf-lang-pill {
        border: 1px solid rgba(145, 165, 189, 0.4); background: #06142B; color: #F5FAFF;
        border-radius: 999px; padding: 4px 11px; font-size: 11px; font-weight: 600; cursor: pointer;
      }
      .pdf-lang-pill.active { background: #00C8F0; border-color: #00C8F0; color: #06142B; }

      .pdf-pro-section {
        margin: 10px 0 12px 0; padding: 10px; border-radius: 12px;
        background: rgba(12, 33, 68, 0.85); border: 1px solid rgba(0, 200, 240, 0.32);
      }
      .pdf-pro-title {
        font-size: 12px; font-weight: 700; color: #00C8F0; margin-bottom: 8px;
        text-transform: uppercase; letter-spacing: 0.4px;
      }
      .pdf-pro-row { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; margin-bottom: 8px; }
      .pdf-pro-row:last-child { margin-bottom: 0; }
      .pdf-pro-btn {
        flex: 1 1 auto; border: 1px solid rgba(0, 200, 240, 0.45); background: #06142B;
        color: #F5FAFF; border-radius: 9px; padding: 8px 10px; font-size: 12px; font-weight: 600; cursor: pointer;
      }
      .pdf-pro-btn.primary { background: #168BFF; border-color: #168BFF; color: #F5FAFF; }
      .pdf-pro-btn.lime { background: #96FF00; border-color: #96FF00; color: #06142B; font-weight: 700; }
      .pdf-pro-num {
        width: 56px; padding: 6px; border-radius: 8px; border: 1px solid rgba(145, 165, 189, 0.4);
        background: #06142B; color: #F5FAFF; font-size: 12px; text-align: center;
      }
      .pdf-toolbar-sign-btn {
        border: 1px solid #96FF00; background: rgba(150, 255, 0, 0.14); color: #96FF00;
        border-radius: 8px; padding: 4px 9px; font-size: 11px; font-weight: 700; cursor: pointer;
        white-space: nowrap;
      }

      /* Merge Queue Modal & Annotate Studio Overlay */
      .pdf-pro-overlay {
        position: fixed; inset: 0; z-index: 900; background: rgba(4, 12, 28, 0.86);
        display: flex; align-items: center; justify-content: center; padding: 14px;
      }
      .pdf-pro-overlay.hidden { display: none !important; }
      .pdf-pro-card {
        width: 100%; max-width: 440px; max-height: 86vh; overflow: hidden;
        background: #0C2144; border: 1px solid rgba(0, 200, 240, 0.35); border-radius: 16px;
        display: flex; flex-direction: column; color: #F5FAFF;
      }
      .pdf-pro-card-hdr {
        display: flex; align-items: center; justify-content: space-between;
        padding: 12px 14px; border-bottom: 1px solid rgba(145, 165, 189, 0.2); font-weight: 700;
      }
      .pdf-pro-close {
        background: transparent; border: none; color: #91A5BD; font-size: 20px; cursor: pointer; padding: 2px 6px;
      }
      .pdf-merge-list {
        flex: 1 1 auto; overflow-y: auto; padding: 10px 14px; display: flex; flex-direction: column; gap: 8px;
      }
      .pdf-merge-item {
        display: flex; align-items: center; gap: 8px; padding: 8px 10px;
        background: #06142B; border: 1px solid rgba(145, 165, 189, 0.25); border-radius: 10px;
      }
      .pdf-merge-meta { flex: 1 1 auto; min-width: 0; }
      .pdf-merge-name { font-size: 13px; font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
      .pdf-merge-sub { font-size: 11px; color: #91A5BD; }
      .pdf-merge-mini {
        border: 1px solid rgba(145, 165, 189, 0.35); background: #0C2144; color: #F5FAFF;
        border-radius: 6px; padding: 4px 7px; font-size: 11px; cursor: pointer;
      }
      .pdf-pro-card-ftr {
        padding: 10px 14px; border-top: 1px solid rgba(145, 165, 189, 0.2);
        display: flex; gap: 8px; flex-wrap: wrap;
      }

      /* Fullscreen Annotate & Sign Studio */
      .pdf-annot-overlay {
        position: fixed; inset: 0; z-index: 950; background: #06142B; color: #F5FAFF;
        display: flex; flex-direction: column;
      }
      .pdf-annot-overlay.hidden { display: none !important; }
      .pdf-annot-hdr {
        display: flex; align-items: center; justify-content: space-between; gap: 8px;
        padding: 10px 12px; background: #0C2144; border-bottom: 1px solid rgba(0, 200, 240, 0.25);
      }
      .pdf-annot-stage {
        flex: 1 1 auto; overflow: auto; display: flex; align-items: center; justify-content: center;
        padding: 12px; position: relative; background: #040D1E; touch-action: none;
      }
      .pdf-annot-canvas-wrap {
        position: relative; box-shadow: 0 8px 26px rgba(0,0,0,0.55); background: #FFFFFF;
      }
      .pdf-annot-canvas-wrap canvas { display: block; touch-action: none; }
      .pdf-annot-bar {
        display: flex; flex-direction: column; gap: 8px; padding: 10px 12px;
        background: #0C2144; border-top: 1px solid rgba(0, 200, 240, 0.25);
      }
      .pdf-annot-tools { display: flex; align-items: center; gap: 6px; overflow-x: auto; }
      .pdf-annot-tool {
        border: 1px solid rgba(145, 165, 189, 0.4); background: #06142B; color: #F5FAFF;
        border-radius: 9px; padding: 6px 10px; font-size: 12px; font-weight: 600; white-space: nowrap; cursor: pointer;
      }
      .pdf-annot-tool.active { background: #00C8F0; border-color: #00C8F0; color: #06142B; }
      .pdf-annot-colors { display: flex; align-items: center; gap: 8px; }
      .pdf-swatch {
        width: 24px; height: 24px; border-radius: 50%; border: 2px solid rgba(255,255,255,0.4); cursor: pointer;
      }
      .pdf-swatch.active { border-color: #96FF00; transform: scale(1.16); }
      .pdf-sig-canvas {
        width: 100%; height: 210px; background: #FFFFFF; border-radius: 10px; touch-action: none; display: block;
      }
    `;
    document.head.appendChild(style);
  }
  function findOcrInsertPoint() {
    const fromEl = $('pdf-ocr-from');
    const curBtn = $('pdf-act-ocr-current');
    const modal = $('pdf-tools-modal');
    if (!fromEl || !modal) return null;

    if (curBtn) {
      let group = fromEl.parentElement;
      while (group && group !== modal && !group.contains(curBtn)) {
        group = group.parentElement;
      }
      if (group && group !== modal) {
        let row = fromEl;
        while (row.parentElement && row.parentElement !== group) {
          row = row.parentElement;
        }
        return { parent: group, before: row, group };
      }
    }
    return { parent: fromEl.parentElement, before: fromEl, group: fromEl.parentElement };
  }

  function injectPdfProUI() {
    if (!rootEl) return;
    injectPdfProStylesOnce();

    // 1. Inject OCR Language Bar & PDF Pro Tools Section inside Tools Modal
    const mount = findOcrInsertPoint();
    if (mount && mount.parent && !$('pdf-ocr-lang-bar')) {
      const bar = document.createElement('div');
      bar.id = 'pdf-ocr-lang-bar';
      bar.className = 'pdf-ocr-lang-bar';
      bar.innerHTML = `
        <span id="pdf-ocr-lang-label"></span>
        <div class="pdf-ocr-lang-group">
          <button type="button" class="pdf-lang-pill" data-pdf-ocr-lang="amh+eng">EN+አማ</button>
          <button type="button" class="pdf-lang-pill" data-pdf-ocr-lang="amh">አማ</button>
          <button type="button" class="pdf-lang-pill" data-pdf-ocr-lang="eng">EN</button>
        </div>
      `;
      mount.parent.insertBefore(bar, mount.before || null);
    }

    if (mount && mount.group && mount.group.parentElement && !$('pdf-pro-section')) {
      const sec = document.createElement('div');
      sec.id = 'pdf-pro-section';
      sec.className = 'pdf-pro-section';
      sec.innerHTML = `
        <div class="pdf-pro-title">${t('pdf.proGroupTitle', 'PDF Pro Tools (Offline Vector)')}</div>
        <div class="pdf-pro-row">
          <button type="button" id="pdf-pro-btn-annotate" class="pdf-pro-btn lime">${t('pdf.proAnnotateBtn', '✎ Highlight / Draw / Sign')}</button>
          <button type="button" id="pdf-pro-btn-merge" class="pdf-pro-btn primary">${t('pdf.proMergeBtn', 'Merge PDFs')}</button>
        </div>
        <div class="pdf-pro-row">
          <span style="font-size:12px;color:#91A5BD;">${t('pdf.fromPage', 'From')}</span>
          <input type="number" id="pdf-split-from" class="pdf-pro-num" min="1" value="1" />
          <span style="font-size:12px;color:#91A5BD;">${t('pdf.toPage', 'To')}</span>
          <input type="number" id="pdf-split-to" class="pdf-pro-num" min="1" value="1" />
          <button type="button" id="pdf-pro-btn-split" class="pdf-pro-btn">${t('pdf.proSplitBtn', 'Split Pages')}</button>
        </div>
      `;
      mount.group.parentElement.insertBefore(sec, mount.group);
    }

    // 2. Inject Quick 1-Tap Sign/Draw Button on PDF Toolbar
    const toolbar = $('pdf-toolbar');
    if (toolbar && !$('pdf-btn-quick-sign')) {
      const signBtn = document.createElement('button');
      signBtn.id = 'pdf-btn-quick-sign';
      signBtn.type = 'button';
      signBtn.className = 'pdf-toolbar-sign-btn';
      signBtn.textContent = '✎ Sign';
      toolbar.appendChild(signBtn);
    }

    // 3. Inject Merge Queue Modal
    if (!$('pdf-merge-modal')) {
      const mergeModal = document.createElement('div');
      mergeModal.id = 'pdf-merge-modal';
      mergeModal.className = 'pdf-pro-overlay hidden';
      mergeModal.innerHTML = `
        <div class="pdf-pro-card">
          <div class="pdf-pro-card-hdr">
            <span>${t('pdf.mergeTitle', 'Merge PDFs (Lossless)')}</span>
            <button type="button" id="pdf-merge-close" class="pdf-pro-close">&times;</button>
          </div>
          <div id="pdf-merge-list" class="pdf-merge-list"></div>
          <div class="pdf-pro-card-ftr">
            <button type="button" id="pdf-merge-add" class="pdf-pro-btn">${t('pdf.mergeAddBtn', '+ Add PDF')}</button>
            <button type="button" id="pdf-merge-save" class="pdf-pro-btn lime">${t('pdf.mergeSaveBtn', 'Merge & Save PDF')}</button>
            <button type="button" id="pdf-merge-share" class="pdf-pro-btn primary">${t('pdf.mergeShareBtn', 'Merge & Share')}</button>
          </div>
        </div>
      `;
      rootEl.appendChild(mergeModal);
    }

    // 4. Inject Fullscreen Annotate & Sign Studio Overlay
    if (!$('pdf-annot-overlay')) {
      const overlay = document.createElement('div');
      overlay.id = 'pdf-annot-overlay';
      overlay.className = 'pdf-annot-overlay hidden';
      overlay.innerHTML = `
        <div class="pdf-annot-hdr">
          <button type="button" id="pdf-annot-cancel" class="pdf-pro-btn" style="flex:0 0 auto;padding:6px 10px;">✕</button>
          <span id="pdf-annot-title" style="font-weight:700;font-size:13px;">${t('pdf.annotTitle', 'Annotate & Sign Page')}</span>
          <div style="display:flex;gap:6px;">
            <button type="button" id="pdf-annot-undo" class="pdf-pro-btn" style="flex:0 0 auto;padding:6px 10px;">↶</button>
            <button type="button" id="pdf-annot-clear" class="pdf-pro-btn" style="flex:0 0 auto;padding:6px 10px;">Clear</button>
            <button type="button" id="pdf-annot-save" class="pdf-pro-btn lime" style="flex:0 0 auto;padding:6px 12px;">Save PDF</button>
          </div>
        </div>
        <div id="pdf-annot-stage" class="pdf-annot-stage">
          <div id="pdf-annot-wrap" class="pdf-annot-canvas-wrap">
            <canvas id="pdf-annot-canvas"></canvas>
          </div>
        </div>
        <div class="pdf-annot-bar">
          <div class="pdf-annot-tools">
            <button type="button" class="pdf-annot-tool active" data-annot-tool="highlight">🖍 ${t('pdf.toolHighlight', 'Highlight')}</button>
            <button type="button" class="pdf-annot-tool" data-annot-tool="pen">✎ ${t('pdf.toolPen', 'Pen')}</button>
            <button type="button" class="pdf-annot-tool" data-annot-tool="underline">⎁ ${t('pdf.toolUnderline', 'Underline')}</button>
            <button type="button" class="pdf-annot-tool" id="pdf-annot-open-sig">✒ ${t('pdf.toolSign', 'E-Sign')}</button>
            <button type="button" class="pdf-annot-tool hidden" id="pdf-annot-sig-del" style="border-color:#EF4444;color:#FCA5A5;">🗑 Sig</button>
          </div>
          <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;">
            <div class="pdf-annot-colors" id="pdf-annot-swatches">
              <button type="button" class="pdf-swatch active" data-annot-color="#FACC15" style="background:#FACC15;"></button>
              <button type="button" class="pdf-swatch" data-annot-color="#00C8F0" style="background:#00C8F0;"></button>
              <button type="button" class="pdf-swatch" data-annot-color="#96FF00" style="background:#96FF00;"></button>
              <button type="button" class="pdf-swatch" data-annot-color="#EF4444" style="background:#EF4444;"></button>
              <button type="button" class="pdf-swatch" data-annot-color="#168BFF" style="background:#168BFF;"></button>
              <button type="button" class="pdf-swatch" data-annot-color="#06142B" style="background:#06142B;"></button>
            </div>
            <div style="display:flex;align-items:center;gap:6px;font-size:11px;color:#91A5BD;">
              <span>Size</span>
              <input type="range" id="pdf-annot-size" min="3" max="42" value="24" style="width:92px;" />
            </div>
          </div>
        </div>
      `;
      rootEl.appendChild(overlay);
    }

    // 5. Inject E-Signature Drawing Pad Modal
    if (!$('pdf-sig-modal')) {
      const sigModal = document.createElement('div');
      sigModal.id = 'pdf-sig-modal';
      sigModal.className = 'pdf-pro-overlay hidden';
      sigModal.style.zIndex = '980';
      sigModal.innerHTML = `
        <div class="pdf-pro-card">
          <div class="pdf-pro-card-hdr">
            <span>${t('pdf.sigPadTitle', 'Draw Your Signature')}</span>
            <button type="button" id="pdf-sig-close" class="pdf-pro-close">&times;</button>
          </div>
          <div style="padding:12px 14px;">
            <canvas id="pdf-sig-canvas" class="pdf-sig-canvas"></canvas>
            <div style="display:flex;align-items:center;justify-content:space-between;margin-top:10px;">
              <div class="pdf-annot-colors">
                <button type="button" class="pdf-swatch active" data-sig-color="#06142B" style="background:#06142B;"></button>
                <button type="button" class="pdf-swatch" data-sig-color="#168BFF" style="background:#168BFF;"></button>
                <button type="button" class="pdf-swatch" data-sig-color="#111827" style="background:#111827;"></button>
              </div>
              <button type="button" id="pdf-sig-use-saved" class="pdf-pro-btn hidden" style="flex:0 0 auto;padding:5px 10px;">Use Saved</button>
            </div>
          </div>
          <div class="pdf-pro-card-ftr">
            <button type="button" id="pdf-sig-clear" class="pdf-pro-btn">${t('pdf.sigClear', 'Clear')}</button>
            <button type="button" id="pdf-sig-apply" class="pdf-pro-btn lime">${t('pdf.sigUse', 'Place on Page')}</button>
          </div>
        </div>
      `;
      rootEl.appendChild(sigModal);
    }

    syncOcrLangPillsUI();
  }

  function getBasePageWidthPx() {
    const vp = $('pdf-viewport');
    const vw = vp ? Math.max(260, vp.clientWidth - 24) : 340;
    return Math.min(vw, 900);
  }

  function getScaledPageDimensions() {
    const ratio = (docSession && docSession.aspectRatio) ? docSession.aspectRatio : (842 / 595);
    const w = Math.round(getBasePageWidthPx() * zoomLevel);
    const h = Math.max(120, Math.round(w * ratio));
    return { w, h };
  }

  function getTargetRenderWidthPx() {
    const { w } = getScaledPageDimensions();
    const dpr = Math.min(window.devicePixelRatio || 1.5, 2.0);
    return Math.max(600, Math.min(2000, Math.round(w * dpr)));
  }
  // =========================================================================
  // Document Lifecycle: Open, Close & Virtualized Slot Creation
  // =========================================================================

  async function closeCurrentPdfSession() {
    disconnectObservers();
    renderedPages.clear();
    renderingPages.clear();
    renderedThumbs.clear();
    renderingThumbs.clear();

    if (docSession && docSession.docId) {
      const idToClose = docSession.docId;
      docSession = null;
      try {
        await global.MicahBridge.pdf.closePdf(idToClose);
      } catch (_) {
        // Ignore close errors during unmount
      }
    }
  }

  function disconnectObservers() {
    if (pageObserver) {
      pageObserver.disconnect();
      pageObserver = null;
    }
    if (thumbObserver) {
      thumbObserver.disconnect();
      thumbObserver = null;
    }
  }

  async function openPdfFile(fileMeta) {
    if (!fileMeta || !fileMeta.uri) return;

    global.MicahApp.showLoading('Opening PDF...', fileMeta.name || '');
    try {
      await closeCurrentPdfSession();

      const res = await global.MicahBridge.pdf.openPdf(fileMeta.uri);
      const firstW = Number(res.firstPageWidth || 595);
      const firstH = Number(res.firstPageHeight || 842);

      docSession = {
        docId: res.docId,
        uri: res.uri || fileMeta.uri,
        fileName: res.fileName || fileMeta.name || 'document.pdf',
        fileSize: Number(res.fileSize || fileMeta.size || 0),
        pageCount: Number(res.pageCount || 0),
        aspectRatio: firstW > 0 ? (firstH / firstW) : (842 / 595)
      };

      currentPage = 1;
      zoomLevel = 1.0;

      if ($('pdf-doc-name')) $('pdf-doc-name').textContent = docSession.fileName;
      if ($('pdf-doc-meta')) {
        $('pdf-doc-meta').textContent = `${docSession.pageCount} pages • ${global.MicahApp.formatBytes(docSession.fileSize)}`;
      }
      if ($('pdf-zoom-lbl')) $('pdf-zoom-lbl').textContent = '100%';

      if ($('pdf-empty-state')) $('pdf-empty-state').classList.add('hidden');
      if ($('pdf-toolbar')) $('pdf-toolbar').classList.remove('hidden');
      if ($('pdf-viewport')) $('pdf-viewport').classList.remove('hidden');
      if ($('pdf-footer')) $('pdf-footer').classList.remove('hidden');

      const slider = $('pdf-page-slider');
      if (slider) {
        slider.min = '1';
        slider.max = String(Math.max(1, docSession.pageCount));
        slider.value = '1';
      }
      updatePageIndicatorUI();

      buildVirtualizedPageSlots();
      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Opened ${docSession.fileName} (${docSession.pageCount} pages)`, 'success', 2000);
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('PDF open failed:', err);
      global.MicahApp.toast(err.message || 'Unable to open PDF', 'error', 4000);
    }
  }

  async function pickAndOpenPdf() {
    try {
      const picked = await global.MicahBridge.file.openFilePicker(['application/pdf']);
      if (!picked || picked.cancelled) return;
      await openPdfFile(picked);
    } catch (err) {
      global.MicahApp.toast(err.message || 'File picker failed', 'error');
    }
  }

  function buildVirtualizedPageSlots() {
    const container = $('pdf-pages-container');
    const viewport = $('pdf-viewport');
    if (!container || !viewport || !docSession) return;

    disconnectObservers();
    renderedPages.clear();
    renderingPages.clear();
    container.innerHTML = '';

    const { w, h } = getScaledPageDimensions();
    const frag = document.createDocumentFragment();

    for (let i = 0; i < docSession.pageCount; i++) {
      const slot = document.createElement('div');
      slot.className = 'pdf-page-slot';
      slot.dataset.pageIndex = String(i);
      slot.style.width = `${w}px`;
      slot.style.height = `${h}px`;
      slot.innerHTML = `
        <span class="pdf-page-placeholder">Page ${i + 1}</span>
        <span class="pdf-page-num-tag">${i + 1} / ${docSession.pageCount}</span>
      `;
      frag.appendChild(slot);
    }

    container.appendChild(frag);
    viewport.scrollTop = 0;

    pageObserver = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          const idx = Number(entry.target.dataset.pageIndex);
          if (entry.isIntersecting) {
            requestRenderPage(idx, entry.target);
          }
        }
      },
      {
        root: viewport,
        rootMargin: '650px 0px 650px 0px',
        threshold: 0.01
      }
    );

    container.querySelectorAll('.pdf-page-slot').forEach((slot) => {
      pageObserver.observe(slot);
    });
  }

  // =========================================================================
  // Lazy Page Rendering, Eviction, Zoom & Lazy Thumbnail Drawer
  // =========================================================================

  async function requestRenderPage(pageIndex, slotEl) {
    if (!docSession || !slotEl) return;
    if (renderedPages.has(pageIndex) || renderingPages.has(pageIndex)) {
      if (renderedPages.has(pageIndex)) renderedPages.set(pageIndex, Date.now());
      return;
    }

    const activeDocId = docSession.docId;
    const renderW = getTargetRenderWidthPx();
    renderingPages.add(pageIndex);

    try {
      const res = await global.MicahBridge.pdf.renderPage(activeDocId, pageIndex, renderW, false);
      renderingPages.delete(pageIndex);
      if (!docSession || docSession.docId !== activeDocId) return;

      if (res.width > 0 && res.height > 0) {
        const curW = parseFloat(slotEl.style.width) || getScaledPageDimensions().w;
        const exactH = Math.max(100, Math.round(curW * (res.height / res.width)));
        slotEl.style.height = `${exactH}px`;
      }

      let img = slotEl.querySelector('img');
      if (!img) {
        img = document.createElement('img');
        img.alt = `Page ${pageIndex + 1}`;
        slotEl.innerHTML = '';
        slotEl.appendChild(img);
        const tag = document.createElement('span');
        tag.className = 'pdf-page-num-tag';
        tag.textContent = `${pageIndex + 1} / ${docSession.pageCount}`;
        slotEl.appendChild(tag);
      }
      img.src = res.dataUrl;

      renderedPages.set(pageIndex, Date.now());
      evictDistantPagesFromDom();
    } catch (err) {
      renderingPages.delete(pageIndex);
      console.warn(`PDF renderPage(${pageIndex}) error:`, err);
    }
  }

  function evictDistantPagesFromDom() {
    if (renderedPages.size <= MAX_RENDERED_PAGES_IN_DOM || !docSession) return;
    const container = $('pdf-pages-container');
    if (!container) return;

    const currentZero = currentPage - 1;
    const candidates = Array.from(renderedPages.keys()).sort((a, b) =>
      Math.abs(b - currentZero) - Math.abs(a - currentZero)
    );

    while (renderedPages.size > MAX_RENDERED_PAGES_IN_DOM && candidates.length > 0) {
      const evictIdx = candidates.shift();
      if (Math.abs(evictIdx - currentZero) <= 2) break;
      const slot = container.children[evictIdx];
      if (slot) {
        slot.innerHTML = `
          <span class="pdf-page-placeholder">Page ${evictIdx + 1}</span>
          <span class="pdf-page-num-tag">${evictIdx + 1} / ${docSession.pageCount}</span>
        `;
      }
      renderedPages.delete(evictIdx);
    }
  }

  function applyZoom(nextZoom) {
    if (!docSession) return;
    const clamped = Math.max(0.6, Math.min(2.6, Math.round(nextZoom * 100) / 100));
    if (clamped === zoomLevel) return;

    const targetPageBeforeZoom = currentPage;
    zoomLevel = clamped;
    if ($('pdf-zoom-lbl')) $('pdf-zoom-lbl').textContent = `${Math.round(zoomLevel * 100)}%`;

    const container = $('pdf-pages-container');
    if (!container) return;

    const { w, h } = getScaledPageDimensions();
    renderedPages.clear();
    renderingPages.clear();

    for (let i = 0; i < container.children.length; i++) {
      const slot = container.children[i];
      slot.style.width = `${w}px`;
      slot.style.height = `${h}px`;
      slot.innerHTML = `
        <span class="pdf-page-placeholder">Page ${i + 1}</span>
        <span class="pdf-page-num-tag">${i + 1} / ${docSession.pageCount}</span>
      `;
    }

    scrollToPage(targetPageBeforeZoom, false);
    const targetZero = Math.max(0, Math.min(docSession.pageCount - 1, targetPageBeforeZoom - 1));
    [targetZero - 1, targetZero + 1].forEach((idx) => {
      if (idx >= 0 && idx < docSession.pageCount && container.children[idx]) {
        requestRenderPage(idx, container.children[idx]);
      }
    });
  }

  function updatePageIndicatorUI() {
    if (!docSession) return;
    const total = Math.max(1, docSession.pageCount);
    const pill = $('pdf-btn-jump');
    const slider = $('pdf-page-slider');
    if (pill) pill.textContent = `${currentPage} / ${total}`;
    if (slider) slider.value = String(currentPage);

    const grid = $('pdf-thumbs-grid');
    const drawer = $('pdf-thumbs-drawer');
    if (grid && drawer && !drawer.classList.contains('hidden')) {
      grid.querySelectorAll('.pdf-thumb-item.active').forEach((el) => el.classList.remove('active'));
      const activeThumb = grid.children[currentPage - 1];
      if (activeThumb) activeThumb.classList.add('active');
    }
  }

  function syncCurrentPageFromScroll() {
    const viewport = $('pdf-viewport');
    const container = $('pdf-pages-container');
    if (!viewport || !container || !docSession || docSession.pageCount === 0) return;

    const vpMid = viewport.scrollTop + viewport.clientHeight * 0.35;
    let lo = 0;
    let hi = container.children.length - 1;
    let best = 0;

    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const el = container.children[mid];
      if (el.offsetTop <= vpMid) {
        best = mid;
        lo = mid + 1;
      } else {
        hi = mid - 1;
      }
    }

    const nextPage = best + 1;
    if (nextPage !== currentPage) {
      currentPage = nextPage;
      updatePageIndicatorUI();
    }
  }

  function scrollToPage(pageNum, smooth = false) {
    if (!docSession || docSession.pageCount === 0) return;
    const clamped = Math.max(1, Math.min(docSession.pageCount, pageNum));
    const container = $('pdf-pages-container');
    const viewport = $('pdf-viewport');
    if (!container || !viewport) return;

    const slot = container.children[clamped - 1];
    if (slot) {
      viewport.scrollTo({
        top: Math.max(0, slot.offsetTop - 10),
        behavior: smooth ? 'smooth' : 'auto'
      });
      currentPage = clamped;
      updatePageIndicatorUI();
      requestRenderPage(clamped - 1, slot);
    }
  }

  async function promptJumpToPage() {
    if (!docSession) return;
    const raw = await global.MicahApp.prompt({
      title: 'Jump to Page',
      message: `Enter page number (1 – ${docSession.pageCount}):`,
      defaultValue: String(currentPage),
      placeholder: `1 - ${docSession.pageCount}`
    });
    if (!raw) return;
    const n = parseInt(raw, 10);
    if (!Number.isFinite(n) || n < 1 || n > docSession.pageCount) {
      global.MicahApp.toast(`Please enter a number between 1 and ${docSession.pageCount}`, 'error');
      return;
    }
    scrollToPage(n, false);
  }

  function toggleThumbsDrawer(forceState) {
    const drawer = $('pdf-thumbs-drawer');
    if (!drawer || !docSession) return;
    const open = typeof forceState === 'boolean' ? forceState : drawer.classList.contains('hidden');
    drawer.classList.toggle('hidden', !open);
    if ($('pdf-btn-thumbs')) $('pdf-btn-thumbs').classList.toggle('active', open);

    if (open) {
      populateThumbsDrawer();
    } else if (thumbObserver) {
      thumbObserver.disconnect();
      thumbObserver = null;
    }
  }

  function populateThumbsDrawer() {
    const grid = $('pdf-thumbs-grid');
    if (!grid || !docSession) return;

    if (thumbObserver) {
      thumbObserver.disconnect();
      thumbObserver = null;
    }

    if (grid.children.length !== docSession.pageCount) {
      renderedThumbs.clear();
      renderingThumbs.clear();
      grid.innerHTML = '';

      const frag = document.createDocumentFragment();
      for (let i = 0; i < docSession.pageCount; i++) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `pdf-thumb-item ${i + 1 === currentPage ? 'active' : ''}`;
        btn.dataset.thumbPage = String(i);
        btn.innerHTML = `<span class="pdf-page-placeholder">${i + 1}</span><span class="pdf-thumb-lbl">${i + 1}</span>`;
        frag.appendChild(btn);
      }
      grid.appendChild(frag);
    }

    thumbObserver = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          if (entry.isIntersecting) {
            const idx = Number(entry.target.dataset.thumbPage);
            requestRenderThumb(idx, entry.target);
          }
        }
      },
      { root: grid, rootMargin: '250px 0px 250px 0px', threshold: 0.01 }
    );

    Array.from(grid.children).forEach((el) => thumbObserver.observe(el));

    const activeBtn = grid.children[currentPage - 1];
    if (activeBtn && typeof activeBtn.scrollIntoView === 'function') {
      activeBtn.scrollIntoView({ block: 'center' });
    }
  }

  async function requestRenderThumb(pageIndex, btnEl) {
    if (!docSession || !btnEl) return;
    if (renderedThumbs.has(pageIndex) || renderingThumbs.has(pageIndex)) return;

    const activeDocId = docSession.docId;
    renderingThumbs.add(pageIndex);

    try {
      const res = await global.MicahBridge.pdf.renderPage(activeDocId, pageIndex, 220, true);
      renderingThumbs.delete(pageIndex);
      if (!docSession || docSession.docId !== activeDocId) return;

      btnEl.innerHTML = `<img src="${res.dataUrl}" alt="Page ${pageIndex + 1}" /><span class="pdf-thumb-lbl">${pageIndex + 1}</span>`;
      renderedThumbs.set(pageIndex, Date.now());

      if (renderedThumbs.size > MAX_RENDERED_THUMBS_IN_DOM) {
        const oldestIdx = renderedThumbs.keys().next().value;
        if (oldestIdx !== undefined && oldestIdx !== pageIndex) {
          const grid = $('pdf-thumbs-grid');
          const oldBtn = grid ? grid.children[oldestIdx] : null;
          if (oldBtn) {
            oldBtn.innerHTML = `<span class="pdf-page-placeholder">${oldestIdx + 1}</span><span class="pdf-thumb-lbl">${oldestIdx + 1}</span>`;
          }
          renderedThumbs.delete(oldestIdx);
        }
      }
    } catch (_) {
      renderingThumbs.delete(pageIndex);
    }
  }
  // =========================================================================
  // Phase 2.1 PDF Pro Tools: Lossless Merge PDFs & Split Page Range (pdf-lib)
  // =========================================================================

  function openMergeModal() {
    closeToolsModal();
    mergeQueue = [];
    if (docSession) {
      mergeQueue.push({
        id: `mq_${Date.now()}`,
        uri: docSession.uri,
        name: docSession.fileName,
        size: docSession.fileSize || 0
      });
    }
    renderMergeQueue();
    const m = $('pdf-merge-modal');
    if (m) m.classList.remove('hidden');
  }

  function closeMergeModal() {
    const m = $('pdf-merge-modal');
    if (m) m.classList.add('hidden');
  }

  function renderMergeQueue() {
    const list = $('pdf-merge-list');
    if (!list) return;

    if (mergeQueue.length === 0) {
      list.innerHTML = `<div style="text-align:center;padding:24px;color:#91A5BD;font-size:13px;">Tap "+ Add PDF" to select files to merge.</div>`;
      return;
    }

    list.innerHTML = mergeQueue.map((item, idx) => `
      <div class="pdf-merge-item" data-mq-idx="${idx}">
        <span style="font-weight:700;color:#00C8F0;min-width:18px;">${idx + 1}.</span>
        <div class="pdf-merge-meta">
          <div class="pdf-merge-name">${global.MicahApp.escapeHtml(item.name)}</div>
          <div class="pdf-merge-sub">${item.size > 0 ? global.MicahApp.formatBytes(item.size) : 'PDF Document'}</div>
        </div>
        <button type="button" class="pdf-merge-mini" data-mq-act="up" ${idx === 0 ? 'disabled' : ''}>↑</button>
        <button type="button" class="pdf-merge-mini" data-mq-act="down" ${idx === mergeQueue.length - 1 ? 'disabled' : ''}>↓</button>
        <button type="button" class="pdf-merge-mini" data-mq-act="del" style="color:#FCA5A5;">✕</button>
      </div>
    `).join('');
  }

  async function addPdfToMergeQueue() {
    try {
      const picked = await global.MicahBridge.file.openFilePicker(['application/pdf']);
      if (!picked || picked.cancelled) return;
      mergeQueue.push({
        id: `mq_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
        uri: picked.uri,
        name: picked.name || `Document_${mergeQueue.length + 1}.pdf`,
        size: Number(picked.size || 0)
      });
      renderMergeQueue();
    } catch (err) {
      global.MicahApp.toast(err.message || 'Unable to pick PDF', 'error');
    }
  }

  async function executeMergeQueue(shareOnly = false) {
    if (mergeQueue.length < 2) {
      global.MicahApp.toast('Add at least 2 PDF files to merge.', 'info', 2500);
      return;
    }
    const totalEst = mergeQueue.reduce((acc, it) => acc + (it.size || 0), 0);
    if (totalEst > MAX_PDFLIB_FILE_BYTES) {
      global.MicahApp.toast('Combined PDFs exceed 45 MB offline merge limit.', 'error', 3600);
      return;
    }

    const baseName = mergeQueue[0].name.replace(/\.pdf$/i, '').replace(/[\\/:*?"<>|]/g, '_');
    const outName = `${baseName}_Merged.pdf`;

    let targetUri = '';
    if (!shareOnly) {
      const created = await global.MicahBridge.file.createDocumentPicker(outName, 'application/pdf');
      if (!created || created.cancelled) return;
      targetUri = created.uri;
    }

    closeMergeModal();
    global.MicahApp.showLoading('Merging PDFs (Lossless)...', `0 / ${mergeQueue.length}`, 5);

    try {
      const PDFLib = await ensurePdfLib();
      const mergedPdf = await PDFLib.PDFDocument.create();
      let totalPages = 0;

      for (let i = 0; i < mergeQueue.length; i++) {
        const item = mergeQueue[i];
        const basePct = Math.round((i / mergeQueue.length) * 80);
        global.MicahApp.updateLoading(`Reading ${item.name} (${i + 1}/${mergeQueue.length})...`, basePct);
        await yieldFrame();

        const { bytes } = await global.MicahBridge.file.readFileBytes(item.uri);
        const srcDoc = await PDFLib.PDFDocument.load(bytes, { ignoreEncryption: true });
        const indices = srcDoc.getPageIndices();
        const copiedPages = await mergedPdf.copyPages(srcDoc, indices);
        copiedPages.forEach((p) => mergedPdf.addPage(p));
        totalPages += copiedPages.length;
      }

      global.MicahApp.updateLoading(`Assembling ${totalPages} pages...`, 88);
      await yieldFrame();
      const mergedBytes = await mergedPdf.save();

      if (shareOnly) {
        global.MicahApp.updateLoading('Preparing Share...', 96);
        await global.MicahBridge.file.shareBytes(mergedBytes, {
          fileName: outName,
          mimeType: 'application/pdf'
        });
        global.MicahApp.hideLoading();
      } else {
        const saved = await global.MicahBridge.file.writeFileBytes(mergedBytes, {
          targetUri,
          fileName: outName,
          mimeType: 'application/pdf',
          addToRecent: true,
          onProgress: (p) => global.MicahApp.updateLoading('Saving merged PDF...', Math.min(99, 88 + Math.round(p * 0.11)))
        });
        global.MicahApp.hideLoading();
        global.MicahApp.toast(`Merged ${totalPages} pages into ${saved.name || outName}`, 'success', 3000);
        await openPdfFile({
          uri: saved.uri,
          name: saved.name || outName,
          size: mergedBytes.length,
          mimeType: 'application/pdf',
          extension: 'pdf'
        });
      }
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('PDF merge failed:', err);
      global.MicahApp.toast(err.message || 'Merge PDF failed', 'error', 4000);
    }
  }

  async function splitCurrentPdfRange() {
    if (!docSession) return;
    if (docSession.fileSize > MAX_PDFLIB_FILE_BYTES) {
      global.MicahApp.toast('PDF exceeds 45 MB offline split limit.', 'error', 3600);
      return;
    }

    const fromRaw = parseInt(($('pdf-split-from') && $('pdf-split-from').value) || String(currentPage), 10);
    const toRaw = parseInt(($('pdf-split-to') && $('pdf-split-to').value) || String(fromRaw), 10);
    const fromP = Math.max(1, Math.min(docSession.pageCount, Number.isFinite(fromRaw) ? fromRaw : currentPage));
    const toP = Math.max(fromP, Math.min(docSession.pageCount, Number.isFinite(toRaw) ? toRaw : fromP));

    const baseName = docSession.fileName.replace(/\.pdf$/i, '').replace(/[\\/:*?"<>|]/g, '_');
    const outName = `${baseName}_p${fromP}-${toP}.pdf`;

    try {
      const created = await global.MicahBridge.file.createDocumentPicker(outName, 'application/pdf');
      if (!created || created.cancelled) return;

      closeToolsModal();
      global.MicahApp.showLoading('Splitting PDF Pages...', `Pages ${fromP} – ${toP}`, 15);
      await yieldFrame();

      const PDFLib = await ensurePdfLib();
      const { bytes } = await global.MicahBridge.file.readFileBytes(docSession.uri, (pct) => {
        global.MicahApp.updateLoading('Reading source PDF...', Math.round(pct * 0.5));
      });

      global.MicahApp.updateLoading(`Extracting pages ${fromP} – ${toP}...`, 65);
      await yieldFrame();
      const srcDoc = await PDFLib.PDFDocument.load(bytes, { ignoreEncryption: true });
      const outDoc = await PDFLib.PDFDocument.create();

      const indices = [];
      for (let p = fromP - 1; p <= toP - 1; p++) {
        if (p >= 0 && p < srcDoc.getPageCount()) indices.push(p);
      }
      const copied = await outDoc.copyPages(srcDoc, indices);
      copied.forEach((pg) => outDoc.addPage(pg));

      const outBytes = await outDoc.save();
      const saved = await global.MicahBridge.file.writeFileBytes(outBytes, {
        targetUri: created.uri,
        fileName: created.name || outName,
        mimeType: 'application/pdf',
        addToRecent: true,
        onProgress: (p) => global.MicahApp.updateLoading('Writing split PDF...', 75 + Math.round(p * 0.24))
      });

      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Saved ${saved.name || outName} (${copied.length} page(s))`, 'success', 3000);
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Split PDF failed:', err);
      global.MicahApp.toast(err.message || 'Split PDF failed', 'error', 4000);
    }
  }
  // =========================================================================
  // Phase 2.1 PDF Annotate, Highlight, Pen, Underline & E-Signature Studio
  // =========================================================================

  async function openAnnotateStudio() {
    if (!docSession) {
      global.MicahApp.toast('Open a PDF file first.', 'info');
      return;
    }
    if (docSession.fileSize > MAX_PDFLIB_FILE_BYTES) {
      global.MicahApp.toast('PDF exceeds 45 MB offline annotate limit.', 'error', 3600);
      return;
    }
    closeToolsModal();
    global.MicahApp.showLoading('Opening Annotate & Sign...', `Page ${currentPage}`, 25);

    try {
      const rendered = await global.MicahBridge.pdf.exportPdfPageAsImage(docSession.docId, currentPage - 1, 1500);
      const bgImg = await loadImageEl(rendered.dataUrl);

      annotState.open = true;
      annotState.pageIndex = currentPage - 1;
      annotState.bgImg = bgImg;
      annotState.naturalW = bgImg.naturalWidth || bgImg.width;
      annotState.naturalH = bgImg.naturalHeight || bgImg.height;
      annotState.strokes = [];
      annotState.activeStroke = null;
      annotState.signatures = [];
      annotState.selectedSigId = null;
      annotState.sigDrag = null;
      setAnnotTool('highlight');

      const titleEl = $('pdf-annot-title');
      if (titleEl) {
        titleEl.textContent = `${t('pdf.annotTitle', 'Annotate & Sign')} — Page ${currentPage}`;
      }

      const overlay = $('pdf-annot-overlay');
      if (overlay) overlay.classList.remove('hidden');

      sizeAnnotCanvasToStage();
      redrawAnnotCanvas();
      global.MicahApp.hideLoading();
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Open Annotate Studio failed:', err);
      global.MicahApp.toast(err.message || 'Unable to open Annotate Studio', 'error');
    }
  }

  function closeAnnotateStudio() {
    annotState.open = false;
    annotState.bgImg = null;
    annotState.strokes = [];
    annotState.signatures = [];
    annotState.activeStroke = null;
    annotState.sigDrag = null;
    const overlay = $('pdf-annot-overlay');
    if (overlay) overlay.classList.add('hidden');
  }

  function sizeAnnotCanvasToStage() {
    const stage = $('pdf-annot-stage');
    const canvas = $('pdf-annot-canvas');
    if (!stage || !canvas || !annotState.naturalW || !annotState.naturalH) return;

    const maxW = Math.max(260, stage.clientWidth - 24);
    const maxH = Math.max(260, stage.clientHeight - 24);
    const scale = Math.min(maxW / annotState.naturalW, maxH / annotState.naturalH, 1.0);
    const cssW = Math.max(200, Math.round(annotState.naturalW * scale));
    const cssH = Math.max(200, Math.round(annotState.naturalH * scale));

    const dpr = Math.min(window.devicePixelRatio || 1.5, 2.0);
    canvas.style.width = `${cssW}px`;
    canvas.style.height = `${cssH}px`;
    canvas.width = Math.round(cssW * dpr);
    canvas.height = Math.round(cssH * dpr);
  }

  function setAnnotTool(toolName) {
    annotState.tool = toolName;
    if (toolName === 'highlight') {
      annotState.color = '#FACC15';
      annotState.size = 24;
    } else if (toolName === 'underline') {
      annotState.color = '#EF4444';
      annotState.size = 5;
    } else {
      annotState.color = '#168BFF';
      annotState.size = 5;
    }

    if ($('pdf-annot-size')) $('pdf-annot-size').value = String(annotState.size);
    if (rootEl) {
      rootEl.querySelectorAll('[data-annot-tool]').forEach((b) => {
        b.classList.toggle('active', b.getAttribute('data-annot-tool') === toolName);
      });
      rootEl.querySelectorAll('[data-annot-color]').forEach((s) => {
        s.classList.toggle('active', s.getAttribute('data-annot-color').toUpperCase() === annotState.color.toUpperCase());
      });
    }
  }

  function drawOverlayItems(ctx, w, h, drawSelectionChrome) {
    // 1. Draw all strokes (Highlight / Pen / Underline)
    const allStrokes = annotState.activeStroke
      ? annotState.strokes.concat([annotState.activeStroke])
      : annotState.strokes;

    for (const st of allStrokes) {
      if (!st.points || st.points.length === 0) continue;
      ctx.save();
      ctx.strokeStyle = st.color;
      ctx.lineWidth = Math.max(1.5, st.width * (w / 1000));
      ctx.lineJoin = 'round';
      ctx.lineCap = st.tool === 'highlight' ? 'butt' : 'round';
      ctx.globalAlpha = st.tool === 'highlight' ? 0.36 : 0.96;

      ctx.beginPath();
      if (st.tool === 'underline' && st.points.length >= 2) {
        const p0 = st.points[0];
        const p1 = st.points[st.points.length - 1];
        ctx.moveTo(p0.x * w, p0.y * h);
        ctx.lineTo(p1.x * w, p0.y * h); // Crisp straight horizontal underline
      } else {
        ctx.moveTo(st.points[0].x * w, st.points[0].y * h);
        for (let i = 1; i < st.points.length; i++) {
          ctx.lineTo(st.points[i].x * w, st.points[i].y * h);
        }
        if (st.points.length === 1) {
          ctx.lineTo(st.points[0].x * w + 0.5, st.points[0].y * h + 0.5);
        }
      }
      ctx.stroke();
      ctx.restore();
    }

    // 2. Draw E-Signature stamps
    for (const sig of annotState.signatures) {
      if (!sig.img) continue;
      const sx = sig.x * w;
      const sy = sig.y * h;
      const sw = sig.w * w;
      const sh = sig.h * h;
      ctx.drawImage(sig.img, sx, sy, sw, sh);

      if (drawSelectionChrome && sig.id === annotState.selectedSigId) {
        ctx.save();
        ctx.strokeStyle = '#00C8F0';
        ctx.lineWidth = Math.max(2, w * 0.0025);
        ctx.setLineDash([6, 4]);
        ctx.strokeRect(sx, sy, sw, sh);
        ctx.setLineDash([]);
        // Bottom-right resize handle
        const hs = Math.max(14, w * 0.022);
        ctx.fillStyle = '#96FF00';
        ctx.strokeStyle = '#06142B';
        ctx.lineWidth = 2;
        ctx.fillRect(sx + sw - hs / 2, sy + sh - hs / 2, hs, hs);
        ctx.strokeRect(sx + sw - hs / 2, sy + sh - hs / 2, hs, hs);
        ctx.restore();
      }
    }
  }

  function redrawAnnotCanvas() {
    const canvas = $('pdf-annot-canvas');
    if (!canvas || !annotState.bgImg) return;
    const ctx = canvas.getContext('2d');
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(annotState.bgImg, 0, 0, canvas.width, canvas.height);
    drawOverlayItems(ctx, canvas.width, canvas.height, true);

    const delSigBtn = $('pdf-annot-sig-del');
    if (delSigBtn) {
      delSigBtn.classList.toggle('hidden', !annotState.selectedSigId);
    }
  }

  function getCanvasNormPoint(canvas, e) {
    const rect = canvas.getBoundingClientRect();
    return {
      x: Math.max(0, Math.min(1, (e.clientX - rect.left) / Math.max(1, rect.width))),
      y: Math.max(0, Math.min(1, (e.clientY - rect.top) / Math.max(1, rect.height)))
    };
  }

  function hitTestSignature(pt) {
    for (let i = annotState.signatures.length - 1; i >= 0; i--) {
      const s = annotState.signatures[i];
      // Check resize handle (bottom-right)
      if (Math.abs(pt.x - (s.x + s.w)) < 0.045 && Math.abs(pt.y - (s.y + s.h)) < 0.045) {
        return { sig: s, mode: 'resize' };
      }
      if (pt.x >= s.x && pt.x <= s.x + s.w && pt.y >= s.y && pt.y <= s.y + s.h) {
        return { sig: s, mode: 'move' };
      }
    }
    return null;
  }

  function wireAnnotatePointerEvents() {
    const canvas = $('pdf-annot-canvas');
    if (!canvas) return;

    canvas.addEventListener('pointerdown', (e) => {
      if (!annotState.open) return;
      e.preventDefault();
      const pt = getCanvasNormPoint(canvas, e);

      const hit = hitTestSignature(pt);
      if (hit) {
        annotState.selectedSigId = hit.sig.id;
        annotState.sigDrag = {
          sig: hit.sig,
          mode: hit.mode,
          startX: pt.x,
          startY: pt.y,
          origX: hit.sig.x,
          origY: hit.sig.y,
          origW: hit.sig.w,
          origH: hit.sig.h
        };
        try { canvas.setPointerCapture(e.pointerId); } catch (_) {}
        redrawAnnotCanvas();
        return;
      }

      annotState.selectedSigId = null;
      annotState.activeStroke = {
        tool: annotState.tool,
        color: annotState.color,
        width: annotState.size,
        points: [pt]
      };
      try { canvas.setPointerCapture(e.pointerId); } catch (_) {}
      redrawAnnotCanvas();
    });

    canvas.addEventListener('pointermove', (e) => {
      if (!annotState.open) return;
      const pt = getCanvasNormPoint(canvas, e);

      if (annotState.sigDrag) {
        e.preventDefault();
        const d = annotState.sigDrag;
        const dx = pt.x - d.startX;
        const dy = pt.y - d.startY;
        if (d.mode === 'move') {
          d.sig.x = Math.max(0, Math.min(1 - d.sig.w, d.origX + dx));
          d.sig.y = Math.max(0, Math.min(1 - d.sig.h, d.origY + dy));
        } else {
          const aspect = d.origH / Math.max(0.01, d.origW);
          const nextW = Math.max(0.08, Math.min(0.85, d.origW + dx));
          d.sig.w = nextW;
          d.sig.h = Math.max(0.04, Math.min(0.6, nextW * aspect));
        }
        redrawAnnotCanvas();
        return;
      }

      if (annotState.activeStroke) {
        e.preventDefault();
        annotState.activeStroke.points.push(pt);
        redrawAnnotCanvas();
      }
    });

    const finishPointer = () => {
      if (annotState.sigDrag) {
        annotState.sigDrag = null;
        return;
      }
      if (annotState.activeStroke) {
        annotState.strokes.push(annotState.activeStroke);
        annotState.activeStroke = null;
        redrawAnnotCanvas();
      }
    };
    canvas.addEventListener('pointerup', finishPointer);
    canvas.addEventListener('pointercancel', finishPointer);
  }

  // =========================================================================
  // E-Signature Pad & Lossless pdf-lib Overlay Stamping
  // =========================================================================

  function openSignaturePad() {
    const modal = $('pdf-sig-modal');
    const canvas = $('pdf-sig-canvas');
    if (!modal || !canvas) return;

    sigPadState.open = true;
    sigPadState.drawing = false;
    sigPadState.hasInk = false;
    modal.classList.remove('hidden');

    const rect = canvas.getBoundingClientRect();
    const w = Math.max(280, Math.round(rect.width || 360));
    const h = 210;
    canvas.width = w * 2;
    canvas.height = h * 2;
    const ctx = canvas.getContext('2d');
    ctx.setTransform(2, 0, 0, 2, 0, 0);
    ctx.clearRect(0, 0, w, h);

    const savedBtn = $('pdf-sig-use-saved');
    if (savedBtn) {
      let hasSaved = false;
      try { hasSaved = Boolean(localStorage.getItem(SAVED_SIGNATURE_KEY)); } catch (_) {}
      savedBtn.classList.toggle('hidden', !hasSaved);
    }
  }

  function closeSignaturePad() {
    sigPadState.open = false;
    sigPadState.drawing = false;
    const modal = $('pdf-sig-modal');
    if (modal) modal.classList.add('hidden');
  }

  function clearSignaturePad() {
    const canvas = $('pdf-sig-canvas');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx.save();
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.restore();
    sigPadState.hasInk = false;
  }

  function wireSignaturePadEvents() {
    const canvas = $('pdf-sig-canvas');
    if (!canvas) return;

    const getPt = (e) => {
      const r = canvas.getBoundingClientRect();
      return { x: e.clientX - r.left, y: e.clientY - r.top };
    };

    canvas.addEventListener('pointerdown', (e) => {
      if (!sigPadState.open) return;
      e.preventDefault();
      sigPadState.drawing = true;
      sigPadState.hasInk = true;
      const p = getPt(e);
      const ctx = canvas.getContext('2d');
      ctx.strokeStyle = sigPadState.color;
      ctx.lineWidth = 3.2;
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      ctx.beginPath();
      ctx.moveTo(p.x, p.y);
      try { canvas.setPointerCapture(e.pointerId); } catch (_) {}
    });

    canvas.addEventListener('pointermove', (e) => {
      if (!sigPadState.drawing) return;
      e.preventDefault();
      const p = getPt(e);
      const ctx = canvas.getContext('2d');
      ctx.lineTo(p.x, p.y);
      ctx.stroke();
    });

    const endSig = () => { sigPadState.drawing = false; };
    canvas.addEventListener('pointerup', endSig);
    canvas.addEventListener('pointercancel', endSig);
  }

  async function placeSignatureDataUrlOnPage(dataUrl) {
    const img = await loadImageEl(dataUrl);
    const sigId = `sig_${Date.now()}`;
    const aspect = (img.height || 1) / Math.max(1, img.width || 2);
    const pageAspect = annotState.naturalW / Math.max(1, annotState.naturalH);
    const normW = 0.32;
    const normH = Math.min(0.32, normW * aspect * pageAspect);

    annotState.signatures.push({
      id: sigId,
      dataUrl,
      img,
      x: 0.56,
      y: 0.72,
      w: normW,
      h: normH
    });
    annotState.selectedSigId = sigId;
    closeSignaturePad();
    redrawAnnotCanvas();
    global.MicahApp.toast('Drag signature to position, drag green handle to resize', 'info', 2800);
  }

  async function applyDrawnSignature() {
    const canvas = $('pdf-sig-canvas');
    if (!canvas || !sigPadState.hasInk) {
      global.MicahApp.toast('Draw your signature first.', 'info');
      return;
    }
    const dataUrl = canvas.toDataURL('image/png');
    try { localStorage.setItem(SAVED_SIGNATURE_KEY, dataUrl); } catch (_) {}
    await placeSignatureDataUrlOnPage(dataUrl);
  }

  async function saveAnnotatedPdf() {
    if (!docSession || !annotState.open) return;
    if (annotState.strokes.length === 0 && annotState.signatures.length === 0) {
      global.MicahApp.toast('Add a highlight, drawing, or signature first.', 'info');
      return;
    }

    const baseName = docSession.fileName.replace(/\.pdf$/i, '').replace(/[\\/:*?"<>|]/g, '_');
    const outName = `${baseName}_Signed.pdf`;

    try {
      const created = await global.MicahBridge.file.createDocumentPicker(outName, 'application/pdf');
      if (!created || created.cancelled) return;

      global.MicahApp.showLoading('Embedding Annotations (Vector PDF)...', `Page ${annotState.pageIndex + 1}`, 15);
      await yieldFrame();

      // 1. Render ONLY transparent overlay (no background image -> preserves 100% vector PDF text!)
      const ovCanvas = document.createElement('canvas');
      ovCanvas.width = Math.min(2000, annotState.naturalW || 1400);
      ovCanvas.height = Math.round(ovCanvas.width * (annotState.naturalH / Math.max(1, annotState.naturalW)));
      const ovCtx = ovCanvas.getContext('2d');
      drawOverlayItems(ovCtx, ovCanvas.width, ovCanvas.height, false);
      const pngBytes = global.MicahBridge.utils.base64ToUint8Array(ovCanvas.toDataURL('image/png'));

      // 2. Load original PDF & stamp overlay accounting for PDF page rotation
      const PDFLib = await ensurePdfLib();
      const { bytes } = await global.MicahBridge.file.readFileBytes(docSession.uri, (pct) => {
        global.MicahApp.updateLoading('Reading original PDF...', 15 + Math.round(pct * 0.45));
      });

      global.MicahApp.updateLoading('Stamping onto PDF page...', 70);
      await yieldFrame();
      const pdfDoc = await PDFLib.PDFDocument.load(bytes, { ignoreEncryption: true });
      const pngImage = await pdfDoc.embedPng(pngBytes);
      const targetPage = pdfDoc.getPage(annotState.pageIndex);
      const { width, height } = targetPage.getSize();
      const rot = ((targetPage.getRotation().angle % 360) + 360) % 360;

      if (rot === 90) {
        targetPage.drawImage(pngImage, { x: width, y: 0, width: height, height: width, rotate: PDFLib.degrees(90) });
      } else if (rot === 180) {
        targetPage.drawImage(pngImage, { x: width, y: height, width, height, rotate: PDFLib.degrees(180) });
      } else if (rot === 270) {
        targetPage.drawImage(pngImage, { x: 0, y: height, width: height, height: width, rotate: PDFLib.degrees(-90) });
      } else {
        targetPage.drawImage(pngImage, { x: 0, y: 0, width, height });
      }

      const finalBytes = await pdfDoc.save();
      const saved = await global.MicahBridge.file.writeFileBytes(finalBytes, {
        targetUri: created.uri,
        fileName: created.name || outName,
        mimeType: 'application/pdf',
        addToRecent: true,
        onProgress: (p) => global.MicahApp.updateLoading('Saving annotated PDF...', 80 + Math.round(p * 0.19))
      });

      const reloadPage = annotState.pageIndex + 1;
      closeAnnotateStudio();
      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Saved ${saved.name || outName}`, 'success', 2600);

      await openPdfFile({
        uri: saved.uri,
        name: saved.name || outName,
        size: finalBytes.length,
        mimeType: 'application/pdf',
        extension: 'pdf'
      });
      if (reloadPage > 1) scrollToPage(reloadPage, false);
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Save annotated PDF failed:', err);
      global.MicahApp.toast(err.message || 'Unable to save annotated PDF', 'error', 4000);
    }
  }
  // =========================================================================
  // Converters & Native Actions: Bilingual PDF -> Word OCR, JPG, Print, Share
  // =========================================================================

  function openToolsModal() {
    if (!docSession) {
      global.MicahApp.toast('Open a PDF file first.', 'info');
      return;
    }
    syncOcrLanguageFromNative();
    injectPdfProUI();
    syncOcrLangPillsUI();

    const fromInp = $('pdf-ocr-from');
    const toInp = $('pdf-ocr-to');
    if (fromInp) {
      fromInp.max = String(docSession.pageCount);
      fromInp.value = String(currentPage);
    }
    if (toInp) {
      toInp.max = String(docSession.pageCount);
      toInp.value = String(Math.min(docSession.pageCount, currentPage + 4));
    }

    const spFrom = $('pdf-split-from');
    const spTo = $('pdf-split-to');
    if (spFrom) {
      spFrom.max = String(docSession.pageCount);
      spFrom.value = String(currentPage);
    }
    if (spTo) {
      spTo.max = String(docSession.pageCount);
      spTo.value = String(docSession.pageCount);
    }

    const m = $('pdf-tools-modal');
    if (m) m.classList.remove('hidden');
  }

  function closeToolsModal() {
    const m = $('pdf-tools-modal');
    if (m) m.classList.add('hidden');
  }

  async function convertPdfRangeToWord(startPageOneBased, endPageOneBased) {
    if (!docSession) return;
    const fromP = Math.max(1, Math.min(docSession.pageCount, startPageOneBased));
    const toP = Math.max(fromP, Math.min(docSession.pageCount, endPageOneBased));
    const count = (toP - fromP) + 1;
    const activeLang = currentOcrLang;
    const activeLbl = langLabel(activeLang);

    setOcrLanguage(activeLang);
    closeToolsModal();
    ocrInProgress = true;
    global.MicahApp.showLoading(
      `PDF → Word OCR (${activeLbl})...`,
      `Page ${fromP} of ${toP} (${count} page${count > 1 ? 's' : ''})`,
      2
    );

    try {
      const scanApi = global.MicahBridge.scan;
      let res;
      if (scanApi && typeof scanApi.recognizeTextFromPdfPagesWithLang === 'function') {
        res = await scanApi.recognizeTextFromPdfPagesWithLang(
          docSession.docId,
          fromP - 1,
          toP - 1,
          activeLang
        );
      } else {
        res = await scanApi.recognizeTextFromPdfPages(docSession.docId, fromP - 1, toP - 1);
      }
      ocrInProgress = false;
      global.MicahApp.hideLoading();

      const extracted = (res && res.fullText ? res.fullText : '').trim();
      if (!extracted) {
        global.MicahApp.toast('No readable text detected on the selected page(s).', 'info', 3200);
        return;
      }

      const baseName = docSession.fileName.replace(/\.pdf$/i, '');
      await global.MicahApp.openModule('word', {
        importPlainText: {
          title: `${baseName}_Converted.docx`,
          text: extracted
        }
      });
      global.MicahApp.toast(`Converted ${count} page(s) to Word Studio (${activeLbl})`, 'success');
    } catch (err) {
      ocrInProgress = false;
      global.MicahApp.hideLoading();
      console.error('PDF-to-Word OCR failed:', err);
      global.MicahApp.toast(err.message || 'PDF-to-Word conversion failed', 'error', 4000);
    }
  }

  async function exportCurrentPageImage(action) {
    if (!docSession) return;
    closeToolsModal();
    const baseName = docSession.fileName.replace(/\.pdf$/i, '');
    const fileName = `${baseName}_Page${currentPage}.jpg`;

    try {
      global.MicahApp.showLoading('Rendering High-Res Page...', `Page ${currentPage}`);
      const res = await global.MicahBridge.pdf.exportPdfPageAsImage(docSession.docId, currentPage - 1, 1800);
      global.MicahApp.hideLoading();

      if (action === 'save') {
        const picked = await global.MicahBridge.file.createDocumentPicker(fileName, 'image/jpeg');
        if (!picked || picked.cancelled) return;
        global.MicahApp.showLoading('Saving JPG...');
        const bytes = global.MicahBridge.utils.base64ToUint8Array(res.dataUrl);
        await global.MicahBridge.file.writeFileBytes(bytes, {
          targetUri: picked.uri,
          fileName: picked.name || fileName,
          mimeType: 'image/jpeg',
          addToRecent: true
        });
        global.MicahApp.hideLoading();
        global.MicahApp.toast(`Saved ${picked.name || fileName}`, 'success');
      } else {
        await global.MicahBridge.file.shareFile(res.path, fileName, 'image/jpeg');
      }
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('PDF page image export failed:', err);
      global.MicahApp.toast(err.message || 'Page image export failed', 'error');
    }
  }

  async function printCurrentPdf() {
    if (!docSession) return;
    closeToolsModal();
    try {
      await global.MicahBridge.pdf.printPdfFile(docSession.uri, docSession.fileName);
    } catch (err) {
      console.error('PDF print failed:', err);
      global.MicahApp.toast(err.message || 'Print failed', 'error');
    }
  }

  async function shareCurrentPdf() {
    if (!docSession) return;
    closeToolsModal();
    try {
      global.MicahApp.showLoading('Preparing PDF for Share...');
      await global.MicahBridge.file.shareFile(docSession.uri, docSession.fileName, 'application/pdf');
      global.MicahApp.hideLoading();
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('PDF share failed:', err);
      global.MicahApp.toast(err.message || 'Share failed', 'error');
    }
  }

  // =========================================================================
  // UI Event Wiring & Module Lifecycle
  // =========================================================================

  function wireUIEvents() {
    $('pdf-btn-back').addEventListener('click', () => global.MicahApp.closeActiveModule(true));
    $('pdf-btn-open').addEventListener('click', pickAndOpenPdf);
    $('pdf-empty-btn-open').addEventListener('click', pickAndOpenPdf);
    $('pdf-btn-tools').addEventListener('click', openToolsModal);

    // Toolbar
    $('pdf-btn-thumbs').addEventListener('click', () => toggleThumbsDrawer());
    $('pdf-thumbs-close').addEventListener('click', () => toggleThumbsDrawer(false));
    $('pdf-btn-zoom-out').addEventListener('click', () => applyZoom(zoomLevel - 0.2));
    $('pdf-btn-zoom-in').addEventListener('click', () => applyZoom(zoomLevel + 0.2));
    $('pdf-btn-zoom-fit').addEventListener('click', () => applyZoom(1.0));
    $('pdf-btn-night').addEventListener('click', () => {
      nightMode = !nightMode;
      $('pdf-viewport').classList.toggle('night-mode', nightMode);
      $('pdf-btn-night').classList.toggle('active', nightMode);
    });
    $('pdf-btn-print').addEventListener('click', printCurrentPdf);
    $('pdf-btn-share').addEventListener('click', shareCurrentPdf);
    if ($('pdf-btn-quick-sign')) {
      $('pdf-btn-quick-sign').addEventListener('click', openAnnotateStudio);
    }

    // Viewport scroll tracking
    $('pdf-viewport').addEventListener('scroll', () => {
      if (scrollSyncTimer) clearTimeout(scrollSyncTimer);
      scrollSyncTimer = setTimeout(syncCurrentPageFromScroll, 80);
    }, { passive: true });

    // Thumbnails click
    $('pdf-thumbs-grid').addEventListener('click', (e) => {
      const btn = e.target.closest('.pdf-thumb-item[data-thumb-page]');
      if (!btn) return;
      const pageNum = Number(btn.getAttribute('data-thumb-page')) + 1;
      toggleThumbsDrawer(false);
      scrollToPage(pageNum, false);
    });

    // Bottom Navigation & Scrubber
    $('pdf-btn-prev').addEventListener('click', () => scrollToPage(currentPage - 1, true));
    $('pdf-btn-next').addEventListener('click', () => scrollToPage(currentPage + 1, true));
    $('pdf-btn-jump').addEventListener('click', promptJumpToPage);
    $('pdf-page-slider').addEventListener('input', (e) => {
      const n = parseInt(e.target.value, 10);
      if (Number.isFinite(n)) {
        const pill = $('pdf-btn-jump');
        if (pill && docSession) pill.textContent = `${n} / ${docSession.pageCount}`;
      }
    });
    $('pdf-page-slider').addEventListener('change', (e) => {
      const n = parseInt(e.target.value, 10);
      if (Number.isFinite(n)) scrollToPage(n, false);
    });

    // Tools & Converters Modal (OCR Language Pills + PDF Pro Tools)
    $('pdf-tools-close').addEventListener('click', closeToolsModal);
    $('pdf-tools-modal').addEventListener('click', (e) => {
      const langPill = e.target.closest('[data-pdf-ocr-lang]');
      if (langPill) {
        const nextLang = langPill.getAttribute('data-pdf-ocr-lang');
        setOcrLanguage(nextLang);
        global.MicahApp.toast(`OCR: ${langLabel(nextLang)}`, 'info', 1200);
        return;
      }
      if (e.target.closest('#pdf-pro-btn-annotate')) { openAnnotateStudio(); return; }
      if (e.target.closest('#pdf-pro-btn-merge')) { openMergeModal(); return; }
      if (e.target.closest('#pdf-pro-btn-split')) { splitCurrentPdfRange(); return; }
      if (e.target === $('pdf-tools-modal')) closeToolsModal();
    });
    $('pdf-act-ocr-current').addEventListener('click', () => convertPdfRangeToWord(currentPage, currentPage));
    $('pdf-act-ocr-range').addEventListener('click', () => {
      const fromV = parseInt($('pdf-ocr-from').value, 10) || currentPage;
      const toV = parseInt($('pdf-ocr-to').value, 10) || fromV;
      convertPdfRangeToWord(fromV, toV);
    });
    $('pdf-act-save-img').addEventListener('click', () => exportCurrentPageImage('save'));
    $('pdf-act-share-img').addEventListener('click', () => exportCurrentPageImage('share'));
    $('pdf-act-modal-print').addEventListener('click', printCurrentPdf);
    $('pdf-act-modal-share').addEventListener('click', shareCurrentPdf);

    // Merge Modal Events
    if ($('pdf-merge-close')) $('pdf-merge-close').addEventListener('click', closeMergeModal);
    if ($('pdf-merge-modal')) {
      $('pdf-merge-modal').addEventListener('click', (e) => {
        if (e.target === $('pdf-merge-modal')) closeMergeModal();
      });
    }
    if ($('pdf-merge-add')) $('pdf-merge-add').addEventListener('click', addPdfToMergeQueue);
    if ($('pdf-merge-save')) $('pdf-merge-save').addEventListener('click', () => executeMergeQueue(false));
    if ($('pdf-merge-share')) $('pdf-merge-share').addEventListener('click', () => executeMergeQueue(true));
    if ($('pdf-merge-list')) {
      $('pdf-merge-list').addEventListener('click', (e) => {
        const btn = e.target.closest('[data-mq-act]');
        const row = e.target.closest('[data-mq-idx]');
        if (!btn || !row) return;
        const idx = Number(row.getAttribute('data-mq-idx'));
        const act = btn.getAttribute('data-mq-act');
        if (act === 'del') {
          mergeQueue.splice(idx, 1);
        } else if (act === 'up' && idx > 0) {
          const [m] = mergeQueue.splice(idx, 1);
          mergeQueue.splice(idx - 1, 0, m);
        } else if (act === 'down' && idx < mergeQueue.length - 1) {
          const [m] = mergeQueue.splice(idx, 1);
          mergeQueue.splice(idx + 1, 0, m);
        }
        renderMergeQueue();
      });
    }

    // Annotate & Sign Studio Events
    if ($('pdf-annot-cancel')) $('pdf-annot-cancel').addEventListener('click', closeAnnotateStudio);
    if ($('pdf-annot-save')) $('pdf-annot-save').addEventListener('click', saveAnnotatedPdf);
    if ($('pdf-annot-undo')) {
      $('pdf-annot-undo').addEventListener('click', () => {
        if (annotState.strokes.length > 0) {
          annotState.strokes.pop();
        } else if (annotState.signatures.length > 0) {
          annotState.signatures.pop();
          annotState.selectedSigId = null;
        }
        redrawAnnotCanvas();
      });
    }
    if ($('pdf-annot-clear')) {
      $('pdf-annot-clear').addEventListener('click', () => {
        annotState.strokes = [];
        annotState.signatures = [];
        annotState.selectedSigId = null;
        redrawAnnotCanvas();
      });
    }
    if ($('pdf-annot-open-sig')) $('pdf-annot-open-sig').addEventListener('click', openSignaturePad);
    if ($('pdf-annot-sig-del')) {
      $('pdf-annot-sig-del').addEventListener('click', () => {
        if (!annotState.selectedSigId) return;
        annotState.signatures = annotState.signatures.filter((s) => s.id !== annotState.selectedSigId);
        annotState.selectedSigId = null;
        redrawAnnotCanvas();
      });
    }
    if ($('pdf-annot-overlay')) {
      $('pdf-annot-overlay').addEventListener('click', (e) => {
        const toolBtn = e.target.closest('[data-annot-tool]');
        if (toolBtn) {
          setAnnotTool(toolBtn.getAttribute('data-annot-tool'));
          return;
        }
        const sw = e.target.closest('[data-annot-color]');
        if (sw) {
          annotState.color = sw.getAttribute('data-annot-color');
          rootEl.querySelectorAll('[data-annot-color]').forEach((el) => el.classList.toggle('active', el === sw));
        }
      });
    }
    if ($('pdf-annot-size')) {
      $('pdf-annot-size').addEventListener('input', (e) => {
        annotState.size = Number(e.target.value) || 8;
      });
    }
    wireAnnotatePointerEvents();

    // Signature Pad Events
    if ($('pdf-sig-close')) $('pdf-sig-close').addEventListener('click', closeSignaturePad);
    if ($('pdf-sig-clear')) $('pdf-sig-clear').addEventListener('click', clearSignaturePad);
    if ($('pdf-sig-apply')) $('pdf-sig-apply').addEventListener('click', applyDrawnSignature);
    if ($('pdf-sig-use-saved')) {
      $('pdf-sig-use-saved').addEventListener('click', () => {
        try {
          const saved = localStorage.getItem(SAVED_SIGNATURE_KEY);
          if (saved) placeSignatureDataUrlOnPage(saved);
        } catch (_) {}
      });
    }
    if ($('pdf-sig-modal')) {
      $('pdf-sig-modal').addEventListener('click', (e) => {
        const sw = e.target.closest('[data-sig-color]');
        if (sw) {
          sigPadState.color = sw.getAttribute('data-sig-color');
          rootEl.querySelectorAll('[data-sig-color]').forEach((el) => el.classList.toggle('active', el === sw));
          return;
        }
        if (e.target === $('pdf-sig-modal')) closeSignaturePad();
      });
    }
    wireSignaturePadEvents();
  }

  global.MicahApp.registerModule('pdf', {
    async mount(containerEl, options = {}) {
      rootEl = containerEl;
      docSession = null;
      currentPage = 1;
      zoomLevel = 1.0;
      nightMode = false;
      ocrInProgress = false;
      mergeQueue = [];

      if (global.MicahI18n) {
        global.MicahI18n.applyToDOM(rootEl);
      }

      syncOcrLanguageFromNative();
      injectPdfProUI();
      wireUIEvents();

      ocrProgressUnsub = global.MicahBridge.on('ocrProgress', (prog) => {
        if (!prog || !ocrInProgress) return;
        global.MicahApp.updateLoading(
          `OCR Page ${prog.currentPage} (${prog.processed} / ${prog.total}) • ${langLabel(currentOcrLang)}`,
          Number(prog.percent || 0)
        );
      });

      resizeHandler = () => {
        if (annotState.open) {
          sizeAnnotCanvasToStage();
          redrawAnnotCanvas();
        }
        if (docSession) {
          const prevZ = zoomLevel;
          zoomLevel = 0;
          applyZoom(prevZ);
        }
      };
      global.addEventListener('resize', resizeHandler);

      if (options.openFile) {
        await openPdfFile(options.openFile);
      }
    },

    async unmount() {
      ocrInProgress = false;
      closeSignaturePad();
      closeAnnotateStudio();
      closeMergeModal();
      if (scrollSyncTimer) {
        clearTimeout(scrollSyncTimer);
        scrollSyncTimer = null;
      }
      if (resizeHandler) {
        global.removeEventListener('resize', resizeHandler);
        resizeHandler = null;
      }
      if (ocrProgressUnsub) {
        ocrProgressUnsub();
        ocrProgressUnsub = null;
      }
      await closeCurrentPdfSession();
      rootEl = null;
    },

    hasUnsavedChanges() {
      return false;
    },

    onBack() {
      if (sigPadState.open) {
        closeSignaturePad();
        return true;
      }
      if (annotState.open) {
        closeAnnotateStudio();
        return true;
      }
      const mergeModal = $('pdf-merge-modal');
      if (mergeModal && !mergeModal.classList.contains('hidden')) {
        closeMergeModal();
        return true;
      }
      const toolsModal = $('pdf-tools-modal');
      if (toolsModal && !toolsModal.classList.contains('hidden')) {
        closeToolsModal();
        return true;
      }
      const drawer = $('pdf-thumbs-drawer');
      if (drawer && !drawer.classList.contains('hidden')) {
        toggleThumbsDrawer(false);
        return true;
      }
      return false;
    }
  });
})(window);

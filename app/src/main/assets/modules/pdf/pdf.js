/**
 * MICAH Office Next — Unlimited Native PDF Reader & Converters Module
 * Connects to PdfNativeBridge (Android PdfRenderer on dedicated background thread).
 * Supports 1,000+ pages & 100MB+ files via IntersectionObserver lazy rendering,
 * bounded in-memory page eviction, lazy thumbnail drawer, streaming print,
 * high-res page-to-JPG export, and bilingual offline PDF-to-Word OCR (Amharic/English).
 */
(function (global) {
  'use strict';

  // Register PDF Reader bilingual strings
  if (global.MicahI18n && typeof global.MicahI18n.extendDictionary === 'function') {
    global.MicahI18n.extendDictionary(
      {
        'pdf.noFileMeta': '1,000+ Page Native Engine',
        'pdf.tools': 'Tools',
        'pdf.nightMode': 'Night',
        'pdf.emptyTitle': 'Universal Native PDF Reader',
        'pdf.emptyDesc': 'Open 1,000+ page & 100MB+ PDFs smoothly with lazy page rendering, native streaming print, and bilingual offline PDF-to-Word OCR.',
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
        'pdf.quickActions': 'Document Actions'
      },
      {
        'pdf.noFileMeta': '1,000+ ገጽ ፈጣን አንባቢ',
        'pdf.tools': 'መሣሪያዎች',
        'pdf.nightMode': 'የማታ ዕይታ',
        'pdf.emptyTitle': 'ሁለገብ የPDF አንባቢ',
        'pdf.emptyDesc': '1,000+ ገጽ እና 100MB+ PDF ፋይሎችን በፍጥነት ይክፈቱ፣ ፕሪንት ያድርጉ እና ያለ ኢንተርኔት አማርኛ/እንግሊዝኛ ወደ Word ይቀይሩ።',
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
        'pdf.quickActions': 'የሰነድ ተግባራት'
      }
    );
  }

  const MAX_RENDERED_PAGES_IN_DOM = 14; // Keeps RAM flat even on 1,500-page PDFs
  const MAX_RENDERED_THUMBS_IN_DOM = 36;

  let rootEl = null;
  let docSession = null; // { docId, uri, fileName, fileSize, pageCount, aspectRatio }
  let currentPage = 1;   // 1-based active page
  let zoomLevel = 1.0;
  let nightMode = false;

  // Shared OCR Language State
  let currentOcrLang = 'amh+eng';
  let ocrCaps = { ethiopicReady: true };
  let ocrInProgress = false;

  // Virtualized Rendering State
  let pageObserver = null;
  let thumbObserver = null;
  const renderedPages = new Map();  // pageIndex -> lastAccessTimestamp
  const renderingPages = new Set(); // pageIndex currently in-flight
  const renderedThumbs = new Map(); // pageIndex -> lastAccessTimestamp
  const renderingThumbs = new Set();

  let scrollSyncTimer = null;
  let resizeHandler = null;
  let ocrProgressUnsub = null;

  const $ = (id) => (rootEl ? rootEl.querySelector(`#${id}`) : null);

  function t(key, fallback) {
    if (global.MicahI18n && typeof global.MicahI18n.t === 'function') {
      const val = global.MicahI18n.t(key);
      if (val && val !== key) return val;
    }
    return fallback;
  }

  // =========================================================================
  // Shared Bilingual OCR Language Selector (Synced with Scan Studio)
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
        return;
      }
      if (global.MicahScanBridge && typeof global.MicahScanBridge.getOcrCapabilitiesJson === 'function') {
        const parsed = JSON.parse(global.MicahScanBridge.getOcrCapabilitiesJson());
        if (parsed && typeof parsed === 'object') {
          currentOcrLang = normalizeOcrLang(parsed.language || currentOcrLang);
          ocrCaps = { ethiopicReady: Boolean(parsed.ethiopicReady) };
        }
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
      } else if (global.MicahScanBridge && typeof global.MicahScanBridge.setOcrLanguage === 'function') {
        global.MicahScanBridge.setOcrLanguage(currentOcrLang);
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

  function injectOcrLangStylesOnce() {
    if (document.getElementById('micah-pdf-ocr-lang-css')) return;
    const style = document.createElement('style');
    style.id = 'micah-pdf-ocr-lang-css';
    style.textContent = `
      .pdf-ocr-lang-bar {
        display: flex; align-items: center; justify-content: space-between; gap: 8px;
        padding: 7px 10px; margin: 6px 0 8px 0; border-radius: 10px;
        background: #0C2144; border: 1px solid rgba(0, 200, 240, 0.28);
        font-size: 12px; color: #91A5BD; flex-wrap: wrap;
      }
      .pdf-ocr-lang-group { display: flex; align-items: center; gap: 6px; flex-wrap: nowrap; }
      .pdf-lang-pill {
        border: 1px solid rgba(145, 165, 189, 0.4); background: #06142B; color: #F5FAFF;
        border-radius: 999px; padding: 4px 11px; font-size: 11px; font-weight: 600; cursor: pointer;
      }
      .pdf-lang-pill.active {
        background: #00C8F0; border-color: #00C8F0; color: #06142B;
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
        return { parent: group, before: row };
      }
    }
    return { parent: fromEl.parentElement, before: fromEl };
  }

  function injectOcrLangBar() {
    if (!rootEl || $('pdf-ocr-lang-bar')) return;
    injectOcrLangStylesOnce();

    const mount = findOcrInsertPoint();
    if (!mount || !mount.parent) return;

    const bar = document.createElement('div');
    bar.id = 'pdf-ocr-lang-bar';
    bar.className = 'pdf-ocr-lang-bar';

    const labelSpan = document.createElement('span');
    labelSpan.id = 'pdf-ocr-lang-label';

    const groupDiv = document.createElement('div');
    groupDiv.className = 'pdf-ocr-lang-group';
    [
      { code: 'amh+eng', text: 'EN+አማ' },
      { code: 'amh', text: 'አማ' },
      { code: 'eng', text: 'EN' }
    ].forEach((opt) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'pdf-lang-pill';
      btn.setAttribute('data-pdf-ocr-lang', opt.code);
      btn.textContent = opt.text;
      groupDiv.appendChild(btn);
    });

    bar.appendChild(labelSpan);
    bar.appendChild(groupDiv);
    mount.parent.insertBefore(bar, mount.before || null);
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
  // Lazy Page Rendering & LRU Memory Eviction
  // =========================================================================

  async function requestRenderPage(pageIndex, slotEl) {
    if (!docSession || !slotEl) return;
    if (renderedPages.has(pageIndex) || renderingPages.has(pageIndex)) {
      if (renderedPages.has(pageIndex)) {
        renderedPages.set(pageIndex, Date.now());
      }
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
    const candidates = Array.from(renderedPages.keys()).sort((a, b) => {
      const distA = Math.abs(a - currentZero);
      const distB = Math.abs(b - currentZero);
      return distB - distA;
    });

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
  // =========================================================================
  // Zoom, Scroll Sync, Page Jump & Collapsible Lazy Thumbnail Drawer
  // =========================================================================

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

    // Binary search over page slots (O(log N) instant even for 5,000 pages)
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
  // Converters & Native Actions: Bilingual PDF -> Word OCR, JPG, Print, Share
  // =========================================================================

  function openToolsModal() {
    if (!docSession) {
      global.MicahApp.toast('Open a PDF file first.', 'info');
      return;
    }
    syncOcrLanguageFromNative();
    injectOcrLangBar();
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
        res = await scanApi.recognizeTextFromPdfPages(
          docSession.docId,
          fromP - 1,
          toP - 1
        );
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

    // Tools & Converters Modal (including OCR Language Pills)
    $('pdf-tools-close').addEventListener('click', closeToolsModal);
    $('pdf-tools-modal').addEventListener('click', (e) => {
      const langPill = e.target.closest('[data-pdf-ocr-lang]');
      if (langPill) {
        const nextLang = langPill.getAttribute('data-pdf-ocr-lang');
        setOcrLanguage(nextLang);
        global.MicahApp.toast(`OCR: ${langLabel(nextLang)}`, 'info', 1200);
        return;
      }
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
  }

  global.MicahApp.registerModule('pdf', {
    async mount(containerEl, options = {}) {
      rootEl = containerEl;
      docSession = null;
      currentPage = 1;
      zoomLevel = 1.0;
      nightMode = false;
      ocrInProgress = false;

      if (global.MicahI18n) {
        global.MicahI18n.applyToDOM(rootEl);
      }

      syncOcrLanguageFromNative();
      injectOcrLangBar();
      wireUIEvents();

      // Listen for live multi-page OCR progress events from ScannerManager.java
      ocrProgressUnsub = global.MicahBridge.on('ocrProgress', (prog) => {
        if (!prog || !ocrInProgress) return;
        global.MicahApp.updateLoading(
          `OCR Page ${prog.currentPage} (${prog.processed} / ${prog.total}) • ${langLabel(currentOcrLang)}`,
          Number(prog.percent || 0)
        );
      });

      resizeHandler = () => {
        if (docSession) {
          const prevZ = zoomLevel;
          zoomLevel = 0; // force recalc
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

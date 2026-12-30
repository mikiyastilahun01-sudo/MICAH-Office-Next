/**
 * MICAH Office Next — Scan Studio Module
 * Integrates Google ML Kit Document Scanner with automatic Offline Camera fallback,
 * Batch Multi-Photo Gallery Import (up to 50 photos at once), interactive touch
 * Crop/Rotate/Filter canvas editor, Bilingual Offline OCR (Amharic/Ethiopic + English),
 * and multi-page PDF / High-Res Image export.
 */
(function (global) {
  'use strict';

  // Register Scan Studio bilingual strings
  if (global.MicahI18n && typeof global.MicahI18n.extendDictionary === 'function') {
    global.MicahI18n.extendDictionary(
      {
        'scan.btnScan': 'Scan',
        'scan.btnGallery': 'Gallery',
        'scan.emptyTitle': 'Document Scanner & Bilingual OCR',
        'scan.emptyDesc': 'Auto edge detection, offline camera fallback, multi-photo gallery import, crop, shadow removal, filters, multi-page PDF and offline Amharic/English OCR.',
        'scan.startCamera': 'Start ML Kit Scan',
        'scan.offlineCamera': 'Offline Camera',
        'scan.importGallery': 'Import Photos (Multi)',
        'scan.editPage': 'Crop & Filter',
        'scan.ocrPage': 'OCR Text',
        'scan.ocrAll': 'OCR All',
        'scan.ocrLangLabel': 'OCR Language:',
        'scan.rerunOcr': 'Re-run',
        'scan.fallbackNotice': 'Switched to Offline Camera — use Crop & Filter to enhance.',
        'scan.editorTitle': 'Crop & Enhance',
        'scan.reset': 'Reset',
        'scan.applySave': 'Apply',
        'scan.tabFilters': 'Filters',
        'scan.tabAdjust': 'Adjust',
        'scan.tabCrop': 'Crop & Rotate',
        'scan.fltOriginal': 'Original',
        'scan.fltMagic': 'Magic Doc',
        'scan.fltBW': 'B&W Crisp',
        'scan.fltGray': 'Grayscale',
        'scan.fltShadow': 'De-Shadow',
        'scan.brightness': 'Brightness',
        'scan.contrast': 'Contrast',
        'scan.saturation': 'Saturation',
        'scan.flipH': 'Flip H',
        'scan.toggleCrop': 'Crop Box',
        'scan.commitCrop': 'Cut Crop',
        'scan.ocrTitle': 'Extracted Text (Offline OCR)',
        'scan.saveTxt': 'Save .TXT',
        'scan.sendToWord': 'Send to Word Studio',
        'scan.exportTitle': 'Export & Share Scan',
        'scan.exportPdfGroup': 'Multi-Page PDF Document',
        'scan.pageSize': 'Page Size',
        'scan.savePdf': 'Save PDF',
        'scan.sharePdf': 'Share PDF',
        'scan.openInReader': 'Open in Reader',
        'scan.exportImgGroup': 'Current Page High-Res Image',
        'scan.imgFormat': 'Format',
        'scan.saveImage': 'Save Image',
        'scan.shareImage': 'Share Image'
      },
      {
        'scan.btnScan': 'ስካን',
        'scan.btnGallery': 'ጋለሪ',
        'scan.emptyTitle': 'የሰነድ ስካነር እና የአማርኛ/እንግሊዝኛ OCR',
        'scan.emptyDesc': 'ራስ-ሰር ጠርዝ መለየት፣ የOffline ካሜራ አማራጭ፣ ብዙ ፎቶ በአንዴ ማስገባት፣ መቁረጥ፣ ፊልተሮች፣ ባለብዙ ገጽ PDF እና ያለ ኢንተርኔት አማርኛ/እንግሊዝኛ OCR።',
        'scan.startCamera': 'በML Kit ስካን ጀምር',
        'scan.offlineCamera': 'Offline ካሜራ',
        'scan.importGallery': 'ፎቶዎች ከጋለሪ (ብዙ)',
        'scan.editPage': 'ቁረጥ እና ፊልተር',
        'scan.ocrPage': 'ጽሑፍ አውጣ (OCR)',
        'scan.ocrAll': 'ሁሉንም OCR',
        'scan.ocrLangLabel': 'የOCR ቋንቋ፦',
        'scan.rerunOcr': 'ዳግም አውጣ',
        'scan.fallbackNotice': 'ወደ Offline ካሜራ ተቀይሯል — ገጹን ለማጥራት ቁረጥ እና ፊልተር ተጠቀም።',
        'scan.editorTitle': 'መቁረጥ እና ማጥራት',
        'scan.reset': 'መልስ',
        'scan.applySave': 'ተግብር',
        'scan.tabFilters': 'ፊልተሮች',
        'scan.tabAdjust': 'ማስተካከያ',
        'scan.tabCrop': 'ቁረጥ እና አዙር',
        'scan.fltOriginal': 'መጀመሪያ',
        'scan.fltMagic': 'ማጂክ ሰነድ',
        'scan.fltBW': 'ጥቁር እና ነጭ',
        'scan.fltGray': 'ግራጫ (Gray)',
        'scan.fltShadow': 'ጥላ አጥፋ',
        'scan.brightness': 'ብርሃን',
        'scan.contrast': 'ንፅፅር',
        'scan.saturation': 'ቀለም',
        'scan.flipH': 'ገልብጥ',
        'scan.toggleCrop': 'መቁረጫ ሳጥን',
        'scan.commitCrop': 'ቁረጥ',
        'scan.ocrTitle': 'የወጣ ጽሑፍ (Offline OCR)',
        'scan.saveTxt': '.TXT አስቀምጥ',
        'scan.sendToWord': 'ወደ Word ስቱዲዮ ላክ',
        'scan.exportTitle': 'ስካን ላክ እና አጋራ',
        'scan.exportPdfGroup': 'ባለብዙ ገጽ PDF ሰነድ',
        'scan.pageSize': 'የገጽ መጠን',
        'scan.savePdf': 'PDF አስቀምጥ',
        'scan.sharePdf': 'PDF አጋራ',
        'scan.openInReader': 'በPDF አንባቢ ክፈት',
        'scan.exportImgGroup': 'የአሁኑ ገጽ ጥራት ያለው ምስል',
        'scan.imgFormat': 'ዓይነት',
        'scan.saveImage': 'ምስል አስቀምጥ',
        'scan.shareImage': 'ምስል አጋራ'
      }
    );
  }

  let rootEl = null;
  let pages = []; // [{ id, path, name, previewDataUrl, width, height }]
  let activeIndex = -1;
  let isDirty = false;
  let draftId = 'scan_active';
  let draftSaveTimer = null;

  // Multi-photo gallery import progress state
  let galleryProgressUnsub = null;
  let galleryImporting = false;

  // OCR language & metadata state
  let currentOcrLang = 'amh+eng';
  let ocrCaps = { ethiopicReady: true, offlineCameraReady: true };
  let lastOcrScope = 'page'; // 'page' | 'all'
  let lastOcrMeta = null;

  // Editor state
  let editorOpen = false;
  let origImageObj = null;
  let workingCanvas = null;
  let editorFilter = 'original';
  let editorBrightness = 0;
  let editorContrast = 0;
  let editorSaturation = 0;
  let cropActive = false;
  let cropRect = { x: 0.08, y: 0.08, w: 0.84, h: 0.84 };
  let dragState = null;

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

  function sanitizeBaseName(raw) {
    const cleaned = String(raw || 'MICAH_Scan')
      .replace(/\.[^.]+$/, '')
      .replace(/[\\/:*?"<>|]/g, '_')
      .trim();
    return cleaned || 'MICAH_Scan';
  }

  function makePageId() {
    return `pg_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  }

  function loadImageElement(src) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => reject(new Error('Failed to decode image into canvas'));
      img.src = src;
    });
  }

  // =========================================================================
  // Bilingual OCR Language & Offline Camera Controls
  // =========================================================================

  function normalizeLang(lang) {
    const clean = String(lang || '').trim().toLowerCase();
    if (clean === 'amh' || clean === 'am' || clean === 'ethiopic') return 'amh';
    if (clean === 'eng' || clean === 'en') return 'eng';
    return 'amh+eng';
  }

  function langLabel(lang) {
    const norm = normalizeLang(lang);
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
          ocrCaps = {
            ethiopicReady: Boolean(caps.ethiopicReady),
            offlineCameraReady: Boolean(caps.offlineCameraReady)
          };
          if (caps.language) currentOcrLang = normalizeLang(caps.language);
          return;
        }
      }
      if (scanApi && typeof scanApi.getOcrLanguage === 'function') {
        currentOcrLang = normalizeLang(scanApi.getOcrLanguage());
      }
    } catch (_) {
      currentOcrLang = 'amh+eng';
    }
  }

  function setOcrLanguage(lang) {
    currentOcrLang = normalizeLang(lang);
    try {
      const scanApi = global.MicahBridge && global.MicahBridge.scan;
      if (scanApi && typeof scanApi.setOcrLanguage === 'function') {
        scanApi.setOcrLanguage(currentOcrLang);
      }
    } catch (_) {
      // Ignore on older builds
    }
    syncOcrLangPillsUI();
  }

  function syncOcrLangPillsUI() {
    if (!rootEl) return;
    rootEl.querySelectorAll('[data-ocr-lang]').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-ocr-lang') === currentOcrLang);
    });
  }

  function injectPhase1StylesOnce() {
    if (document.getElementById('micah-scan-phase1-css')) return;
    const style = document.createElement('style');
    style.id = 'micah-scan-phase1-css';
    style.textContent = `
      .scan-ocr-lang-strip {
        display: flex; align-items: center; justify-content: space-between; gap: 8px;
        padding: 6px 12px; background: #0C2144; border-bottom: 1px solid rgba(0, 200, 240, 0.2);
        flex-shrink: 0; font-size: 12px; color: #91A5BD;
      }
      .scan-ocr-lang-group { display: flex; align-items: center; gap: 5px; flex-wrap: nowrap; }
      .scan-lang-pill {
        border: 1px solid rgba(145, 165, 189, 0.35); background: #06142B; color: #F5FAFF;
        border-radius: 999px; padding: 3px 10px; font-size: 11px; font-weight: 600; cursor: pointer;
      }
      .scan-lang-pill.active {
        background: #00C8F0; border-color: #00C8F0; color: #06142B;
      }
      .scan-offline-cam-btn {
        border: 1px solid #00C8F0; background: rgba(0, 200, 240, 0.12); color: #F5FAFF;
        border-radius: 10px; padding: 10px 16px; font-size: 13px; font-weight: 600; cursor: pointer;
      }
      .scan-ocr-modal-lang-bar {
        display: flex; align-items: center; justify-content: space-between; gap: 8px;
        margin-bottom: 8px; flex-wrap: wrap;
      }
      .scan-ocr-rerun-btn {
        border: 1px solid #96FF00; background: rgba(150, 255, 0, 0.14); color: #96FF00;
        border-radius: 8px; padding: 4px 10px; font-size: 11px; font-weight: 700; cursor: pointer;
      }
    `;
    document.head.appendChild(style);
  }

  function buildLangPillsHtml() {
    return `
      <div class="scan-ocr-lang-group">
        <button type="button" class="scan-lang-pill" data-ocr-lang="amh+eng">EN+አማ</button>
        <button type="button" class="scan-lang-pill" data-ocr-lang="amh">አማ</button>
        <button type="button" class="scan-lang-pill" data-ocr-lang="eng">EN</button>
      </div>
    `;
  }

  function injectOcrAndCameraControls() {
    injectPhase1StylesOnce();

    const emptyEl = $('scan-empty-state');
    const stageEl = $('scan-stage-wrap');
    if (!$('scan-ocr-lang-strip') && emptyEl && stageEl && emptyEl.parentElement && emptyEl.parentElement === stageEl.parentElement) {
      const strip = document.createElement('div');
      strip.id = 'scan-ocr-lang-strip';
      strip.className = 'scan-ocr-lang-strip';
      const ethStatus = ocrCaps.ethiopicReady ? '' : ' (EN only)';
      strip.innerHTML = `<span>${t('scan.ocrLangLabel', 'OCR Language:')}${ethStatus}</span>${buildLangPillsHtml()}`;
      emptyEl.parentElement.insertBefore(strip, emptyEl);
    }

    const emptyGalleryBtn = $('scan-empty-btn-gallery');
    if (!$('scan-empty-btn-offline-cam') && emptyGalleryBtn && emptyGalleryBtn.parentElement && ocrCaps.offlineCameraReady) {
      const btn = document.createElement('button');
      btn.id = 'scan-empty-btn-offline-cam';
      btn.type = 'button';
      btn.className = 'scan-offline-cam-btn';
      btn.textContent = t('scan.offlineCamera', 'Offline Camera');
      if (emptyGalleryBtn.nextSibling) {
        emptyGalleryBtn.parentElement.insertBefore(btn, emptyGalleryBtn.nextSibling);
      } else {
        emptyGalleryBtn.parentElement.appendChild(btn);
      }
    }

    const ocrTa = $('scan-ocr-textarea');
    if (!$('scan-ocr-modal-lang-bar') && ocrTa && ocrTa.parentElement) {
      const bar = document.createElement('div');
      bar.id = 'scan-ocr-modal-lang-bar';
      bar.className = 'scan-ocr-modal-lang-bar';
      bar.innerHTML = `${buildLangPillsHtml()}<button type="button" id="scan-ocr-rerun-btn" class="scan-ocr-rerun-btn">&#8635; ${t('scan.rerunOcr', 'Re-run')}</button>`;
      ocrTa.parentElement.insertBefore(bar, ocrTa);
    }

    syncOcrLangPillsUI();
  }

  function scheduleDraftSave() {
    isDirty = pages.length > 0;
    if (draftSaveTimer) clearTimeout(draftSaveTimer);
    draftSaveTimer = setTimeout(() => {
      persistDraftNow();
    }, 900);
  }

  async function persistDraftNow() {
    if (!pages.length) {
      try {
        await global.MicahBridge.file.deleteDraft('scan', draftId);
      } catch (_) {
        // Ignore cleanup failure
      }
      return;
    }
    const titleEl = $('scan-doc-title');
    const payload = {
      title: titleEl ? titleEl.value : 'MICAH_Scan',
      activeIndex,
      pages: pages.map((p) => ({
        id: p.id,
        path: p.path,
        name: p.name,
        width: p.width,
        height: p.height
      }))
    };
    try {
      await global.MicahBridge.file.saveDraft('scan', draftId, payload);
    } catch (err) {
      console.warn('Scan draft autosave failed:', err);
    }
  }
  // =========================================================================
  // Workspace Rendering & Page Management
  // =========================================================================

  function renderWorkspace() {
    const emptyEl = $('scan-empty-state');
    const stageEl = $('scan-stage-wrap');
    const previewImg = $('scan-preview-img');
    const counterEl = $('scan-page-counter');
    const btnLeft = $('scan-btn-move-left');
    const btnRight = $('scan-btn-move-right');
    const thumbsEl = $('scan-thumbs-list');

    if (!emptyEl || !stageEl) return;

    if (pages.length === 0) {
      activeIndex = -1;
      emptyEl.classList.remove('hidden');
      stageEl.classList.add('hidden');
      if (thumbsEl) thumbsEl.innerHTML = '';
      return;
    }

    if (activeIndex < 0) activeIndex = 0;
    if (activeIndex >= pages.length) activeIndex = pages.length - 1;

    emptyEl.classList.add('hidden');
    stageEl.classList.remove('hidden');

    const current = pages[activeIndex];
    if (previewImg) {
      previewImg.src = current.previewDataUrl;
    }
    if (counterEl) {
      counterEl.textContent = `${activeIndex + 1} / ${pages.length}`;
    }
    if (btnLeft) btnLeft.disabled = activeIndex <= 0;
    if (btnRight) btnRight.disabled = activeIndex >= pages.length - 1;

    if (thumbsEl) {
      thumbsEl.innerHTML = pages.map((pg, idx) => `
        <button class="scan-thumb ${idx === activeIndex ? 'active' : ''}" data-thumb-idx="${idx}" type="button">
          <img src="${pg.previewDataUrl}" alt="Page ${idx + 1}" />
          <span class="scan-thumb-num">${idx + 1}</span>
        </button>
      `).join('');

      const activeBtn = thumbsEl.querySelector('.scan-thumb.active');
      if (activeBtn && typeof activeBtn.scrollIntoView === 'function') {
        activeBtn.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });
      }
    }
  }

  function moveActivePage(delta) {
    if (pages.length < 2 || activeIndex < 0) return;
    const target = activeIndex + delta;
    if (target < 0 || target >= pages.length) return;
    const [item] = pages.splice(activeIndex, 1);
    pages.splice(target, 0, item);
    activeIndex = target;
    renderWorkspace();
    scheduleDraftSave();
  }

  async function deleteActivePage() {
    if (activeIndex < 0 || !pages[activeIndex]) return;
    const ok = await global.MicahApp.confirm({
      title: global.MicahI18n.t('common.delete'),
      message: `Remove page ${activeIndex + 1} from this scan?`
    });
    if (!ok) return;

    const [removed] = pages.splice(activeIndex, 1);
    if (removed && removed.path) {
      try {
        await global.MicahBridge.scan.deleteScanAsset(removed.path);
      } catch (_) {
        // Ignore cleanup failure for external gallery paths
      }
    }
    if (activeIndex >= pages.length) {
      activeIndex = pages.length - 1;
    }
    renderWorkspace();
    scheduleDraftSave();
  }

  // =========================================================================
  // ML Kit Camera Scan, Direct Offline Camera & Batch Multi-Photo Gallery Import
  // =========================================================================

  function appendCapturedPages(scannedPages, noticeMsg) {
    const startIdx = pages.length;
    for (const p of scannedPages) {
      pages.push({
        id: makePageId(),
        path: p.path,
        name: p.name || `Page_${pages.length + 1}.jpg`,
        previewDataUrl: p.previewDataUrl,
        width: p.width || 0,
        height: p.height || 0
      });
    }
    activeIndex = startIdx;
    renderWorkspace();
    scheduleDraftSave();
    global.MicahApp.toast(
      noticeMsg || `Added ${scannedPages.length} scanned page(s)`,
      'success',
      noticeMsg ? 3200 : 2000
    );
  }

  async function startMlKitScan() {
    try {
      const res = await global.MicahBridge.scan.startDocumentScan(50, true);
      if (!res || res.cancelled) return;

      const scannedPages = Array.isArray(res.pages) ? res.pages : [];
      if (scannedPages.length === 0) {
        global.MicahApp.toast('No pages were captured.', 'info');
        return;
      }

      const notice = res.fallbackCamera
        ? t('scan.fallbackNotice', 'Switched to Offline Camera — use Crop & Filter to enhance.')
        : '';
      appendCapturedPages(scannedPages, notice);
    } catch (err) {
      console.error('ML Kit Document Scanner error:', err);
      global.MicahApp.toast(err.message || 'Document scanner failed', 'error', 4000);
    }
  }

  async function startOfflineCameraDirect() {
    try {
      const res = await global.MicahBridge.scan.startOfflineCameraScan();
      if (!res || res.cancelled) return;
      const captured = Array.isArray(res.pages) ? res.pages : [];
      if (captured.length === 0) {
        global.MicahApp.toast('No photo captured.', 'info');
        return;
      }
      appendCapturedPages(
        captured,
        t('scan.fallbackNotice', 'Captured with Offline Camera — use Crop & Filter to enhance.')
      );
    } catch (err) {
      console.error('Offline camera error:', err);
      global.MicahApp.toast(err.message || 'Offline camera failed', 'error', 4000);
    }
  }

  async function importFromGallery() {
    const canMulti = Boolean(
      global.MicahBridge.file
      && typeof global.MicahBridge.file.pickMultipleImagesFromGallery === 'function'
      && global.MicahFileBridge
      && typeof global.MicahFileBridge.pickMultipleImagesFromGallery === 'function'
    );

    if (canMulti) {
      galleryImporting = false;
      try {
        const res = await global.MicahBridge.file.pickMultipleImagesFromGallery(2000, 50);
        if (!res || res.cancelled) return;
        const imported = Array.isArray(res.pages) ? res.pages : [];
        if (imported.length === 0) {
          global.MicahApp.toast('No valid photos were selected.', 'info');
          return;
        }
        const skippedNote = res.skipped > 0 ? ` (${res.skipped} skipped)` : '';
        appendCapturedPages(imported, `Imported ${imported.length} photo(s)${skippedNote}`);
      } catch (err) {
        console.error('Multi-gallery import error:', err);
        global.MicahApp.toast(err.message || 'Gallery import failed', 'error');
      } finally {
        if (galleryImporting) {
          global.MicahApp.hideLoading();
          galleryImporting = false;
        }
      }
      return;
    }

    // Fallback for single-photo picker
    try {
      const res = await global.MicahBridge.file.pickImageFromGallery(2000);
      if (!res || res.cancelled) return;

      global.MicahApp.showLoading('Importing image...');
      const saved = await global.MicahBridge.scan.saveEditedScanImage(res.dataUrl, '');
      pages.push({
        id: makePageId(),
        path: saved.path,
        name: saved.name || `Gallery_${pages.length + 1}.jpg`,
        previewDataUrl: saved.previewDataUrl,
        width: saved.width || res.width || 0,
        height: saved.height || res.height || 0
      });
      activeIndex = pages.length - 1;
      global.MicahApp.hideLoading();
      renderWorkspace();
      scheduleDraftSave();
      global.MicahApp.toast('Image imported to Scan Studio', 'success');
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Gallery import error:', err);
      global.MicahApp.toast(err.message || 'Gallery import failed', 'error');
    }
  }

  async function importExternalImageFile(fileMeta) {
    if (!fileMeta || !fileMeta.uri) return;
    try {
      global.MicahApp.showLoading('Loading image...', fileMeta.name || '');
      const loaded = await global.MicahBridge.scan.loadImageDataUrl(fileMeta.uri, 2000);
      const saved = await global.MicahBridge.scan.saveEditedScanImage(loaded.dataUrl, '');
      const titleEl = $('scan-doc-title');
      if (titleEl && fileMeta.name) {
        titleEl.value = sanitizeBaseName(fileMeta.name);
      }
      pages.push({
        id: makePageId(),
        path: saved.path,
        name: fileMeta.name || saved.name,
        previewDataUrl: saved.previewDataUrl,
        width: saved.width || loaded.width || 0,
        height: saved.height || loaded.height || 0
      });
      activeIndex = pages.length - 1;
      global.MicahApp.hideLoading();
      renderWorkspace();
      scheduleDraftSave();
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Failed to open image in Scan Studio:', err);
      global.MicahApp.toast(err.message || 'Unable to load image', 'error');
    }
  }
  // =========================================================================
  // Interactive Touch Crop, Rotate & Pixel-Level Filter Editor
  // =========================================================================

  function createWorkingCanvasFromImage(img) {
    const c = document.createElement('canvas');
    c.width = img.naturalWidth || img.width;
    c.height = img.naturalHeight || img.height;
    const ctx = c.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(img, 0, 0);
    return c;
  }

  async function openPageEditor() {
    if (activeIndex < 0 || !pages[activeIndex]) return;
    const page = pages[activeIndex];

    global.MicahApp.showLoading('Opening Editor...');
    try {
      let dataUrl = page.previewDataUrl;
      if (page.path && global.MicahBridge.scan.isAvailable()) {
        const loaded = await global.MicahBridge.scan.loadImageDataUrl(page.path, 1800);
        if (loaded && loaded.dataUrl) dataUrl = loaded.dataUrl;
      }

      origImageObj = await loadImageElement(dataUrl);
      workingCanvas = createWorkingCanvasFromImage(origImageObj);

      editorFilter = 'original';
      editorBrightness = 0;
      editorContrast = 0;
      editorSaturation = 0;
      cropActive = false;
      cropRect = { x: 0.08, y: 0.08, w: 0.84, h: 0.84 };

      syncEditorControlsUI();
      setActiveEditTab('filters');

      const overlay = $('scan-editor-overlay');
      if (overlay) overlay.classList.remove('hidden');
      editorOpen = true;

      renderEditorCanvas();
      global.MicahApp.hideLoading();
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Failed to open page editor:', err);
      global.MicahApp.toast(err.message || 'Unable to edit image', 'error');
    }
  }

  function closePageEditor() {
    editorOpen = false;
    cropActive = false;
    dragState = null;
    const overlay = $('scan-editor-overlay');
    if (overlay) overlay.classList.add('hidden');
    updateCropBoxUI();
  }

  function resetPageEditor() {
    if (!origImageObj) return;
    workingCanvas = createWorkingCanvasFromImage(origImageObj);
    editorFilter = 'original';
    editorBrightness = 0;
    editorContrast = 0;
    editorSaturation = 0;
    cropActive = false;
    cropRect = { x: 0.08, y: 0.08, w: 0.84, h: 0.84 };
    syncEditorControlsUI();
    renderEditorCanvas();
    updateCropBoxUI();
  }

  function syncEditorControlsUI() {
    const bRng = $('scan-rng-brightness');
    const cRng = $('scan-rng-contrast');
    const sRng = $('scan-rng-saturation');
    if (bRng) bRng.value = String(editorBrightness);
    if (cRng) cRng.value = String(editorContrast);
    if (sRng) sRng.value = String(editorSaturation);
    if ($('scan-val-brightness')) $('scan-val-brightness').textContent = String(editorBrightness);
    if ($('scan-val-contrast')) $('scan-val-contrast').textContent = String(editorContrast);
    if ($('scan-val-saturation')) $('scan-val-saturation').textContent = String(editorSaturation);

    if (rootEl) {
      rootEl.querySelectorAll('.scan-preset').forEach((btn) => {
        btn.classList.toggle('active', btn.getAttribute('data-filter') === editorFilter);
      });
    }
    updateCropBoxUI();
  }

  function setActiveEditTab(tabName) {
    if (!rootEl) return;
    rootEl.querySelectorAll('.scan-edit-tabs .pill').forEach((p) => {
      p.classList.toggle('active', p.getAttribute('data-edit-tab') === tabName);
    });
    ['filters', 'adjust', 'crop'].forEach((name) => {
      const panel = $(`scan-tab-${name}`);
      if (panel) panel.classList.toggle('hidden', name !== tabName);
    });
    if (tabName !== 'crop' && cropActive) {
      cropActive = false;
      updateCropBoxUI();
    }
  }

  function clampByte(v) {
    return v < 0 ? 0 : (v > 255 ? 255 : v);
  }

  function applyPixelFilters(canvas) {
    const needsProcessing =
      editorFilter !== 'original' ||
      editorBrightness !== 0 ||
      editorContrast !== 0 ||
      editorSaturation !== 0;

    if (!needsProcessing) return;

    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
    const d = imgData.data;

    const bOffset = editorBrightness * 2.2;
    const cVal = editorContrast * 2.1;
    const cFactor = (259 * (cVal + 255)) / (255 * (259 - cVal));
    const satFactor = 1 + (editorSaturation / 100);

    for (let i = 0; i < d.length; i += 4) {
      let r = d[i];
      let g = d[i + 1];
      let b = d[i + 2];

      if (editorFilter === 'magic') {
        const luma = 0.299 * r + 0.587 * g + 0.114 * b;
        const boost = luma > 165 ? 28 : (luma < 85 ? -18 : 6);
        r = (r - 128) * 1.32 + 128 + boost;
        g = (g - 128) * 1.32 + 128 + boost;
        b = (b - 128) * 1.32 + 128 + boost;
      } else if (editorFilter === 'bw') {
        const luma = 0.299 * r + 0.587 * g + 0.114 * b;
        const stretched = (luma - 142) * 3.8 + 142;
        const bw = stretched >= 135 ? 255 : (stretched <= 55 ? 12 : stretched);
        r = g = b = bw;
      } else if (editorFilter === 'grayscale') {
        const luma = (0.299 * r + 0.587 * g + 0.114 * b - 128) * 1.15 + 132;
        r = g = b = luma;
      } else if (editorFilter === 'lighten') {
        r = Math.pow(clampByte(r) / 255, 0.72) * 255 + 10;
        g = Math.pow(clampByte(g) / 255, 0.72) * 255 + 10;
        b = Math.pow(clampByte(b) / 255, 0.72) * 255 + 10;
      }

      if (editorBrightness !== 0 || editorContrast !== 0) {
        r = cFactor * (r + bOffset - 128) + 128;
        g = cFactor * (g + bOffset - 128) + 128;
        b = cFactor * (b + bOffset - 128) + 128;
      }

      if (editorSaturation !== 0 && editorFilter !== 'bw' && editorFilter !== 'grayscale') {
        const gray = 0.299 * r + 0.587 * g + 0.114 * b;
        r = gray + (r - gray) * satFactor;
        g = gray + (g - gray) * satFactor;
        b = gray + (b - gray) * satFactor;
      }

      d[i] = clampByte(r);
      d[i + 1] = clampByte(g);
      d[i + 2] = clampByte(b);
    }

    ctx.putImageData(imgData, 0, 0);
  }

  function renderEditorCanvas() {
    const canvas = $('scan-edit-canvas');
    if (!canvas || !workingCanvas) return;

    const maxPreview = 1100;
    const scale = Math.min(1, maxPreview / Math.max(workingCanvas.width, workingCanvas.height));
    canvas.width = Math.max(1, Math.round(workingCanvas.width * scale));
    canvas.height = Math.max(1, Math.round(workingCanvas.height * scale));

    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(workingCanvas, 0, 0, canvas.width, canvas.height);
    applyPixelFilters(canvas);

    if (cropActive) {
      updateCropBoxUI();
    }
  }
  function rotateWorkingCanvas(degrees) {
    if (!workingCanvas) return;
    const rad = (degrees * Math.PI) / 180;
    const swap = Math.abs(degrees) % 180 === 90;
    const next = document.createElement('canvas');
    next.width = swap ? workingCanvas.height : workingCanvas.width;
    next.height = swap ? workingCanvas.width : workingCanvas.height;

    const ctx = next.getContext('2d', { willReadFrequently: true });
    ctx.translate(next.width / 2, next.height / 2);
    ctx.rotate(rad);
    ctx.drawImage(workingCanvas, -workingCanvas.width / 2, -workingCanvas.height / 2);

    workingCanvas = next;
    cropRect = { x: 0.08, y: 0.08, w: 0.84, h: 0.84 };
    renderEditorCanvas();
  }

  function flipWorkingCanvasHorizontal() {
    if (!workingCanvas) return;
    const next = document.createElement('canvas');
    next.width = workingCanvas.width;
    next.height = workingCanvas.height;
    const ctx = next.getContext('2d', { willReadFrequently: true });
    ctx.translate(next.width, 0);
    ctx.scale(-1, 1);
    ctx.drawImage(workingCanvas, 0, 0);
    workingCanvas = next;
    renderEditorCanvas();
  }

  function updateCropBoxUI() {
    const box = $('scan-crop-box');
    const btnCommit = $('scan-btn-commit-crop');
    const btnToggle = $('scan-btn-toggle-crop');
    if (!box) return;

    if (!cropActive) {
      box.classList.add('hidden');
      if (btnCommit) btnCommit.classList.add('hidden');
      if (btnToggle) btnToggle.classList.remove('btn-lime');
      return;
    }

    box.classList.remove('hidden');
    if (btnCommit) btnCommit.classList.remove('hidden');
    if (btnToggle) btnToggle.classList.add('btn-lime');

    box.style.left = `${(cropRect.x * 100).toFixed(2)}%`;
    box.style.top = `${(cropRect.y * 100).toFixed(2)}%`;
    box.style.width = `${(cropRect.w * 100).toFixed(2)}%`;
    box.style.height = `${(cropRect.h * 100).toFixed(2)}%`;
  }

  function commitCropToWorkingCanvas() {
    if (!workingCanvas || !cropActive) return;
    const sx = Math.round(cropRect.x * workingCanvas.width);
    const sy = Math.round(cropRect.y * workingCanvas.height);
    const sw = Math.max(20, Math.round(cropRect.w * workingCanvas.width));
    const sh = Math.max(20, Math.round(cropRect.h * workingCanvas.height));

    const cropped = document.createElement('canvas');
    cropped.width = sw;
    cropped.height = sh;
    const ctx = cropped.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(workingCanvas, sx, sy, sw, sh, 0, 0, sw, sh);

    workingCanvas = cropped;
    cropActive = false;
    cropRect = { x: 0.08, y: 0.08, w: 0.84, h: 0.84 };
    renderEditorCanvas();
    updateCropBoxUI();
    global.MicahApp.toast('Crop applied', 'success', 1600);
  }

  async function applyAndSaveEditorChanges() {
    if (!workingCanvas || activeIndex < 0 || !pages[activeIndex]) return;

    if (cropActive) {
      commitCropToWorkingCanvas();
    }

    global.MicahApp.showLoading('Saving enhanced page...');
    try {
      const finalCanvas = document.createElement('canvas');
      finalCanvas.width = workingCanvas.width;
      finalCanvas.height = workingCanvas.height;
      const ctx = finalCanvas.getContext('2d', { willReadFrequently: true });
      ctx.drawImage(workingCanvas, 0, 0);
      applyPixelFilters(finalCanvas);

      const highResDataUrl = finalCanvas.toDataURL('image/jpeg', 0.92);
      const current = pages[activeIndex];
      const saved = await global.MicahBridge.scan.saveEditedScanImage(highResDataUrl, current.path || '');

      pages[activeIndex] = {
        ...current,
        path: saved.path,
        name: saved.name || current.name,
        previewDataUrl: saved.previewDataUrl,
        width: saved.width || finalCanvas.width,
        height: saved.height || finalCanvas.height
      };

      global.MicahApp.hideLoading();
      closePageEditor();
      renderWorkspace();
      scheduleDraftSave();
      global.MicahApp.toast(global.MicahI18n.t('common.saved'), 'success');
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Failed to save edited scan:', err);
      global.MicahApp.toast(err.message || 'Save failed', 'error');
    }
  }

  function wireCropPointerEvents() {
    const box = $('scan-crop-box');
    const canvas = $('scan-edit-canvas');
    if (!box || !canvas) return;

    box.addEventListener('pointerdown', (e) => {
      if (!cropActive) return;
      e.preventDefault();
      const handleEl = e.target.closest('.crop-handle');
      const mode = handleEl ? handleEl.getAttribute('data-handle') : 'move';
      const rect = canvas.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return;

      dragState = {
        mode,
        startX: e.clientX,
        startY: e.clientY,
        canvasW: rect.width,
        canvasH: rect.height,
        orig: { ...cropRect }
      };
      try {
        box.setPointerCapture(e.pointerId);
      } catch (_) {
        // Ignore capture issues on older WebViews
      }
    });

    box.addEventListener('pointermove', (e) => {
      if (!dragState) return;
      e.preventDefault();
      const dx = (e.clientX - dragState.startX) / dragState.canvasW;
      const dy = (e.clientY - dragState.startY) / dragState.canvasH;
      const minSize = 0.14;
      const o = dragState.orig;

      let { x, y, w, h } = o;

      if (dragState.mode === 'move') {
        x = Math.max(0, Math.min(1 - w, o.x + dx));
        y = Math.max(0, Math.min(1 - h, o.y + dy));
      } else {
        let left = o.x;
        let top = o.y;
        let right = o.x + o.w;
        let bottom = o.y + o.h;

        if (dragState.mode.includes('w')) left = Math.max(0, Math.min(right - minSize, o.x + dx));
        if (dragState.mode.includes('e')) right = Math.min(1, Math.max(left + minSize, o.x + o.w + dx));
        if (dragState.mode.includes('n')) top = Math.max(0, Math.min(bottom - minSize, o.y + dy));
        if (dragState.mode.includes('s')) bottom = Math.min(1, Math.max(top + minSize, o.y + o.h + dy));
        x = left;
        y = top;
        w = right - left;
        h = bottom - top;
      }

      cropRect = { x, y, w, h };
      updateCropBoxUI();
    });

    const endDrag = () => { dragState = null; };
    box.addEventListener('pointerup', endDrag);
    box.addEventListener('pointercancel', endDrag);
  }
  // =========================================================================
  // On-Device Bilingual Offline OCR (Ethiopic / Amharic + English)
  // =========================================================================

  async function executeOcrForSource(source) {
    setOcrLanguage(currentOcrLang);
    if (global.MicahBridge.scan && typeof global.MicahBridge.scan.recognizeTextFromImageWithLang === 'function') {
      return await global.MicahBridge.scan.recognizeTextFromImageWithLang(source, currentOcrLang);
    }
    return await global.MicahBridge.scan.recognizeTextFromImage(source);
  }

  function openOcrModal(text, meta) {
    const modal = $('scan-ocr-modal');
    const ta = $('scan-ocr-textarea');
    if (!modal || !ta) return;

    lastOcrMeta = meta || null;
    ta.value = text || '';
    syncOcrLangPillsUI();
    updateOcrWordStats();
    modal.classList.remove('hidden');
  }

  function closeOcrModal() {
    const modal = $('scan-ocr-modal');
    if (modal) modal.classList.add('hidden');
  }

  function updateOcrWordStats() {
    const ta = $('scan-ocr-textarea');
    const stats = $('scan-ocr-stats');
    if (!ta || !stats) return;
    const trimmed = ta.value.trim();
    const words = trimmed ? trimmed.split(/\s+/).length : 0;
    let suffix = '';
    if (lastOcrMeta) {
      const l = langLabel(lastOcrMeta.language || currentOcrLang);
      suffix = lastOcrMeta.engine ? ` • ${l} (${lastOcrMeta.engine})` : ` • ${l}`;
    }
    stats.textContent = `${words} words • ${ta.value.length} chars${suffix}`;
  }

  async function runOcrOnCurrentPage() {
    if (activeIndex < 0 || !pages[activeIndex]) return;
    lastOcrScope = 'page';
    const page = pages[activeIndex];
    global.MicahApp.showLoading(`Running Offline OCR (${langLabel(currentOcrLang)})...`, `Page ${activeIndex + 1}`);
    await yieldFrame();
    try {
      const res = await executeOcrForSource(page.path || page.previewDataUrl);
      global.MicahApp.hideLoading();
      const text = (res && res.text ? res.text : '').trim();
      if (!text) {
        global.MicahApp.toast('No text detected on this page.', 'info');
      }
      openOcrModal(text, res);
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('OCR failed:', err);
      global.MicahApp.toast(err.message || 'Offline OCR failed', 'error');
    }
  }

  async function runOcrOnAllPages() {
    if (pages.length === 0) return;
    lastOcrScope = 'all';
    global.MicahApp.showLoading(`Multi-Page OCR (${langLabel(currentOcrLang)})...`, `Page 1 / ${pages.length}`, 0);
    await yieldFrame();
    try {
      const chunks = [];
      let lastMeta = null;
      for (let i = 0; i < pages.length; i++) {
        const pct = Math.round((i / pages.length) * 100);
        global.MicahApp.updateLoading(`Processing page ${i + 1} / ${pages.length} (${langLabel(currentOcrLang)})`, pct);
        await yieldFrame();
        const res = await executeOcrForSource(pages[i].path || pages[i].previewDataUrl);
        lastMeta = res;
        const txt = (res && res.text ? res.text : '').trim();
        if (txt) {
          chunks.push(pages.length > 1 ? `--- Page ${i + 1} ---\n${txt}` : txt);
        }
      }
      global.MicahApp.updateLoading('Complete', 100);
      global.MicahApp.hideLoading();
      openOcrModal(chunks.join('\n\n'), lastMeta);
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Multi-page OCR failed:', err);
      global.MicahApp.toast(err.message || 'Multi-page OCR failed', 'error');
    }
  }

  async function copyOcrText() {
    const ta = $('scan-ocr-textarea');
    if (!ta || !ta.value.trim()) return;
    try {
      if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
        await navigator.clipboard.writeText(ta.value);
      } else {
        ta.select();
        document.execCommand('copy');
      }
      global.MicahApp.toast('Text copied to clipboard', 'success');
    } catch (_) {
      ta.select();
      document.execCommand('copy');
      global.MicahApp.toast('Text copied', 'success');
    }
  }

  async function saveOcrAsTxt() {
    const ta = $('scan-ocr-textarea');
    if (!ta) return;
    const text = ta.value || '';
    const baseName = sanitizeBaseName($('scan-doc-title') ? $('scan-doc-title').value : 'MICAH_Scan');
    try {
      const picked = await global.MicahBridge.file.createDocumentPicker(`${baseName}_OCR.txt`, 'text/plain');
      if (!picked || picked.cancelled) return;

      global.MicahApp.showLoading('Saving .TXT file...');
      await global.MicahBridge.file.writeFileBytes(text, {
        targetUri: picked.uri,
        fileName: picked.name || `${baseName}_OCR.txt`,
        mimeType: 'text/plain',
        addToRecent: true
      });
      global.MicahApp.hideLoading();
      global.MicahApp.toast(global.MicahI18n.t('common.saved'), 'success');
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Save OCR TXT failed:', err);
      global.MicahApp.toast(err.message || 'Unable to save text file', 'error');
    }
  }

  async function sendOcrToWordStudio() {
    const ta = $('scan-ocr-textarea');
    const text = ta ? ta.value.trim() : '';
    if (!text) {
      global.MicahApp.toast('No text to send to Word Studio.', 'info');
      return;
    }
    const baseName = sanitizeBaseName($('scan-doc-title') ? $('scan-doc-title').value : 'MICAH_Scan');
    closeOcrModal();
    await persistDraftNow();
    await global.MicahApp.openModule('word', {
      importPlainText: {
        title: `${baseName}_OCR.docx`,
        text
      }
    });
  }

  // =========================================================================
  // Export & Share (Multi-Page PDF & High-Res JPG / PNG)
  // =========================================================================

  function openExportModal() {
    if (pages.length === 0) {
      global.MicahApp.toast('Scan or import at least one page first.', 'info');
      return;
    }
    const modal = $('scan-export-modal');
    if (modal) modal.classList.remove('hidden');
  }

  function closeExportModal() {
    const modal = $('scan-export-modal');
    if (modal) modal.classList.add('hidden');
  }

  function getSelectedPdfSizeMode() {
    const sel = $('scan-pdf-size');
    return sel ? sel.value : 'A4';
  }

  function getPageSourcesForPdf() {
    return pages.map((p) => p.path || p.previewDataUrl);
  }

  async function exportMultiPagePdf(action) {
    if (pages.length === 0) return;
    const baseName = sanitizeBaseName($('scan-doc-title') ? $('scan-doc-title').value : 'MICAH_Scan');
    const pdfName = `${baseName}.pdf`;
    const sizeMode = getSelectedPdfSizeMode();

    try {
      let targetUri = '';
      if (action === 'save') {
        const picked = await global.MicahBridge.file.createDocumentPicker(pdfName, 'application/pdf');
        if (!picked || picked.cancelled) return;
        targetUri = picked.uri;
      }

      closeExportModal();
      global.MicahApp.showLoading('Generating Multi-Page PDF...', `${pages.length} page(s)`);
      const res = await global.MicahBridge.pdf.createPdfFromImages(
        getPageSourcesForPdf(),
        targetUri,
        pdfName,
        sizeMode
      );
      global.MicahApp.hideLoading();

      global.MicahBridge.file.addRecentFile(res.uri, res.name, 'application/pdf', res.size || 0, 'pdf');

      if (action === 'save') {
        global.MicahApp.toast(`Saved ${res.name} (${res.pageCount} pages)`, 'success');
      } else if (action === 'share') {
        await global.MicahBridge.file.shareFile(res.uri, res.name, 'application/pdf');
      } else if (action === 'print') {
        await global.MicahBridge.pdf.printPdfFile(res.uri, res.name);
      } else if (action === 'open') {
        await persistDraftNow();
        await global.MicahApp.openModule('pdf', {
          openFile: {
            uri: res.uri,
            name: res.name,
            size: res.size || 0,
            mimeType: 'application/pdf',
            extension: 'pdf'
          }
        });
      }
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Scan PDF export error:', err);
      global.MicahApp.toast(err.message || 'PDF export failed', 'error', 4000);
    }
  }
  async function buildCurrentPageImageBytes(format) {
    const page = pages[activeIndex];
    let src = page.previewDataUrl;
    if (page.path && global.MicahBridge.scan.isAvailable()) {
      const loaded = await global.MicahBridge.scan.loadImageDataUrl(page.path, 2200);
      if (loaded && loaded.dataUrl) src = loaded.dataUrl;
    }

    const img = await loadImageElement(src);
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth || img.width;
    canvas.height = img.naturalHeight || img.height;
    const ctx = canvas.getContext('2d');
    ctx.drawImage(img, 0, 0);

    const isPng = format === 'png';
    const mime = isPng ? 'image/png' : 'image/jpeg';
    const dataUrl = isPng ? canvas.toDataURL('image/png') : canvas.toDataURL('image/jpeg', 0.94);
    const bytes = global.MicahBridge.utils.base64ToUint8Array(dataUrl);
    return { bytes, mime, ext: isPng ? 'png' : 'jpg' };
  }

  async function exportCurrentPageImage(action) {
    if (activeIndex < 0 || !pages[activeIndex]) return;
    const fmt = $('scan-img-format') ? $('scan-img-format').value : 'jpeg';
    const baseName = sanitizeBaseName($('scan-doc-title') ? $('scan-doc-title').value : 'MICAH_Scan');

    try {
      global.MicahApp.showLoading('Preparing High-Res Image...');
      const { bytes, mime, ext } = await buildCurrentPageImageBytes(fmt);
      const fileName = `${baseName}_Page${activeIndex + 1}.${ext}`;
      global.MicahApp.hideLoading();

      if (action === 'save') {
        const picked = await global.MicahBridge.file.createDocumentPicker(fileName, mime);
        if (!picked || picked.cancelled) return;
        closeExportModal();
        global.MicahApp.showLoading('Saving Image...');
        await global.MicahBridge.file.writeFileBytes(bytes, {
          targetUri: picked.uri,
          fileName: picked.name || fileName,
          mimeType: mime,
          addToRecent: true
        });
        global.MicahApp.hideLoading();
        global.MicahApp.toast(global.MicahI18n.t('common.saved'), 'success');
      } else {
        closeExportModal();
        global.MicahApp.showLoading('Opening Share Sheet...');
        await global.MicahBridge.file.shareBytes(bytes, { fileName, mimeType: mime });
        global.MicahApp.hideLoading();
      }
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Image export failed:', err);
      global.MicahApp.toast(err.message || 'Image export failed', 'error');
    }
  }

  // =========================================================================
  // Draft Recovery & Module Lifecycle (mount / unmount / onBack)
  // =========================================================================

  async function restoreDraft(id) {
    try {
      global.MicahApp.showLoading('Restoring scan draft...');
      const res = await global.MicahBridge.file.loadDraft('scan', id);
      if (!res || !res.exists || !res.content) {
        global.MicahApp.hideLoading();
        return;
      }
      const parsed = JSON.parse(res.content);
      if (parsed.title && $('scan-doc-title')) {
        $('scan-doc-title').value = parsed.title;
      }
      const restored = [];
      for (const item of parsed.pages || []) {
        if (!item.path) continue;
        try {
          const img = await global.MicahBridge.scan.loadImageDataUrl(item.path, 900);
          restored.push({
            id: item.id || makePageId(),
            path: item.path,
            name: item.name || 'Page.jpg',
            previewDataUrl: img.dataUrl,
            width: item.width || img.width,
            height: item.height || img.height
          });
        } catch (_) {
          // Skip missing/deleted temp files
        }
      }
      pages = restored;
      activeIndex = restored.length > 0 ? Math.min(parsed.activeIndex || 0, restored.length - 1) : -1;
      global.MicahApp.hideLoading();
      renderWorkspace();
    } catch (err) {
      global.MicahApp.hideLoading();
      console.warn('Could not restore scan draft:', err);
    }
  }

  function wireUIEvents() {
    $('scan-btn-back').addEventListener('click', () => global.MicahApp.closeActiveModule(false));
    $('scan-doc-title').addEventListener('change', scheduleDraftSave);

    $('scan-btn-camera').addEventListener('click', startMlKitScan);
    $('scan-empty-btn-camera').addEventListener('click', startMlKitScan);
    $('scan-btn-gallery').addEventListener('click', importFromGallery);
    $('scan-empty-btn-gallery').addEventListener('click', importFromGallery);
    $('scan-btn-export-open').addEventListener('click', openExportModal);

    const offlineCamBtn = $('scan-empty-btn-offline-cam');
    if (offlineCamBtn) offlineCamBtn.addEventListener('click', startOfflineCameraDirect);

    rootEl.addEventListener('click', (e) => {
      const langPill = e.target.closest('[data-ocr-lang]');
      if (!langPill) return;
      const nextLang = langPill.getAttribute('data-ocr-lang');
      setOcrLanguage(nextLang);
      global.MicahApp.toast(`OCR: ${langLabel(nextLang)}`, 'info', 1200);
    });

    const rerunBtn = $('scan-ocr-rerun-btn');
    if (rerunBtn) {
      rerunBtn.addEventListener('click', () => {
        if (lastOcrScope === 'all') runOcrOnAllPages();
        else runOcrOnCurrentPage();
      });
    }

    $('scan-btn-move-left').addEventListener('click', () => moveActivePage(-1));
    $('scan-btn-move-right').addEventListener('click', () => moveActivePage(1));
    $('scan-btn-edit-page').addEventListener('click', openPageEditor);
    $('scan-btn-ocr-page').addEventListener('click', runOcrOnCurrentPage);
    $('scan-btn-ocr-all').addEventListener('click', runOcrOnAllPages);
    $('scan-btn-delete-page').addEventListener('click', deleteActivePage);

    $('scan-thumbs-list').addEventListener('click', (e) => {
      const btn = e.target.closest('.scan-thumb[data-thumb-idx]');
      if (!btn) return;
      activeIndex = Number(btn.getAttribute('data-thumb-idx'));
      renderWorkspace();
    });

    // Editor overlay controls
    $('scan-edit-cancel').addEventListener('click', closePageEditor);
    $('scan-edit-reset').addEventListener('click', resetPageEditor);
    $('scan-edit-apply').addEventListener('click', applyAndSaveEditorChanges);

    rootEl.querySelector('.scan-edit-tabs').addEventListener('click', (e) => {
      const pill = e.target.closest('.pill[data-edit-tab]');
      if (!pill) return;
      setActiveEditTab(pill.getAttribute('data-edit-tab'));
    });

    $('scan-tab-filters').addEventListener('click', (e) => {
      const btn = e.target.closest('.scan-preset[data-filter]');
      if (!btn) return;
      editorFilter = btn.getAttribute('data-filter') || 'original';
      syncEditorControlsUI();
      renderEditorCanvas();
    });

    const onSliderChange = () => {
      editorBrightness = Number($('scan-rng-brightness').value);
      editorContrast = Number($('scan-rng-contrast').value);
      editorSaturation = Number($('scan-rng-saturation').value);
      $('scan-val-brightness').textContent = String(editorBrightness);
      $('scan-val-contrast').textContent = String(editorContrast);
      $('scan-val-saturation').textContent = String(editorSaturation);
      renderEditorCanvas();
    };
    $('scan-rng-brightness').addEventListener('input', onSliderChange);
    $('scan-rng-contrast').addEventListener('input', onSliderChange);
    $('scan-rng-saturation').addEventListener('input', onSliderChange);

    $('scan-btn-rot-left').addEventListener('click', () => rotateWorkingCanvas(-90));
    $('scan-btn-rot-right').addEventListener('click', () => rotateWorkingCanvas(90));
    $('scan-btn-flip-h').addEventListener('click', flipWorkingCanvasHorizontal);
    $('scan-btn-toggle-crop').addEventListener('click', () => {
      cropActive = !cropActive;
      updateCropBoxUI();
    });
    $('scan-btn-commit-crop').addEventListener('click', commitCropToWorkingCanvas);

    wireCropPointerEvents();

    // OCR modal controls
    $('scan-ocr-close').addEventListener('click', closeOcrModal);
    $('scan-ocr-textarea').addEventListener('input', updateOcrWordStats);
    $('scan-ocr-copy').addEventListener('click', copyOcrText);
    $('scan-ocr-save-txt').addEventListener('click', saveOcrAsTxt);
    $('scan-ocr-to-word').addEventListener('click', sendOcrToWordStudio);
    $('scan-ocr-modal').addEventListener('click', (e) => {
      if (e.target === $('scan-ocr-modal')) closeOcrModal();
    });

    // Export modal controls
    $('scan-export-close').addEventListener('click', closeExportModal);
    $('scan-export-modal').addEventListener('click', (e) => {
      if (e.target === $('scan-export-modal')) closeExportModal();
    });
    $('scan-exp-pdf-save').addEventListener('click', () => exportMultiPagePdf('save'));
    $('scan-exp-pdf-share').addEventListener('click', () => exportMultiPagePdf('share'));
    $('scan-exp-pdf-print').addEventListener('click', () => exportMultiPagePdf('print'));
    $('scan-exp-pdf-open').addEventListener('click', () => exportMultiPagePdf('open'));
    $('scan-exp-img-save').addEventListener('click', () => exportCurrentPageImage('save'));
    $('scan-exp-img-share').addEventListener('click', () => exportCurrentPageImage('share'));
  }

  global.MicahApp.registerModule('scan', {
    async mount(containerEl, options = {}) {
      rootEl = containerEl;
      pages = [];
      activeIndex = -1;
      isDirty = false;
      draftId = options.resumeDraftId || 'scan_active';
      editorOpen = false;
      origImageObj = null;
      workingCanvas = null;
      lastOcrMeta = null;
      galleryImporting = false;

      syncOcrLanguageFromNative();
      injectOcrAndCameraControls();

      if (global.MicahI18n) {
        global.MicahI18n.applyToDOM(rootEl);
      }

      wireUIEvents();

      galleryProgressUnsub = global.MicahBridge.on('galleryImportProgress', (prog) => {
        if (!prog) return;
        const msg = `Importing photo ${prog.current} / ${prog.total}...`;
        if (!galleryImporting) {
          galleryImporting = true;
          global.MicahApp.showLoading('Importing Photos...', msg, Number(prog.percent || 0));
        } else {
          global.MicahApp.updateLoading(msg, Number(prog.percent || 0));
        }
      });

      renderWorkspace();

      if (options.resumeDraftId) {
        await restoreDraft(options.resumeDraftId);
      } else if (options.openFile) {
        await importExternalImageFile(options.openFile);
      } else if (options.autoScan) {
        await startMlKitScan();
      }
    },

    async unmount() {
      if (galleryProgressUnsub) {
        galleryProgressUnsub();
        galleryProgressUnsub = null;
      }
      galleryImporting = false;
      if (draftSaveTimer) {
        clearTimeout(draftSaveTimer);
        draftSaveTimer = null;
      }
      await persistDraftNow();
      origImageObj = null;
      workingCanvas = null;
      rootEl = null;
    },

    onAppPause() {
      persistDraftNow();
    },

    hasUnsavedChanges() {
      return isDirty && pages.length > 0;
    },

    onBack() {
      if (editorOpen) {
        closePageEditor();
        return true;
      }
      const ocrModal = $('scan-ocr-modal');
      if (ocrModal && !ocrModal.classList.contains('hidden')) {
        closeOcrModal();
        return true;
      }
      const expModal = $('scan-export-modal');
      if (expModal && !expModal.classList.contains('hidden')) {
        closeExportModal();
        return true;
      }
      return false;
    }
  });
})(window);

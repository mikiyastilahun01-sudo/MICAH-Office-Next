/**
 * MICAH Office Next — Unified Async Native Bridge
 * Connects JS office studios to FileBridge, PdfNativeBridge, and ScannerManager
 * with chunked 100MB+ binary streaming, multi-photo gallery batch import,
 * offline camera fallback, bilingual OCR, and event dispatching.
 */
(function (global) {
  'use strict';

  const pendingRequests = new Map();
  const eventListeners = new Map();
  let reqSeq = 1;

  const READ_DIRECT_LIMIT = 12 * 1024 * 1024;   // 12 MB direct read; larger uses chunked streaming
  const READ_CHUNK_BYTES = 1024 * 1024;          // 1 MB read chunk
  const WRITE_SMALL_LIMIT = 512 * 1024;          // 512 KB direct write; larger uses write sessions
  const WRITE_CHUNK_BYTES = 512 * 1024;          // 512 KB write chunk

  function nextRequestId(prefix) {
    return `${prefix || 'req'}_${Date.now()}_${reqSeq++}`;
  }

  function hasFileBridge() {
    return Boolean(global.MicahFileBridge);
  }

  function hasPdfBridge() {
    return Boolean(global.MicahPdfBridge);
  }

  function hasScanBridge() {
    return Boolean(global.MicahScanBridge);
  }

  // Native -> JS callback receiver invoked by Java evaluateJavascript
  global.__micahNativeCallback = function (requestId, payload) {
    const entry = pendingRequests.get(requestId);
    if (!entry) return;
    pendingRequests.delete(requestId);
    if (entry.timer) clearTimeout(entry.timer);

    if (payload && payload.success) {
      entry.resolve(payload.data);
    } else {
      const msg = (payload && payload.error) ? payload.error : 'Native operation failed';
      entry.reject(new Error(msg));
    }
  };

  // Native -> JS event receiver invoked by Java evaluateJavascript
  global.__micahNativeEvent = function (eventName, data) {
    if (eventName === 'nativeLog') {
      if (global.MicahDiag && typeof global.MicahDiag.ingestNativeLog === 'function') {
        global.MicahDiag.ingestNativeLog(data);
      }
      return;
    }
    const set = eventListeners.get(eventName);
    if (!set) return;
    set.forEach((fn) => {
      try {
        fn(data);
      } catch (err) {
        console.error(`Bridge event listener error (${eventName}):`, err);
      }
    });
  };

  function invokeNative(bridgeObj, bridgeName, methodName, args, timeoutMs) {
    return new Promise((resolve, reject) => {
      if (!bridgeObj || typeof bridgeObj[methodName] !== 'function') {
        reject(new Error(`${bridgeName}.${methodName} is unavailable (not running inside Android APK).`));
        return;
      }

      const reqId = nextRequestId(methodName);
      let timer = null;
      if (timeoutMs && timeoutMs > 0) {
        timer = setTimeout(() => {
          if (pendingRequests.has(reqId)) {
            pendingRequests.delete(reqId);
            reject(new Error(`Native call timed out: ${bridgeName}.${methodName}`));
          }
        }, timeoutMs);
      }

      pendingRequests.set(reqId, { resolve, reject, timer });

      try {
        bridgeObj[methodName](reqId, ...(args || []));
      } catch (err) {
        pendingRequests.delete(reqId);
        if (timer) clearTimeout(timer);
        reject(err);
      }
    });
  }

  // =========================================================================
  // Memory-Safe Binary <-> Base64 Utilities (No Call-Stack Overflow)
  // =========================================================================

  function uint8ArrayToBase64(bytes) {
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    const sliceSize = 0x8000; // 32 KB chunks avoid RangeError in String.fromCharCode
    const parts = [];
    for (let i = 0; i < u8.length; i += sliceSize) {
      const sub = u8.subarray(i, Math.min(i + sliceSize, u8.length));
      parts.push(String.fromCharCode.apply(null, sub));
    }
    return btoa(parts.join(''));
  }

  function base64ToUint8Array(base64) {
    if (!base64) return new Uint8Array(0);
    const clean = base64.includes(',') ? base64.slice(base64.indexOf(',') + 1) : base64;
    const bin = atob(clean);
    const len = bin.length;
    const out = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      out[i] = bin.charCodeAt(i);
    }
    return out;
  }

  async function toUint8Array(input) {
    if (input instanceof Uint8Array) return input;
    if (input instanceof ArrayBuffer) return new Uint8Array(input);
    if (typeof Blob !== 'undefined' && input instanceof Blob) {
      const ab = await input.arrayBuffer();
      return new Uint8Array(ab);
    }
    if (typeof input === 'string') {
      return new TextEncoder().encode(input);
    }
    throw new Error('Unsupported binary data type');
  }

  function concatChunks(chunks, totalBytes) {
    const out = new Uint8Array(totalBytes);
    let offset = 0;
    for (const chunk of chunks) {
      out.set(chunk, offset);
      offset += chunk.length;
    }
    return out;
  }

  // =========================================================================
  // Event Subscription
  // =========================================================================

  function on(eventName, handler) {
    if (!eventListeners.has(eventName)) {
      eventListeners.set(eventName, new Set());
    }
    eventListeners.get(eventName).add(handler);
    return () => off(eventName, handler);
  }

  function off(eventName, handler) {
    const set = eventListeners.get(eventName);
    if (set) set.delete(handler);
  }
  // =========================================================================
  // High-Level File Operations (SAF, Chunked Read/Write, Drafts, Recent, Share)
  // =========================================================================

  const FileAPI = {
    isAvailable: hasFileBridge,

    notifyWebShellReady() {
      if (hasFileBridge() && typeof global.MicahFileBridge.notifyWebShellReady === 'function') {
        global.MicahFileBridge.notifyWebShellReady();
      }
    },

    consumePendingExternalFile() {
      if (!hasFileBridge()) return Promise.resolve(null);
      return invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'consumePendingExternalFile', [], 10000);
    },

    openFilePicker(mimeTypes) {
      const json = Array.isArray(mimeTypes) && mimeTypes.length > 0 ? JSON.stringify(mimeTypes) : '';
      return invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'openFilePicker', [json], 0);
    },

    createDocumentPicker(suggestedName, mimeType) {
      return invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'createDocumentPicker',
        [suggestedName || 'Untitled', mimeType || 'application/octet-stream'],
        0
      );
    },

    pickImageFromGallery(maxDimension = 1600) {
      return invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'pickImageFromGallery',
        [maxDimension],
        0
      );
    },

    pickMultipleImagesFromGallery(maxDimension = 2000, maxCount = 50) {
      return invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'pickMultipleImagesFromGallery',
        [maxDimension, maxCount],
        0
      );
    },

    getFileInfo(uriOrPath) {
      return invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'getFileInfo', [uriOrPath], 30000);
    },

    readFileAsBase64(uriOrPath) {
      return invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'readFileAsBase64', [uriOrPath], 60000);
    },

    readFileChunk(uriOrPath, offset, length) {
      return invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'readFileChunk',
        [uriOrPath, offset, length],
        60000
      );
    },

    /**
     * Reads any file (small or 100MB+) into a Uint8Array with progress callback.
     */
    async readFileBytes(uriOrPath, onProgress) {
      const meta = await FileAPI.getFileInfo(uriOrPath);
      const totalSize = Number(meta.size || 0);

      if (totalSize > 0 && totalSize <= READ_DIRECT_LIMIT) {
        if (onProgress) onProgress(30, totalSize, totalSize);
        const res = await FileAPI.readFileAsBase64(uriOrPath);
        const bytes = base64ToUint8Array(res.base64);
        if (onProgress) onProgress(100, bytes.length, bytes.length);
        return { meta: res, bytes };
      }

      const chunks = [];
      let offset = 0;
      let totalRead = 0;
      let eof = false;

      while (!eof) {
        const res = await FileAPI.readFileChunk(uriOrPath, offset, READ_CHUNK_BYTES);
        const chunkBytes = base64ToUint8Array(res.base64);
        if (chunkBytes.length > 0) {
          chunks.push(chunkBytes);
          totalRead += chunkBytes.length;
          offset += chunkBytes.length;
        }
        eof = Boolean(res.eof) || chunkBytes.length === 0;
        const expected = Number(res.totalSize || totalSize || totalRead || 1);
        if (onProgress) {
          const pct = Math.min(99, Math.round((totalRead / expected) * 100));
          onProgress(pct, totalRead, expected);
        }
      }

      const merged = concatChunks(chunks, totalRead);
      if (onProgress) onProgress(100, totalRead, totalRead);
      return { meta, bytes: merged };
    },

    /**
     * Writes any binary payload (Uint8Array, ArrayBuffer, Blob, or UTF-8 string)
     * using direct write for small files or chunked write sessions for large files.
     */
    async writeFileBytes(data, options = {}) {
      const bytes = await toUint8Array(data);
      const targetUri = options.targetUri || '';
      const fileName = options.fileName || 'Untitled.bin';
      const mimeType = options.mimeType || 'application/octet-stream';
      const addToRecent = options.addToRecent !== false;
      const onProgress = options.onProgress;

      if (bytes.length <= WRITE_SMALL_LIMIT) {
        if (onProgress) onProgress(50);
        const b64 = uint8ArrayToBase64(bytes);
        const res = await invokeNative(
          global.MicahFileBridge,
          'MicahFileBridge',
          'writeSmallFileBase64',
          [targetUri, fileName, mimeType, b64, addToRecent],
          60000
        );
        if (onProgress) onProgress(100);
        return res;
      }

      const start = await invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'beginWriteSession',
        [targetUri, fileName, mimeType],
        30000
      );
      const sessionId = start.sessionId;

      try {
        const total = bytes.length;
        for (let offset = 0; offset < total; offset += WRITE_CHUNK_BYTES) {
          const slice = bytes.subarray(offset, Math.min(offset + WRITE_CHUNK_BYTES, total));
          const b64Chunk = uint8ArrayToBase64(slice);
          await invokeNative(
            global.MicahFileBridge,
            'MicahFileBridge',
            'appendWriteChunk',
            [sessionId, b64Chunk],
            60000
          );
          if (onProgress) {
            onProgress(Math.min(95, Math.round(((offset + slice.length) / total) * 100)));
          }
        }

        const saved = await invokeNative(
          global.MicahFileBridge,
          'MicahFileBridge',
          'commitWriteSession',
          [sessionId, addToRecent],
          120000
        );
        if (onProgress) onProgress(100);
        return saved;
      } catch (err) {
        try {
          await invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'abortWriteSession', [sessionId], 10000);
        } catch (_) {
          // Ignore cleanup failure
        }
        throw err;
      }
    },
    /**
     * Stages generated binary data and launches Android's native Share sheet.
     */
    async shareBytes(data, options = {}) {
      const bytes = await toUint8Array(data);
      const fileName = options.fileName || 'MICAH_Export.bin';
      const mimeType = options.mimeType || 'application/octet-stream';
      const onProgress = options.onProgress;

      const start = await invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'beginWriteSession',
        ['', fileName, mimeType],
        30000
      );
      const sessionId = start.sessionId;

      try {
        const total = bytes.length;
        for (let offset = 0; offset < total; offset += WRITE_CHUNK_BYTES) {
          const slice = bytes.subarray(offset, Math.min(offset + WRITE_CHUNK_BYTES, total));
          await invokeNative(
            global.MicahFileBridge,
            'MicahFileBridge',
            'appendWriteChunk',
            [sessionId, uint8ArrayToBase64(slice)],
            60000
          );
          if (onProgress) {
            onProgress(Math.min(95, Math.round(((offset + slice.length) / total) * 100)));
          }
        }
        const res = await invokeNative(
          global.MicahFileBridge,
          'MicahFileBridge',
          'shareWriteSession',
          [sessionId, fileName, mimeType],
          60000
        );
        if (onProgress) onProgress(100);
        return res;
      } catch (err) {
        try {
          await invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'abortWriteSession', [sessionId], 10000);
        } catch (_) {
          // Ignore cleanup failure
        }
        throw err;
      }
    },

    shareFile(uriOrPath, fileName, mimeType) {
      return invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'shareFile',
        [uriOrPath, fileName || '', mimeType || ''],
        60000
      );
    },

    saveDraft(moduleName, draftId, objOrString) {
      if (!hasFileBridge()) {
        try {
          localStorage.setItem(`micah_draft_${moduleName}_${draftId}`,
            typeof objOrString === 'string' ? objOrString : JSON.stringify(objOrString));
        } catch (_) { /* ignore */ }
        return Promise.resolve({ module: moduleName, draftId, savedAt: Date.now() });
      }
      const json = typeof objOrString === 'string' ? objOrString : JSON.stringify(objOrString);
      return invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'saveDraft',
        [moduleName, draftId, json],
        30000
      );
    },

    loadDraft(moduleName, draftId) {
      if (!hasFileBridge()) {
        const raw = localStorage.getItem(`micah_draft_${moduleName}_${draftId}`);
        return Promise.resolve(raw ? { exists: true, content: raw, lastModified: Date.now() } : { exists: false });
      }
      return invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'loadDraft',
        [moduleName, draftId],
        30000
      );
    },

    listDrafts(moduleName = '') {
      if (!hasFileBridge()) return Promise.resolve([]);
      return invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'listDrafts', [moduleName], 20000);
    },

    deleteDraft(moduleName, draftId) {
      if (!hasFileBridge()) {
        localStorage.removeItem(`micah_draft_${moduleName}_${draftId}`);
        return Promise.resolve({ deleted: true });
      }
      return invokeNative(
        global.MicahFileBridge,
        'MicahFileBridge',
        'deleteDraft',
        [moduleName, draftId],
        20000
      );
    },

    getRecentFiles() {
      if (!hasFileBridge()) return Promise.resolve([]);
      return invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'getRecentFiles', [], 20000);
    },

    addRecentFile(uri, name, mimeType, size, module) {
      if (!hasFileBridge()) return;
      global.MicahFileBridge.addRecentFile(uri || '', name || 'Untitled', mimeType || '', Number(size || 0), module || 'viewer');
    },

    removeRecentFile(uri) {
      if (!hasFileBridge()) return Promise.resolve({ removed: true });
      return invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'removeRecentFile', [uri], 20000);
    },

    clearRecentFiles() {
      if (!hasFileBridge()) return Promise.resolve({ cleared: true });
      return invokeNative(global.MicahFileBridge, 'MicahFileBridge', 'clearRecentFiles', [], 20000);
    },

    getPreference(key, defaultValue = '') {
      if (hasFileBridge() && typeof global.MicahFileBridge.getPreference === 'function') {
        return global.MicahFileBridge.getPreference(key, defaultValue);
      }
      try {
        const v = localStorage.getItem('micah_pref_' + key);
        return v !== null ? v : defaultValue;
      } catch (_) {
        return defaultValue;
      }
    },

    setPreference(key, value) {
      if (hasFileBridge() && typeof global.MicahFileBridge.setPreference === 'function') {
        global.MicahFileBridge.setPreference(key, String(value));
      } else {
        try {
          localStorage.setItem('micah_pref_' + key, String(value));
        } catch (_) { /* ignore */ }
      }
    }
  };
  // =========================================================================
  // Native PDF Engine API (1,000+ Page / 100MB+ Safe)
  // =========================================================================

  const PdfAPI = {
    isAvailable: hasPdfBridge,

    openPdf(uriOrPath) {
      return invokeNative(global.MicahPdfBridge, 'MicahPdfBridge', 'openPdf', [uriOrPath], 120000);
    },

    getPageSizes(docId, startPage, count) {
      return invokeNative(global.MicahPdfBridge, 'MicahPdfBridge', 'getPageSizes', [docId, startPage, count], 60000);
    },

    renderPage(docId, pageIndex, targetWidthPx = 1200, isThumbnail = false) {
      return invokeNative(
        global.MicahPdfBridge,
        'MicahPdfBridge',
        'renderPage',
        [docId, pageIndex, targetWidthPx, Boolean(isThumbnail)],
        60000
      );
    },

    exportPdfPageAsImage(docId, pageIndex, targetWidthPx = 1800) {
      return invokeNative(
        global.MicahPdfBridge,
        'MicahPdfBridge',
        'exportPdfPageAsImage',
        [docId, pageIndex, targetWidthPx],
        60000
      );
    },

    closePdf(docId) {
      return invokeNative(global.MicahPdfBridge, 'MicahPdfBridge', 'closePdf', [docId], 20000);
    },

    createPdfFromImages(imageSources, outputTargetUri, fileName, pageSizeMode = 'A4') {
      const json = JSON.stringify(imageSources || []);
      return invokeNative(
        global.MicahPdfBridge,
        'MicahPdfBridge',
        'createPdfFromImages',
        [json, outputTargetUri || '', fileName || 'MICAH_Export.pdf', pageSizeMode],
        180000
      );
    },

    printPdfFile(uriOrPath, jobName) {
      return invokeNative(
        global.MicahPdfBridge,
        'MicahPdfBridge',
        'printPdfFile',
        [uriOrPath, jobName || 'MICAH Document'],
        30000
      );
    },

    printCurrentWebView(jobName) {
      return invokeNative(
        global.MicahPdfBridge,
        'MicahPdfBridge',
        'printCurrentWebView',
        [jobName || 'MICAH Office Document'],
        30000
      );
    }
  };

  // =========================================================================
  // Native ML Kit Scanner, Offline Camera Fallback & Bilingual Offline OCR
  // =========================================================================

  function normalizeOcrLang(lang) {
    const clean = String(lang || '').trim().toLowerCase();
    if (clean === 'amh' || clean === 'am' || clean === 'ethiopic') return 'amh';
    if (clean === 'eng' || clean === 'en') return 'eng';
    return 'amh+eng';
  }

  const ScanAPI = {
    isAvailable: hasScanBridge,

    startDocumentScan(pageLimit = 50, allowGalleryImport = true) {
      return invokeNative(
        global.MicahScanBridge,
        'MicahScanBridge',
        'startDocumentScan',
        [pageLimit, Boolean(allowGalleryImport)],
        0
      );
    },

    startOfflineCameraScan() {
      return invokeNative(
        global.MicahScanBridge,
        'MicahScanBridge',
        'startOfflineCameraScan',
        [],
        0
      );
    },

    getOcrLanguage() {
      if (hasScanBridge() && typeof global.MicahScanBridge.getOcrLanguage === 'function') {
        try {
          return normalizeOcrLang(global.MicahScanBridge.getOcrLanguage());
        } catch (_) {
          // Fallback below
        }
      }
      try {
        return normalizeOcrLang(localStorage.getItem('micah_pref_ocr_lang') || 'amh+eng');
      } catch (_) {
        return 'amh+eng';
      }
    },

    setOcrLanguage(lang) {
      const norm = normalizeOcrLang(lang);
      if (hasScanBridge() && typeof global.MicahScanBridge.setOcrLanguage === 'function') {
        try {
          global.MicahScanBridge.setOcrLanguage(norm);
        } catch (_) { /* ignore */ }
      }
      try {
        localStorage.setItem('micah_pref_ocr_lang', norm);
      } catch (_) { /* ignore */ }
      return norm;
    },

    getOcrCapabilities() {
      const fallback = {
        language: ScanAPI.getOcrLanguage(),
        ethiopicReady: false,
        offlineCameraReady: false,
        supportedLanguages: ['amh+eng', 'amh', 'eng']
      };
      if (hasScanBridge() && typeof global.MicahScanBridge.getOcrCapabilitiesJson === 'function') {
        try {
          const parsed = JSON.parse(global.MicahScanBridge.getOcrCapabilitiesJson());
          if (parsed && typeof parsed === 'object') {
            return {
              language: normalizeOcrLang(parsed.language || fallback.language),
              ethiopicReady: Boolean(parsed.ethiopicReady),
              offlineCameraReady: Boolean(parsed.offlineCameraReady),
              supportedLanguages: Array.isArray(parsed.supportedLanguages)
                ? parsed.supportedLanguages
                : fallback.supportedLanguages
            };
          }
        } catch (_) { /* ignore */ }
      }
      return fallback;
    },

    loadImageDataUrl(uriOrPath, maxDimension = 1600) {
      return invokeNative(
        global.MicahScanBridge,
        'MicahScanBridge',
        'loadImageDataUrl',
        [uriOrPath, maxDimension],
        60000
      );
    },

    saveEditedScanImage(base64DataUrl, existingPath = '') {
      return invokeNative(
        global.MicahScanBridge,
        'MicahScanBridge',
        'saveEditedScanImage',
        [base64DataUrl, existingPath || ''],
        60000
      );
    },

    deleteScanAsset(filePath) {
      return invokeNative(global.MicahScanBridge, 'MicahScanBridge', 'deleteScanAsset', [filePath], 20000);
    },

    recognizeTextFromImage(imageSource, language) {
      if (language) {
        return ScanAPI.recognizeTextFromImageWithLang(imageSource, language);
      }
      return invokeNative(
        global.MicahScanBridge,
        'MicahScanBridge',
        'recognizeTextFromImage',
        [imageSource],
        180000
      );
    },

    recognizeTextFromImageWithLang(imageSource, language) {
      const hasLangMethod = hasScanBridge()
        && typeof global.MicahScanBridge.recognizeTextFromImageWithLang === 'function';
      if (!hasLangMethod) {
        return ScanAPI.recognizeTextFromImage(imageSource);
      }
      return invokeNative(
        global.MicahScanBridge,
        'MicahScanBridge',
        'recognizeTextFromImageWithLang',
        [imageSource, language ? normalizeOcrLang(language) : ''],
        180000
      );
    },

    recognizeTextFromPdfPages(docId, startPage, endPage, language) {
      if (language) {
        return ScanAPI.recognizeTextFromPdfPagesWithLang(docId, startPage, endPage, language);
      }
      return invokeNative(
        global.MicahScanBridge,
        'MicahScanBridge',
        'recognizeTextFromPdfPages',
        [docId, startPage, endPage],
        0
      );
    },

    recognizeTextFromPdfPagesWithLang(docId, startPage, endPage, language) {
      const hasLangMethod = hasScanBridge()
        && typeof global.MicahScanBridge.recognizeTextFromPdfPagesWithLang === 'function';
      if (!hasLangMethod) {
        return ScanAPI.recognizeTextFromPdfPages(docId, startPage, endPage);
      }
      return invokeNative(
        global.MicahScanBridge,
        'MicahScanBridge',
        'recognizeTextFromPdfPagesWithLang',
        [docId, startPage, endPage, language ? normalizeOcrLang(language) : ''],
        0
      );
    }
  };

  global.MicahBridge = {
    isNative: () => hasFileBridge() && hasPdfBridge() && hasScanBridge(),
    file: FileAPI,
    pdf: PdfAPI,
    scan: ScanAPI,
    on,
    off,
    utils: {
      uint8ArrayToBase64,
      base64ToUint8Array,
      toUint8Array
    }
  };
})(window);

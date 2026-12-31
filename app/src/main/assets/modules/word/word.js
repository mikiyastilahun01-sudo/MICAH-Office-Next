/**
 * MICAH Office Next — Word / DOCX Studio Coordinator Module
 * Integrates modular sub-engines:
 *  - word-fonts.js      (Touch-safe Font/Size Picker, active typing typography, A+/A-, Case)
 *  - word-pagination.js (Real visual Page Separation, Page/Section Breaks, Ruler, 30+ pg Lite Mode)
 *  - word-ooxml.js      (Full OOXML .DOCX Serializer: Multi-Section, Breaks, Footnotes, Borders, Fonts)
 *  - word-pro-ui.js     (MS Word Styles Gallery, Floating Mini-Toolbar, Outline, Auto TOC, Design)
 * Preserves docx-preview Exact Layout View, Mammoth.js, offline Legacy .DOC/RTF reader & Drafts.
 */
(function (global) {
  'use strict';

  if (global.MicahI18n && typeof global.MicahI18n.extendDictionary === 'function') {
    global.MicahI18n.extendDictionary(
      {
        'word.fileMenu': 'File',
        'word.tabHome': 'Home',
        'word.tabInsert': 'Insert',
        'word.tabLayout': 'Layout',
        'word.tabView': 'View',
        'word.insImage': '+ Image',
        'word.insTable': '+ Table',
        'word.tblAddRow': '+ Row',
        'word.tblAddCol': '+ Col',
        'word.tblDelRow': '- Row',
        'word.tblDelCol': '- Col',
        'word.tblDelete': 'Del Table',
        'word.insLink': '+ Link',
        'word.insDivider': '+ Divider',
        'word.insDate': '+ Date',
        'word.pageSize': 'Size',
        'word.orientation': 'Orient',
        'word.margins': 'Margins',
        'word.lineSpacing': 'Spacing',
        'word.mobileReflow': 'Mobile Reflow',
        'word.printPageView': 'Print Page View',
        'word.darkPaper': 'Dark Paper',
        'word.findReplace': 'Find & Replace',
        'word.findPlaceholder': 'Find text...',
        'word.replacePlaceholder': 'Replace with...',
        'word.replaceOne': 'Replace',
        'word.replaceAll': 'All',
        'word.fileActionsTitle': 'Document Actions',
        'word.actNew': 'New Blank',
        'word.actOpen': 'Open .DOCX / .DOC / .TXT',
        'word.actSaveAsDocx': 'Save As .DOCX',
        'word.actExportPdf': 'Export / Print PDF',
        'word.actExportTxt': 'Export .TXT',
        'word.actShareDocx': 'Share as .DOCX',
        'word.exactBannerLabel': 'Exact Layout View (Original .DOCX)',
        'word.editBannerLabel': 'Edit Mode',
        'word.btnSwitchEdit': 'Edit Document',
        'word.btnSwitchExact': 'Original Layout',
        'word.hfBtn': 'Header/Footer',
        'word.hfTitle': 'Header, Footer & Page Numbers',
        'word.hfApply': 'Apply',
        'word.hfClear': 'Clear'
      },
      {
        'word.fileMenu': 'ፋይል',
        'word.tabHome': 'መነሻ',
        'word.tabInsert': 'አስገባ',
        'word.tabLayout': 'ገጽታ',
        'word.tabView': 'ዕይታ',
        'word.insImage': '+ ምስል',
        'word.insTable': '+ ሠንጠረዥ',
        'word.tblAddRow': '+ ረድፍ',
        'word.tblAddCol': '+ ዓምድ',
        'word.tblDelRow': '- ረድፍ',
        'word.tblDelCol': '- ዓምድ',
        'word.tblDelete': 'ሠንጠረዥ ሰርዝ',
        'word.insLink': '+ ሊንክ',
        'word.insDivider': '+ መስመር',
        'word.insDate': '+ ቀን',
        'word.pageSize': 'መጠን',
        'word.orientation': 'አቅጣጫ',
        'word.margins': 'ጠርዝ',
        'word.lineSpacing': 'ክፍተት',
        'word.mobileReflow': 'የስልክ ዕይታ',
        'word.printPageView': 'የወረቀት ዕይታ',
        'word.darkPaper': 'ጥቁር ወረቀት',
        'word.findReplace': 'ፈልግ እና ቀይር',
        'word.findPlaceholder': 'ጽሑፍ ፈልግ...',
        'word.replacePlaceholder': 'በዚህ ቀይር...',
        'word.replaceOne': 'ቀይር',
        'word.replaceAll': 'ሁሉንም',
        'word.fileActionsTitle': 'የሰነድ ተግባራት',
        'word.actNew': 'አዲስ ባዶ ሰነድ',
        'word.actOpen': '.DOCX / .DOC / .TXT ክፈት',
        'word.actSaveAsDocx': 'እንደ .DOCX አስቀምጥ',
        'word.actExportPdf': 'ወደ PDF ላክ / ፕሪንት',
        'word.actExportTxt': 'እንደ .TXT አስቀምጥ',
        'word.actShareDocx': 'እንደ .DOCX አጋራ',
        'word.exactBannerLabel': 'ትክክለኛ የሰነድ ቅርጽ (Original .DOCX)',
        'word.editBannerLabel': 'የአርትዖት ሁኔታ (Edit Mode)',
        'word.btnSwitchEdit': 'አርትዕ (Edit)',
        'word.btnSwitchExact': 'ዋና ቅርጽ (Layout)',
        'word.hfBtn': 'ራስጌ/ግርጌ',
        'word.hfTitle': 'ራስጌ፣ ግርጌ እና የገጽ ቁጥር',
        'word.hfApply': 'ተግብር',
        'word.hfClear': 'አጽዳ'
      }
    );
  }

  const TABLE_STYLE_PRESETS = {
    blue: { label: 'Tbl: Blue', headerFill: 'E8F3FF', headerText: '0C2144', stripeFill: 'F8FAFC', borderColor: '94A3B8' },
    navy: { label: 'Tbl: Navy', headerFill: '0C2144', headerText: 'F5FAFF', stripeFill: 'F1F5F9', borderColor: '475569' },
    emerald: { label: 'Tbl: Green', headerFill: 'DCFCE7', headerText: '064E3B', stripeFill: 'F0FDF4', borderColor: '86EFAC' },
    minimal: { label: 'Tbl: Grid', headerFill: 'F3F4F6', headerText: '111827', stripeFill: '', borderColor: '64748B' }
  };

  let quillRegistered = false;
  let submodulesLoadPromise = null;
  let docxPreviewEngine = null;
  let docxPreviewLoadPromise = null;
  const loadedScriptUrls = new Set();

  let rootEl = null;
  let quill = null;
  let lastSelection = { index: 0, length: 0 };

  // Modular sub-controllers
  let fontsCtrl = null;
  let paginationCtrl = null;
  let proUICtrl = null;
  let pageStats = { currentPage: 1, totalPages: 1, lightweightMode: false, pagedVisualEnabled: true };

  let currentFileUri = '';
  let currentFileExt = 'docx';
  let currentCanWrite = false;
  let draftId = 'word_active';
  let isDirty = false;
  let autosaveTimer = null;

  // Exact Layout (.DOCX) View State
  let rawDocxBytes = null;
  let isExactDocxMode = false;
  let editContentLoaded = true;
  let exactBaseScale = 1.0;

  // Layout & Header/Footer State
  let layoutState = {
    size: 'a4',
    orient: 'portrait',
    margin: 'normal',
    spacing: '1.5',
    tableStyle: 'blue',
    cols: 1,
    pageBorder: 'none',
    pageColor: '#FFFFFF',
    watermark: ''
  };
  let headerFooterState = {
    headerText: '',
    footerText: '',
    align: 'center',
    showPageNum: false,
    pageNumPos: 'footer',
    pageNumFmt: 'page_of'
  };
  let viewZoom = 1.0;
  let isPageView = false;
  let isDarkPaper = false;

  // Find & Replace State
  let findMatches = [];
  let activeMatchIdx = -1;
  let findRefreshTimer = null;
  let resizeListener = null;

  const $ = (id) => (rootEl ? rootEl.querySelector(`#${id}`) : null);

  function t(key, fallback) {
    if (global.MicahI18n && typeof global.MicahI18n.t === 'function') {
      const v = global.MicahI18n.t(key);
      if (v && v !== key) return v;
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

  function loadScriptOnce(relPath) {
    const url = resolveAssetUrl(relPath);
    if (loadedScriptUrls.has(url)) return Promise.resolve();
    return new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = url;
      script.async = false;
      script.onload = () => {
        loadedScriptUrls.add(url);
        resolve();
      };
      script.onerror = () => reject(new Error(`Failed to load ${relPath}`));
      document.head.appendChild(script);
    });
  }

  async function ensureWordSubmodules() {
    const mods = global.MicahWordModules;
    if (mods && mods.fonts && mods.pagination && mods.ooxml && mods.proUI) {
      return mods;
    }
    if (submodulesLoadPromise) return await submodulesLoadPromise;

    submodulesLoadPromise = Promise.all([
      loadScriptOnce('modules/word/word-fonts.js'),
      loadScriptOnce('modules/word/word-pagination.js'),
      loadScriptOnce('modules/word/word-ooxml.js'),
      loadScriptOnce('modules/word/word-pro-ui.js')
    ]).then(() => global.MicahWordModules || {});

    try {
      return await submodulesLoadPromise;
    } catch (err) {
      submodulesLoadPromise = null;
      console.warn('Some Word Studio submodules failed to load:', err);
      return global.MicahWordModules || {};
    }
  }

  function resetHeaderFooterState() {
    headerFooterState = {
      headerText: '',
      footerText: '',
      align: 'center',
      showPageNum: false,
      pageNumPos: 'footer',
      pageNumFmt: 'page_of'
    };
  }

  function resetLayoutState() {
    layoutState = {
      size: 'a4',
      orient: 'portrait',
      margin: 'normal',
      spacing: '1.5',
      tableStyle: 'blue',
      cols: 1,
      pageBorder: 'none',
      pageColor: '#FFFFFF',
      watermark: ''
    };
  }
  // =========================================================================
  // Bundled Office Fonts, Exact Layout, Header/Footer & Table Style CSS
  // =========================================================================

  function injectOfficeFontsAndProCssOnce() {
    if (document.getElementById('micah-word-office-fonts-css')) return;
    const f = (file) => resolveAssetUrl(`fonts/${file}`);
    const style = document.createElement('style');
    style.id = 'micah-word-office-fonts-css';
    style.textContent = `
      @font-face { font-family: 'Times New Roman'; src: url('${f('Tinos-Regular.woff2')}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Times New Roman'; src: url('${f('Tinos-Bold.woff2')}') format('woff2'); font-weight: 700; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Tinos'; src: url('${f('Tinos-Regular.woff2')}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Tinos'; src: url('${f('Tinos-Bold.woff2')}') format('woff2'); font-weight: 700; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Calibri'; src: url('${f('Carlito-Regular.woff2')}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Calibri'; src: url('${f('Carlito-Bold.woff2')}') format('woff2'); font-weight: 700; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Carlito'; src: url('${f('Carlito-Regular.woff2')}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Arial'; src: url('${f('Arimo-Regular.woff2')}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Arial'; src: url('${f('Arimo-Bold.woff2')}') format('woff2'); font-weight: 700; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Helvetica'; src: url('${f('Arimo-Regular.woff2')}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Cambria'; src: url('${f('Caladea-Regular.woff2')}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Cambria'; src: url('${f('Caladea-Bold.woff2')}') format('woff2'); font-weight: 700; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Georgia'; src: url('${f('Gelasio-Regular.woff2')}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Georgia'; src: url('${f('Gelasio-Bold.woff2')}') format('woff2'); font-weight: 700; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Courier New'; src: url('${f('CourierPrime-Regular.woff2')}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Courier New'; src: url('${f('CourierPrime-Bold.woff2')}') format('woff2'); font-weight: 700; font-style: normal; font-display: swap; }

      .word-exact-banner {
        display: flex; align-items: center; justify-content: space-between; gap: 8px;
        padding: 7px 12px; background: #0C2144; border-bottom: 1px solid rgba(0, 200, 240, 0.3);
        color: #F5FAFF; font-size: 12px; flex-shrink: 0;
      }
      .word-exact-banner.hidden { display: none !important; }
      .word-exact-badge { display: inline-flex; align-items: center; gap: 6px; font-weight: 600; color: #00C8F0; }
      .word-exact-toggle-btn {
        border: 1px solid #96FF00; background: rgba(150, 255, 0, 0.14); color: #96FF00;
        border-radius: 8px; padding: 5px 12px; font-size: 12px; font-weight: 700; cursor: pointer; white-space: nowrap;
      }
      .word-exact-toggle-btn.secondary { border-color: #00C8F0; background: rgba(0, 200, 240, 0.14); color: #00C8F0; }
      .word-exact-wrap {
        width: 100%; min-height: 100%; padding: 10px 6px 28px 6px; box-sizing: border-box;
        display: flex; flex-direction: column; align-items: center;
      }
      .word-exact-wrap.hidden { display: none !important; }
      .word-exact-host { width: auto; max-width: none; transform-origin: top center; }
      .word-exact-host .docx-wrapper {
        background: transparent !important; padding: 0 !important;
        display: flex !important; flex-direction: column !important; align-items: center !important; gap: 14px !important;
      }
      .word-exact-host .docx-wrapper > section.docx { box-shadow: 0 6px 22px rgba(0, 0, 0, 0.42) !important; margin-bottom: 0 !important; }
      .word-exact-wrap.dark-paper .word-exact-host .docx-wrapper > section.docx { filter: invert(0.9) hue-rotate(180deg); }

      .word-hf-strip {
        font-size: 11px; color: #64748B; padding: 6px 14px; cursor: pointer;
        border-bottom: 1px dashed rgba(148, 163, 184, 0.45); margin-bottom: 6px;
        white-space: pre-wrap; word-break: break-word; position: relative; z-index: 2;
      }
      .word-hf-strip.footer {
        border-bottom: none; border-top: 1px dashed rgba(148, 163, 184, 0.45);
        margin-bottom: 0; margin-top: 16px;
      }
      .word-hf-strip.hidden { display: none !important; }
      .dark-paper .word-hf-strip { color: #91A5BD; border-color: rgba(145, 165, 189, 0.32); }

      #word-paper-sheet table { width: 100%; border-collapse: collapse; margin: 10px 0; }
      #word-paper-sheet td, #word-paper-sheet th { padding: 7px 10px; border: 1px solid #94A3B8; }
      #word-paper-sheet.tbl-style-blue tr:first-child td { background: #E8F3FF; color: #0C2144; font-weight: 700; }
      #word-paper-sheet.tbl-style-blue tr:nth-child(even):not(:first-child) td { background: #F8FAFC; }
      #word-paper-sheet.tbl-style-navy td { border-color: #475569; }
      #word-paper-sheet.tbl-style-navy tr:first-child td { background: #0C2144; color: #F5FAFF; font-weight: 700; }
      #word-paper-sheet.tbl-style-navy tr:nth-child(even):not(:first-child) td { background: #F1F5F9; }
      #word-paper-sheet.tbl-style-emerald td { border-color: #86EFAC; }
      #word-paper-sheet.tbl-style-emerald tr:first-child td { background: #DCFCE7; color: #064E3B; font-weight: 700; }
      #word-paper-sheet.tbl-style-emerald tr:nth-child(even):not(:first-child) td { background: #F0FDF4; }
      #word-paper-sheet.tbl-style-minimal td { border-color: #64748B; }
      #word-paper-sheet.tbl-style-minimal tr:first-child td { background: #F3F4F6; color: #111827; font-weight: 700; }
      #word-paper-sheet.dark-paper tr:nth-child(even):not(:first-child) td { background: rgba(255,255,255,0.04); }

      .word-hf-overlay {
        position: fixed; inset: 0; z-index: 940; background: rgba(4, 12, 28, 0.86);
        display: flex; align-items: center; justify-content: center; padding: 14px;
      }
      .word-hf-overlay.hidden { display: none !important; }
      .word-hf-card {
        width: 100%; max-width: 420px; background: #0C2144; color: #F5FAFF;
        border: 1px solid rgba(0, 200, 240, 0.35); border-radius: 16px; overflow: hidden;
      }
      .word-hf-hdr {
        display: flex; align-items: center; justify-content: space-between;
        padding: 12px 14px; border-bottom: 1px solid rgba(145, 165, 189, 0.22); font-weight: 700; font-size: 14px;
      }
      .word-hf-body { padding: 12px 14px; display: flex; flex-direction: column; gap: 10px; font-size: 12px; }
      .word-hf-field label { display: block; color: #91A5BD; margin-bottom: 4px; font-weight: 600; }
      .word-hf-input, .word-hf-select {
        width: 100%; box-sizing: border-box; background: #06142B; color: #F5FAFF;
        border: 1px solid rgba(0, 200, 240, 0.35); border-radius: 8px; padding: 8px 10px; font-size: 13px;
      }
      .word-hf-row { display: flex; align-items: center; gap: 8px; }
      .word-hf-ftr {
        display: flex; gap: 8px; padding: 10px 14px 12px 14px;
        border-top: 1px solid rgba(145, 165, 189, 0.22);
      }
      .word-hf-btn {
        flex: 1 1 auto; border-radius: 9px; padding: 9px 12px; font-size: 13px; font-weight: 700; cursor: pointer;
        border: 1px solid rgba(145, 165, 189, 0.4); background: #06142B; color: #F5FAFF;
      }
      .word-hf-btn.lime { border-color: #96FF00; background: #96FF00; color: #06142B; }
      @media print {
        .word-exact-banner { display: none !important; }
        .word-exact-host { zoom: 1 !important; }
        .word-hf-strip { border-style: solid; border-color: #CBD5E1; }
      }
    `;
    document.head.appendChild(style);
  }

  function injectWordProContainers() {
    const viewport = $('word-viewport');
    if (viewport) {
      if (!$('word-exact-banner') && viewport.parentElement) {
        const banner = document.createElement('div');
        banner.id = 'word-exact-banner';
        banner.className = 'word-exact-banner hidden';
        banner.innerHTML = `
          <span id="word-exact-banner-text" class="word-exact-badge"></span>
          <button id="word-exact-toggle-btn" class="word-exact-toggle-btn" type="button"></button>
        `;
        viewport.parentElement.insertBefore(banner, viewport);
      }

      if (!$('word-exact-wrap')) {
        const wrap = document.createElement('div');
        wrap.id = 'word-exact-wrap';
        wrap.className = 'word-exact-wrap hidden';
        wrap.innerHTML = `
          <div id="word-exact-styles"></div>
          <div id="word-exact-host" class="word-exact-host"></div>
        `;
        viewport.appendChild(wrap);
      }
    }

    const sheet = $('word-paper-sheet');
    if (sheet) {
      if (!$('word-paper-header')) {
        const hdr = document.createElement('div');
        hdr.id = 'word-paper-header';
        hdr.className = 'word-hf-strip hidden';
        sheet.insertBefore(hdr, sheet.firstChild);
      }
      if (!$('word-paper-footer')) {
        const ftr = document.createElement('div');
        ftr.id = 'word-paper-footer';
        ftr.className = 'word-hf-strip footer hidden';
        sheet.appendChild(ftr);
      }
    }

    // Inject cleanly into responsive .ribbon-row containers
        const layoutPanel = $('word-panel-layout');
    const layoutRow = layoutPanel ? (layoutPanel.querySelector('.ribbon-row') || layoutPanel) : null;
    if (layoutRow && !$('word-btn-hf')) {
      const btn = document.createElement('button');
      btn.id = 'word-btn-hf';
      btn.type = 'button';
      btn.className = 'rib-btn rib-btn-accent';
      btn.textContent = `⌸ ${t('word.hfBtn', 'Header/Footer')}`;
      layoutRow.appendChild(btn);
    }

        const insertPanel = $('word-panel-insert');
    const insertRow = insertPanel ? (insertPanel.querySelector('.ribbon-row') || insertPanel) : null;
    if (insertRow) {
      if (!$('word-tbl-style')) {
        const sel = document.createElement('select');
        sel.id = 'word-tbl-style';
        sel.className = 'ribbon-select';
        sel.title = 'Table Style';
        sel.innerHTML = Object.keys(TABLE_STYLE_PRESETS).map((k) =>
          `<option value="${k}">${TABLE_STYLE_PRESETS[k].label}</option>`
        ).join('');
        insertRow.appendChild(sel);
      }
      if (!$('word-ins-hf')) {
        const btn = document.createElement('button');
        btn.id = 'word-ins-hf';
        btn.type = 'button';
        btn.className = 'rib-btn';
        btn.textContent = `⌸ ${t('word.hfBtn', 'Header/Footer')}`;
        insertRow.appendChild(btn);
      }
    }

    if (rootEl && !$('word-hf-modal')) {
      const modal = document.createElement('div');
      modal.id = 'word-hf-modal';
      modal.className = 'word-hf-overlay hidden no-print';
      modal.innerHTML = `
        <div class="word-hf-card">
          <div class="word-hf-hdr">
            <span>⌸ ${t('word.hfTitle', 'Header, Footer & Page Numbers')}</span>
            <button type="button" id="word-hf-close" style="background:none;border:none;color:#91A5BD;font-size:20px;cursor:pointer;">&times;</button>
          </div>
          <div class="word-hf-body">
            <div class="word-hf-field">
              <label for="word-hf-header-inp">Header Text (English / አማርኛ)</label>
              <input type="text" id="word-hf-header-inp" class="word-hf-input" placeholder="e.g. Company / University Report" />
            </div>
            <div class="word-hf-field">
              <label for="word-hf-footer-inp">Footer Text</label>
              <input type="text" id="word-hf-footer-inp" class="word-hf-input" placeholder="e.g. Prepared by MICAH Office Next" />
            </div>
            <div class="word-hf-row">
              <div class="word-hf-field" style="flex:1;">
                <label for="word-hf-align">Alignment</label>
                <select id="word-hf-align" class="word-hf-select">
                  <option value="left">Left</option>
                  <option value="center">Center</option>
                  <option value="right">Right</option>
                </select>
              </div>
              <div class="word-hf-field" style="flex:1;">
                <label for="word-hf-pgpos">Page # Place</label>
                <select id="word-hf-pgpos" class="word-hf-select">
                  <option value="footer">Footer</option>
                  <option value="header">Header</option>
                </select>
              </div>
            </div>
            <div class="word-hf-row" style="justify-content:space-between;">
              <label style="display:flex;align-items:center;gap:8px;cursor:pointer;color:#F5FAFF;font-weight:600;">
                <input type="checkbox" id="word-hf-pgnum" style="width:16px;height:16px;" />
                Show Page Numbers
              </label>
              <select id="word-hf-pgfmt" class="word-hf-select" style="width:148px;">
                <option value="page_of">Page 1 of N</option>
                <option value="page_x">Page 1</option>
                <option value="num_only">1</option>
              </select>
            </div>
          </div>
          <div class="word-hf-ftr">
            <button type="button" id="word-hf-clear" class="word-hf-btn">${t('word.hfClear', 'Clear')}</button>
            <button type="button" id="word-hf-apply" class="word-hf-btn lime">${t('word.hfApply', 'Apply')}</button>
          </div>
        </div>
      `;
      rootEl.appendChild(modal);
    }
  }

  function applyHeaderFooterToPaper() {
    const hdrEl = $('word-paper-header');
    const ftrEl = $('word-paper-footer');
    const hf = headerFooterState;

    const previewPgText = hf.pageNumFmt === 'num_only'
      ? '1'
      : (hf.pageNumFmt === 'page_x' ? 'Page 1' : `Page 1 of ${Math.max(1, pageStats.totalPages)}`);

    const buildLine = (txt, includePg) => {
      const clean = String(txt || '').trim();
      if (clean && includePg) return `${clean}   •   ${previewPgText}`;
      if (clean) return clean;
      if (includePg) return previewPgText;
      return '';
    };

    const hdrLine = buildLine(hf.headerText, hf.showPageNum && hf.pageNumPos === 'header');
    const ftrLine = buildLine(hf.footerText, hf.showPageNum && hf.pageNumPos !== 'header');

    if (hdrEl) {
      hdrEl.textContent = hdrLine;
      hdrEl.style.textAlign = hf.align || 'center';
      hdrEl.classList.toggle('hidden', !hdrLine);
    }
    if (ftrEl) {
      ftrEl.textContent = ftrLine;
      ftrEl.style.textAlign = hf.align || 'center';
      ftrEl.classList.toggle('hidden', !ftrLine);
    }

    const active = Boolean(hdrLine || ftrLine);
    if ($('word-btn-hf'))$('word-btn-hf').classList.toggle('active', active);
    if ($('word-ins-hf'))$('word-ins-hf').classList.toggle('active', active);
    if (paginationCtrl) paginationCtrl.scheduleRecompute(40);
  }

  async function openHeaderFooterModal() {
    if (isExactDocxMode) await enterEditModeFromExact();
    const hf = headerFooterState;
    if ($('word-hf-header-inp'))$('word-hf-header-inp').value = hf.headerText || '';
    if ($('word-hf-footer-inp'))$('word-hf-footer-inp').value = hf.footerText || '';
    if ($('word-hf-align'))$('word-hf-align').value = hf.align || 'center';
    if ($('word-hf-pgnum'))$('word-hf-pgnum').checked = Boolean(hf.showPageNum);
    if ($('word-hf-pgpos'))$('word-hf-pgpos').value = hf.pageNumPos || 'footer';
    if ($('word-hf-pgfmt'))$('word-hf-pgfmt').value = hf.pageNumFmt || 'page_of';

    const m = $('word-hf-modal');
    if (m) m.classList.remove('hidden');
  }

  function closeHeaderFooterModal() {
    const m = $('word-hf-modal');
    if (m) m.classList.add('hidden');
  }

  function applyHeaderFooterFromModal() {
    headerFooterState = {
      headerText: ($('word-hf-header-inp') ?$('word-hf-header-inp').value : '').trim(),
      footerText: ($('word-hf-footer-inp') ?$('word-hf-footer-inp').value : '').trim(),
      align: ($('word-hf-align') ?$('word-hf-align').value : 'center') || 'center',
      showPageNum: Boolean($('word-hf-pgnum') &&$('word-hf-pgnum').checked),
      pageNumPos: ($('word-hf-pgpos') ?$('word-hf-pgpos').value : 'footer') || 'footer',
      pageNumFmt: ($('word-hf-pgfmt') ?$('word-hf-pgfmt').value : 'page_of') || 'page_of'
    };
    applyHeaderFooterToPaper();
    scheduleAutosave();
    closeHeaderFooterModal();
    global.MicahApp.toast('Header / Footer updated (included in .DOCX & Print)', 'success', 2000);
  }

  async function ensureDocxPreviewEngine() {
    if (docxPreviewEngine && typeof docxPreviewEngine.renderAsync === 'function') {
      return docxPreviewEngine;
    }
    if (docxPreviewLoadPromise) return await docxPreviewLoadPromise;

    docxPreviewLoadPromise = (async () => {
      if (!global.JSZip) await loadScriptOnce('vendor/jszip/jszip.min.js');
      const savedWriter = global.docx;
      try {
        await loadScriptOnce('vendor/docx-preview/docx-preview.min.js');
        if (global.docx && typeof global.docx.renderAsync === 'function') {
          docxPreviewEngine = global.docx;
        }
      } finally {
        if (savedWriter && savedWriter.Document && savedWriter.Packer) {
          global.docx = savedWriter;
        }
      }
      if (!docxPreviewEngine || typeof docxPreviewEngine.renderAsync !== 'function') {
        throw new Error('docx-preview renderer unavailable');
      }
      return docxPreviewEngine;
    })();

    try {
      return await docxPreviewLoadPromise;
    } catch (err) {
      docxPreviewLoadPromise = null;
      throw err;
    }
  }
  function registerQuillExtensionsOnce() {
    if (quillRegistered || !global.Quill) return;
    const Quill = global.Quill;
    const mods = global.MicahWordModules || {};

    if (mods.fonts && typeof mods.fonts.registerQuillFontFormats === 'function') {
      mods.fonts.registerQuillFontFormats(Quill);
    } else {
      const Font = Quill.import('formats/font');
      Font.whitelist = ['ethiopic', 'times-new-roman', 'calibri', 'arial', 'cambria', 'georgia', 'courier-new', 'sans-serif', 'serif', 'monospace'];
      Quill.register(Font, true);

      const Size = Quill.import('attributors/style/size');
      Size.whitelist = ['10px', '11px', '12px', '14px', '16px', '18px', '20px', '22px', '24px', '28px', '36px', '48px'];
      Quill.register(Size, true);
    }

    const BlockEmbed = Quill.import('blots/block/embed');
    class DividerBlot extends BlockEmbed {
      static create() { return super.create(); }
    }
    DividerBlot.blotName = 'divider';
    DividerBlot.tagName = 'hr';
    Quill.register(DividerBlot, true);

    if (mods.pagination && typeof mods.pagination.registerQuillBreakBlots === 'function') {
      mods.pagination.registerQuillBreakBlots(Quill);
    }
    if (mods.proUI && typeof mods.proUI.registerQuillProBlots === 'function') {
      mods.proUI.registerQuillProBlots(Quill);
    }

    quillRegistered = true;
  }

  function sanitizeDocTitle(raw, defaultExt = 'docx') {
    let name = String(raw || '').replace(/[\\/:*?"<>|]/g, '_').trim();
    if (!name) name = `Untitled.${defaultExt}`;
    if (!/\.[a-z0-9]{2,5}$/i.test(name)) name += `.${defaultExt}`;
    return name;
  }

  function ensureDocxFileName(raw) {
    const base = String(raw || 'Untitled').replace(/\.[^.]+$/, '').replace(/[\\/:*?"<>|]/g, '_').trim() || 'Untitled';
    return `${base}.docx`;
  }

  function setAutosaveStatus(label, color) {
    const badge = $('word-autosave-badge');
    if (!badge) return;
    badge.textContent = label;
    badge.style.color = color || 'var(--neon-lime)';
  }

  function updateStatusBar() {
    const countsEl = $('word-stat-counts');
    if (countsEl) {
      let text = '';
      if (isExactDocxMode) {
        const host = $('word-exact-host');
        text = host ? (host.innerText || '').trim() : '';
      } else if (quill) {
        text = quill.getText().trim();
      }
      const words = text ? text.split(/\s+/).length : 0;
      countsEl.textContent = `${words} words • ${text.length} chars`;
    }

    const pageEl = $('word-stat-pageinfo');
    if (pageEl) {
      if (isExactDocxMode) {
        pageEl.textContent = `EXACT DOCX • ${Math.round(viewZoom * 100)}%`;
      } else {
        const sz = layoutState.size.toUpperCase();
        const ori = layoutState.orient === 'landscape' ? 'Landscape' : 'Portrait';
        const lite = pageStats.lightweightMode ? ' • Lite' : '';
        pageEl.textContent = `Page ${pageStats.currentPage}/${pageStats.totalPages} • ${sz} ${ori} • ${Math.round(viewZoom * 100)}%${lite}`;
      }
    }
  }

  function scheduleAutosave() {
    isDirty = true;
    setAutosaveStatus('Saving...', 'var(--electric-cyan)');
    if (autosaveTimer) clearTimeout(autosaveTimer);
    autosaveTimer = setTimeout(() => { persistDraftNow(); }, 1000);
  }

  async function persistDraftNow() {
    if (!quill || (isExactDocxMode && !isDirty)) return;
    const titleEl = $('word-doc-title');
    const payload = {
      title: titleEl ? titleEl.value : 'Untitled.docx',
      currentFileUri,
      currentFileExt,
      layout: layoutState,
      headerFooter: headerFooterState,
      delta: quill.getContents(),
      savedAt: Date.now()
    };
    try {
      await global.MicahBridge.file.saveDraft('word', draftId, payload);
      setAutosaveStatus('Draft Saved', 'var(--neon-lime)');
    } catch (err) {
      console.warn('Word draft autosave failed:', err);
      setAutosaveStatus('Draft Error', 'var(--danger-red)');
    }
  }

  // =========================================================================
  // Exact Original .DOCX Layout Renderer & Seamless Mode Switching
  // =========================================================================

  function clearExactDocxState() {
    rawDocxBytes = null;
    isExactDocxMode = false;
    editContentLoaded = true;
    exactBaseScale = 1.0;

    if ($('word-exact-host')) $('word-exact-host').innerHTML = '';
    if ($('word-exact-styles')) $('word-exact-styles').innerHTML = '';
    if ($('word-exact-wrap')) $('word-exact-wrap').classList.add('hidden');
    if ($('word-exact-banner')) $('word-exact-banner').classList.add('hidden');
    if ($('word-paper-zoom')) $('word-paper-zoom').classList.remove('hidden');
  }

  function updateExactBannerUI() {
    const banner = $('word-exact-banner');
    const label = $('word-exact-banner-text');
    const btn = $('word-exact-toggle-btn');
    if (!banner || !label || !btn) return;

    if (!rawDocxBytes) { banner.classList.add('hidden'); return; }

    banner.classList.remove('hidden');
    if (isExactDocxMode) {
      label.textContent = t('word.exactBannerLabel', 'Exact Layout View (Original .DOCX)');
      btn.textContent = `✎ ${t('word.btnSwitchEdit', 'Edit Document')}`;
      btn.classList.remove('secondary');
    } else {
      label.textContent = t('word.editBannerLabel', 'Edit Mode');
      btn.textContent = `👁 ${t('word.btnSwitchExact', 'Original Layout')}`;
      btn.classList.add('secondary');
    }
  }

  function computeAndApplyExactZoom() {
    const viewport = $('word-viewport');
    const host = $('word-exact-host');
    if (!viewport || !host) return;

    const firstSection = host.querySelector('section.docx');
    const availW = Math.max(260, viewport.clientWidth - 20);
    if (firstSection) {
      const prevZoom = host.style.zoom;
      host.style.zoom = '1';
      const pageW = firstSection.offsetWidth || 794;
      host.style.zoom = prevZoom;
      exactBaseScale = pageW > availW ? (availW / pageW) : 1.0;
    } else {
      exactBaseScale = 1.0;
    }

    host.style.zoom = String(Math.max(0.3, Math.min(2.4, exactBaseScale * viewZoom)));
  }

  async function renderExactDocxLayout(bytes) {
    const engine = await ensureDocxPreviewEngine();
    const exactWrap = $('word-exact-wrap');
    const exactHost = $('word-exact-host');
    const exactStyles = $('word-exact-styles');
    const paperZoom = $('word-paper-zoom');
    if (!exactWrap || !exactHost) throw new Error('Exact layout viewport unavailable');

    exactHost.innerHTML = '';
    if (exactStyles) exactStyles.innerHTML = '';

    const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    await engine.renderAsync(ab, exactHost, exactStyles || exactHost, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
      experimental: false
    });

    isExactDocxMode = true;
    viewZoom = 1.0;
    if ($('word-view-zoom-label')) $('word-view-zoom-label').textContent = '100%';
    if (paperZoom) paperZoom.classList.add('hidden');
    exactWrap.classList.remove('hidden');
    exactWrap.classList.toggle('dark-paper', isDarkPaper);

    computeAndApplyExactZoom();
    updateExactBannerUI();
    updateStatusBar();
  }

  async function loadDocxIntoQuillForEdit() {
    if (editContentLoaded || !rawDocxBytes) return;
    if (!global.mammoth) throw new Error('Mammoth.js DOCX editor importer is unavailable');

    global.MicahApp.showLoading('Preparing Edit Mode...', 'Converting DOCX structure', 45);
    await yieldFrame();
    try {
      const ab = rawDocxBytes.buffer.slice(rawDocxBytes.byteOffset, rawDocxBytes.byteOffset + rawDocxBytes.byteLength);
      const result = await global.mammoth.convertToHtml(
        { arrayBuffer: ab },
        {
          includeDefaultStyleMap: true,
          styleMap: [
            "p[style-name='Title'] => h1:fresh",
            "p[style-name='Subtitle'] => h2:fresh",
            "p[style-name='Heading 1'] => h1:fresh",
            "p[style-name='Heading 2'] => h2:fresh",
            "p[style-name='Heading 3'] => h3:fresh",
            'u => u',
            'strike => s'
          ]
        }
      );
      quill.setContents([]);
      quill.clipboard.dangerouslyPasteHTML(result.value || '<p></p>');
      quill.history.clear();
      editContentLoaded = true;
      global.MicahApp.hideLoading();
    } catch (err) {
      global.MicahApp.hideLoading();
      throw err;
    }
  }

  async function enterEditModeFromExact() {
    if (!isExactDocxMode) return;
    try {
      await loadDocxIntoQuillForEdit();
      isExactDocxMode = false;
      if ($('word-exact-wrap')) $('word-exact-wrap').classList.add('hidden');
      if ($('word-paper-zoom')) $('word-paper-zoom').classList.remove('hidden');
      applyViewZoom(1.0);
      updateExactBannerUI();
      if (paginationCtrl) paginationCtrl.scheduleRecompute(80);
      if (proUICtrl) proUICtrl.refreshFootnotesPreview();
      updateStatusBar();
      global.MicahApp.toast('Switched to Edit Mode', 'info', 1600);
    } catch (err) {
      console.error('Switch to Edit Mode failed:', err);
      global.MicahApp.toast(err.message || 'Unable to switch to Edit Mode', 'error');
    }
  }

  function showExactDocxMode() {
    if (!rawDocxBytes || isExactDocxMode) return;
    isExactDocxMode = true;
    if ($('word-paper-zoom')) $('word-paper-zoom').classList.add('hidden');
    if ($('word-exact-wrap')) $('word-exact-wrap').classList.remove('hidden');
    viewZoom = 1.0;
    if ($('word-view-zoom-label')) $('word-view-zoom-label').textContent = '100%';
    computeAndApplyExactZoom();
    updateExactBannerUI();
    updateStatusBar();
  }

  // =========================================================================
  // Built-In Pro Document Templates & Formatting Helpers
  // =========================================================================

  function applyTemplate(templateId) {
    if (!quill) return;
    clearExactDocxState();
    resetLayoutState();
    resetHeaderFooterState();
    const titleEl = $('word-doc-title');

    if (templateId === 'resume_cv') {
      if (titleEl) titleEl.value = 'Professional_CV.docx';
      layoutState.tableStyle = 'navy';
      quill.clipboard.dangerouslyPasteHTML(`
        <h1>FULL NAME</h1>
        <p><strong>Role / Title</strong> &bull; City, Country &bull; email@example.com &bull; +251 900 000 000</p>
        <hr/>
        <h2>Professional Summary</h2>
        <p>Results-driven graduate and analyst with strong quantitative, software, and communication skills. Experienced in data collection, statistical modeling, and collaborative project delivery.</p>
        <h2>Education</h2>
        <p><strong>Bachelor of Science</strong> — University Name (2022 – 2026)</p>
        <ul>
          <li>Relevant Coursework: Applied Statistics, Data Analysis, Research Methods</li>
          <li>Academic Standing &amp; Projects: Capstone research project &amp; training delivery</li>
        </ul>
        <h2>Key Skills</h2>
        <ul>
          <li><strong>Technical:</strong> Data Analysis, Spreadsheet Modeling, Document Automation</li>
          <li><strong>Languages:</strong> English, አማርኛ (Amharic)</li>
        </ul>
        <h2>Experience &amp; Projects</h2>
        <p><strong>Project Lead / Intern</strong> — Organization Name</p>
        <ul>
          <li>Designed structured questionnaires and validated field datasets with clean QA checks.</li>
          <li>Prepared executive reports and visual presentations for stakeholders.</li>
        </ul>
      `);
    } else if (templateId === 'project_report') {
      if (titleEl) titleEl.value = 'Project_Report.docx';
      layoutState.tableStyle = 'blue';
      headerFooterState = {
        headerText: 'Project Progress Report',
        footerText: 'MICAH Office Next',
        align: 'right',
        showPageNum: true,
        pageNumPos: 'footer',
        pageNumFmt: 'page_of'
      };
      const today = new Date().toLocaleDateString();
      quill.clipboard.dangerouslyPasteHTML(`
        <h1>Project Progress Report</h1>
        <p><strong>Date:</strong> ${today} &nbsp;|&nbsp; <strong>Prepared by:</strong> MICAH Office Next</p>
        <hr/>
        <h2>1. Executive Summary</h2>
        <p>Summarize the primary objectives, milestones achieved during this reporting period, and upcoming deliverables.</p>
        <h2>2. Milestone Tracker</h2>
        <table>
          <tbody>
            <tr><td><strong>Phase</strong></td><td><strong>Deliverable</strong></td><td><strong>Status</strong></td></tr>
            <tr><td>Phase 1</td><td>Requirements &amp; Architecture</td><td>Completed</td></tr>
            <tr><td>Phase 2</td><td>Implementation &amp; Testing</td><td>In Progress</td></tr>
            <tr><td>Phase 3</td><td>Final Review &amp; Deployment</td><td>Planned</td></tr>
          </tbody>
        </table>
        <h2>3. Risks &amp; Recommendations</h2>
        <ol>
          <li>Identify key schedule or resource dependencies early.</li>
          <li>Maintain regular offline backups and quality checks.</li>
        </ol>
      `);
    } else {
      if (titleEl) titleEl.value = 'Untitled.docx';
      quill.setContents([{ insert: '\n' }]);
    }

    applyLayoutToPaper();
    applyHeaderFooterToPaper();
    quill.history.clear();
    isDirty = false;
    if (paginationCtrl) paginationCtrl.scheduleRecompute(60);
    if (proUICtrl) proUICtrl.refreshFootnotesPreview();
    updateStatusBar();
  }

  function getSafeSelection() {
    if (!quill) return { index: 0, length: 0 };
    const sel = quill.getSelection();
    if (sel) {
      lastSelection = sel;
      return sel;
    }
    const maxIdx = Math.max(0, quill.getLength() - 1);
    const idx = Math.min(lastSelection.index || 0, maxIdx);
    return {
      index: idx,
      length: Math.min(lastSelection.length || 0, maxIdx - idx)
    };
  }

  function restoreFocusAndApply(fn) {
    if (!quill) return;
    if (isExactDocxMode) {
      enterEditModeFromExact();
      return;
    }
    const sel = getSafeSelection();
    quill.focus();
    quill.setSelection(sel.index, sel.length, 'silent');
    fn(sel);
    syncToolbarState();
  }

  function applyInlineFormatSafe(key, value) {
    restoreFocusAndApply((sel) => {
      if (sel.length > 0) {
        quill.formatText(sel.index, sel.length, key, value, 'user');
        quill.setSelection(sel.index, sel.length, 'silent');
      } else {
        quill.format(key, value, 'user');
      }
    });
  }

  function syncToolbarState() {
    if (!quill || !rootEl || isExactDocxMode) return;
    const sel = getSafeSelection();
    const fmt = quill.getFormat(sel.index, sel.length);

    if ($('word-fmt-header')) $('word-fmt-header').value = fmt.header ? String(fmt.header) : '';
    if (!fontsCtrl) {
      if ($('word-fmt-font')) $('word-fmt-font').value = fmt.font || 'ethiopic';
      if ($('word-fmt-size')) $('word-fmt-size').value = fmt.size || '14px';
    }

    rootEl.querySelectorAll('.rib-btn[data-fmt]').forEach((btn) => {
      btn.classList.toggle('active', Boolean(fmt[btn.getAttribute('data-fmt')]));
    });
    rootEl.querySelectorAll('.rib-btn[data-script]').forEach((btn) => {
      btn.classList.toggle('active', fmt.script === btn.getAttribute('data-script'));
    });
    rootEl.querySelectorAll('.rib-btn[data-align]').forEach((btn) => {
      btn.classList.toggle('active', (fmt.align || '') === btn.getAttribute('data-align'));
    });
    rootEl.querySelectorAll('.rib-btn[data-list]').forEach((btn) => {
      btn.classList.toggle('active', fmt.list === btn.getAttribute('data-list'));
    });
  }

  function switchRibbonTab(tabName) {
    if (!rootEl) return;
    rootEl.querySelectorAll('.ribbon-tab').forEach((tEl) => {
      tEl.classList.toggle('active', tEl.getAttribute('data-ribbon-tab') === tabName);
    });
    ['home', 'insert', 'layout', 'view'].forEach((name) => {
      const panel = $(`word-panel-${name}`);
      if (panel) panel.classList.toggle('hidden', name !== tabName);
    });
  }

  function applyLayoutToPaper() {
    const sheet = $('word-paper-sheet');
    if (!sheet) return;

    sheet.classList.remove(
      'size-a4', 'size-letter', 'size-legal',
      'orient-portrait', 'orient-landscape',
      'margin-normal', 'margin-narrow', 'margin-wide',
      'tbl-style-blue', 'tbl-style-navy', 'tbl-style-emerald', 'tbl-style-minimal'
    );
    const tblKey = TABLE_STYLE_PRESETS[layoutState.tableStyle] ? layoutState.tableStyle : 'blue';
    sheet.classList.add(
      `size-${layoutState.size}`,
      `orient-${layoutState.orient}`,
      `margin-${layoutState.margin}`,
      `tbl-style-${tblKey}`
    );
    sheet.style.setProperty('--word-line-height', layoutState.spacing);

    if ($('word-lay-size')) $('word-lay-size').value = layoutState.size;
    if ($('word-lay-orient')) $('word-lay-orient').value = layoutState.orient;
    if ($('word-lay-margin')) $('word-lay-margin').value = layoutState.margin;
    if ($('word-lay-spacing')) $('word-lay-spacing').value = layoutState.spacing;
    if ($('word-tbl-style')) $('word-tbl-style').value = tblKey;

    if (proUICtrl) proUICtrl.applyDesignToPaper();
    if (paginationCtrl) {
      paginationCtrl.updateRuler();
      paginationCtrl.scheduleRecompute(40);
    }
    updateStatusBar();
    refreshSearchHighlightsOverlay();
  }

  function applyViewZoom(nextZoom) {
    viewZoom = Math.max(0.5, Math.min(2.2, Math.round(nextZoom * 100) / 100));
    if ($('word-view-zoom-label')) $('word-view-zoom-label').textContent = `${Math.round(viewZoom * 100)}%`;

    if (isExactDocxMode) {
      computeAndApplyExactZoom();
      updateStatusBar();
      return;
    }
    const zoomWrap = $('word-paper-zoom');
    if (zoomWrap) zoomWrap.style.transform = viewZoom === 1 ? '' : `scale(${viewZoom})`;
    updateStatusBar();
    refreshSearchHighlightsOverlay();
  }

  function toggleViewMode() {
    if (isExactDocxMode) { enterEditModeFromExact(); return; }
    isPageView = !isPageView;
    const viewport = $('word-viewport');
    const btn = $('word-view-mode');
    if (viewport) {
      viewport.classList.toggle('mode-page', isPageView);
      viewport.classList.toggle('mode-reflow', !isPageView);
    }
    if (btn) {
      const key = isPageView ? 'word.printPageView' : 'word.mobileReflow';
      btn.textContent = t(key, isPageView ? 'Print Page View' : 'Mobile Reflow');
    }
    if (isPageView && viewport) {
      const sheet = $('word-paper-sheet');
      const availW = viewport.clientWidth - 24;
      const targetW = sheet ? sheet.offsetWidth : 794;
      if (availW > 0 && targetW > availW) applyViewZoom(availW / targetW);
    } else {
      applyViewZoom(1.0);
    }
    if (paginationCtrl) paginationCtrl.scheduleRecompute(60);
  }

  function toggleDarkPaper() {
    isDarkPaper = !isDarkPaper;
    if ($('word-paper-sheet')) $('word-paper-sheet').classList.toggle('dark-paper', isDarkPaper);
    if ($('word-exact-wrap')) $('word-exact-wrap').classList.toggle('dark-paper', isDarkPaper);
    if ($('word-view-dark-paper')) $('word-view-dark-paper').classList.toggle('active', isDarkPaper);
    if (proUICtrl) proUICtrl.applyDesignToPaper();
  }
  // =========================================================================
  // Insert Actions & Non-Destructive Find / Replace
  // =========================================================================

  async function insertGalleryImage() {
    if (isExactDocxMode) await enterEditModeFromExact();
    try {
      const res = await global.MicahBridge.file.pickImageFromGallery(1400);
      if (!res || res.cancelled || !res.dataUrl) return;
      restoreFocusAndApply((sel) => {
        quill.insertEmbed(sel.index, 'image', res.dataUrl, 'user');
        quill.insertText(sel.index + 1, '\n', 'user');
        quill.setSelection(sel.index + 2, 0, 'silent');
      });
      if (paginationCtrl) paginationCtrl.scheduleRecompute(120);
      global.MicahApp.toast('Image inserted', 'success', 1600);
    } catch (err) {
      console.error('Insert image failed:', err);
      global.MicahApp.toast(err.message || 'Unable to insert image', 'error');
    }
  }

  async function insertNewTable() {
    if (isExactDocxMode) await enterEditModeFromExact();
    const raw = await global.MicahApp.prompt({
      title: 'Insert Table',
      message: 'Enter rows x columns (e.g. 3x3 or 4x2):',
      defaultValue: '3x3',
      placeholder: '3x3'
    });
    if (!raw) return;
    const match = String(raw).trim().match(/^(\d+)\s*[xX*,]\s*(\d+)$/);
    const rows = match ? Math.max(1, Math.min(30, parseInt(match[1], 10))) : 3;
    const cols = match ? Math.max(1, Math.min(12, parseInt(match[2], 10))) : 3;

    restoreFocusAndApply(() => {
      const tableMod = quill.getModule('table');
      if (tableMod && typeof tableMod.insertTable === 'function') tableMod.insertTable(rows, cols);
      else global.MicahApp.toast('Table module unavailable', 'error');
    });
    if (paginationCtrl) paginationCtrl.scheduleRecompute(80);
  }

  function runTableAction(actionName) {
    if (!quill || isExactDocxMode) return;
    restoreFocusAndApply(() => {
      const tableMod = quill.getModule('table');
      if (!tableMod || typeof tableMod[actionName] !== 'function') {
        global.MicahApp.toast('Place cursor inside a table first.', 'info');
        return;
      }
      try {
        tableMod[actionName]();
      } catch (_) {
        global.MicahApp.toast('Place cursor inside a table cell first.', 'info');
      }
    });
    if (paginationCtrl) paginationCtrl.scheduleRecompute(80);
  }

  async function insertOrEditLink() {
    if (isExactDocxMode) await enterEditModeFromExact();
    const sel = getSafeSelection();
    const currentFmt = quill.getFormat(sel.index, sel.length);
    const url = await global.MicahApp.prompt({
      title: 'Insert / Edit Link',
      message: 'Enter URL (leave blank to remove link):',
      defaultValue: currentFmt.link || 'https://',
      placeholder: 'https://example.com'
    });
    if (url === null) return;
    const trimmed = url.trim();
    restoreFocusAndApply((s) => {
      if (!trimmed) {
        quill.format('link', false, 'user');
      } else if (s.length === 0) {
        quill.insertText(s.index, trimmed, { link: trimmed }, 'user');
        quill.setSelection(s.index + trimmed.length, 0, 'silent');
      } else {
        quill.formatText(s.index, s.length, 'link', trimmed, 'user');
      }
    });
  }

  function insertDividerRule() {
    restoreFocusAndApply((sel) => {
      quill.insertText(sel.index, '\n', 'user');
      quill.insertEmbed(sel.index + 1, 'divider', true, 'user');
      quill.insertText(sel.index + 2, '\n', 'user');
      quill.setSelection(sel.index + 3, 0, 'silent');
    });
  }

  function insertCurrentDate() {
    const str = new Date().toLocaleDateString(undefined, { year: 'numeric', month: 'long', day: 'numeric' });
    restoreFocusAndApply((sel) => {
      quill.insertText(sel.index, str, 'user');
      quill.setSelection(sel.index + str.length, 0, 'silent');
    });
  }

  async function toggleFindBar(forceOpen) {
    const bar = $('word-find-bar');
    if (!bar) return;
    const shouldShow = typeof forceOpen === 'boolean' ? forceOpen : bar.classList.contains('hidden');
    if (shouldShow && isExactDocxMode) await enterEditModeFromExact();
    bar.classList.toggle('hidden', !shouldShow);

    if (shouldShow) {
      const input = $('word-find-input');
      if (input) setTimeout(() => { input.focus(); input.select(); }, 30);
      runFindSearch(false);
    } else {
      clearFindHighlights();
    }
  }

  function clearFindHighlights() {
    findMatches = [];
    activeMatchIdx = -1;
    if ($('word-search-overlay')) $('word-search-overlay').innerHTML = '';
    if ($('word-find-count')) $('word-find-count').textContent = '0 / 0';
  }

  function runFindSearch(jumpToFirst = true) {
    if (!quill || isExactDocxMode) return;
    const query = $('word-find-input') ? $('word-find-input').value : '';
    const countEl = $('word-find-count');

    findMatches = [];
    activeMatchIdx = -1;
    if (!query) { clearFindHighlights(); return; }

    const hay = quill.getText().toLowerCase();
    const needle = query.toLowerCase();
    let pos = 0;

    while (pos < hay.length) {
      const idx = hay.indexOf(needle, pos);
      if (idx === -1) break;
      findMatches.push({ index: idx, length: needle.length });
      pos = idx + Math.max(1, needle.length);
      if (findMatches.length >= 2000) break;
    }

    if (findMatches.length > 0) {
      activeMatchIdx = 0;
      if (countEl) countEl.textContent = `1 / ${findMatches.length}`;
      refreshSearchHighlightsOverlay();
      if (jumpToFirst) scrollToActiveMatch();
    } else {
      if (countEl) countEl.textContent = '0 / 0';
      if ($('word-search-overlay')) $('word-search-overlay').innerHTML = '';
    }
  }

  function getMatchClientRects(matchIndex, matchLength) {
    try {
      const startLeaf = quill.getLeaf(matchIndex);
      const endLeaf = quill.getLeaf(matchIndex + matchLength);
      if (startLeaf && startLeaf[0] && endLeaf && endLeaf[0]) {
        const sNode = startLeaf[0].domNode;
        const eNode = endLeaf[0].domNode;
        if (sNode.nodeType === Node.TEXT_NODE && eNode.nodeType === Node.TEXT_NODE) {
          const range = document.createRange();
          range.setStart(sNode, Math.min(startLeaf[1], sNode.length));
          range.setEnd(eNode, Math.min(endLeaf[1], eNode.length));
          return Array.from(range.getClientRects());
        }
      }
    } catch (_) {}

    try {
      const b = quill.getBounds(matchIndex, matchLength);
      const container = quill.root.parentElement;
      if (b && container) {
        const cr = container.getBoundingClientRect();
        return [{
          left: cr.left + b.left * viewZoom,
          top: cr.top + b.top * viewZoom,
          width: Math.max(4, b.width * viewZoom),
          height: Math.max(14, b.height * viewZoom)
        }];
      }
    } catch (_) {}
    return [];
  }

  function refreshSearchHighlightsOverlay() {
    const overlay = $('word-search-overlay');
    const sheet = $('word-paper-sheet');
    if (!overlay || !sheet || !quill || isExactDocxMode) return;

    const bar = $('word-find-bar');
    if (!bar || bar.classList.contains('hidden') || findMatches.length === 0) {
      overlay.innerHTML = '';
      return;
    }

    const sheetRect = sheet.getBoundingClientRect();
    const scale = viewZoom || 1;
    const frag = document.createDocumentFragment();
    const renderLimit = Math.min(findMatches.length, 300);

    const addBox = (idx) => {
      const m = findMatches[idx];
      if (!m) return;
      for (const r of getMatchClientRects(m.index, m.length)) {
        if (r.width <= 0 || r.height <= 0) continue;
        const box = document.createElement('div');
        box.className = idx === activeMatchIdx ? 'word-match-box active' : 'word-match-box';
        box.style.left = `${(r.left - sheetRect.left) / scale}px`;
        box.style.top = `${(r.top - sheetRect.top) / scale}px`;
        box.style.width = `${r.width / scale}px`;
        box.style.height = `${r.height / scale}px`;
        frag.appendChild(box);
      }
    };

    for (let i = 0; i < renderLimit; i++) addBox(i);
    if (activeMatchIdx >= renderLimit) addBox(activeMatchIdx);

    overlay.innerHTML = '';
    overlay.appendChild(frag);
  }

  function scrollToActiveMatch() {
    const overlay = $('word-search-overlay');
    if (!overlay) return;
    const activeBox = overlay.querySelector('.word-match-box.active');
    if (activeBox && typeof activeBox.scrollIntoView === 'function') {
      activeBox.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
    }
  }

  function jumpFindMatch(delta) {
    if (findMatches.length === 0) { runFindSearch(true); return; }
    activeMatchIdx = (activeMatchIdx + delta + findMatches.length) % findMatches.length;
    if ($('word-find-count')) $('word-find-count').textContent = `${activeMatchIdx + 1} / ${findMatches.length}`;
    refreshSearchHighlightsOverlay();
    scrollToActiveMatch();
  }

  function replaceCurrentMatch() {
    if (!quill || isExactDocxMode || findMatches.length === 0 || activeMatchIdx < 0) return;
    const replacement = $('word-replace-input') ? $('word-replace-input').value : '';
    const match = findMatches[activeMatchIdx];
    const fmt = quill.getFormat(match.index, match.length);

    quill.deleteText(match.index, match.length, 'user');
    if (replacement) quill.insertText(match.index, replacement, fmt, 'user');

    const prevIdx = activeMatchIdx;
    runFindSearch(false);
    if (findMatches.length > 0) {
      activeMatchIdx = Math.min(prevIdx, findMatches.length - 1);
      if ($('word-find-count')) $('word-find-count').textContent = `${activeMatchIdx + 1} / ${findMatches.length}`;
      refreshSearchHighlightsOverlay();
      scrollToActiveMatch();
    }
  }

  function replaceAllMatches() {
    if (!quill || isExactDocxMode || findMatches.length === 0) return;
    const replacement = $('word-replace-input') ? $('word-replace-input').value : '';
    const total = findMatches.length;

    for (let i = findMatches.length - 1; i >= 0; i--) {
      const m = findMatches[i];
      const fmt = quill.getFormat(m.index, m.length);
      quill.deleteText(m.index, m.length, 'user');
      if (replacement) quill.insertText(m.index, replacement, fmt, 'user');
    }

    runFindSearch(false);
    global.MicahApp.toast(`Replaced ${total} match(es)`, 'success');
  }

  // =========================================================================
  // OOXML .DOCX Export Delegation & Offline Legacy .DOC / RTF Reader
  // =========================================================================

  async function buildRealDocxBytes() {
    if (rawDocxBytes && isExactDocxMode && !isDirty) {
      return rawDocxBytes;
    }
    const ooxmlMod = global.MicahWordModules && global.MicahWordModules.ooxml;
    if (!ooxmlMod || typeof ooxmlMod.buildDocxBytes !== 'function') {
      throw new Error('OOXML serializer module is unavailable');
    }
    return await ooxmlMod.buildDocxBytes({
      editorRoot: quill.root,
      layoutState,
      headerFooterState,
      tablePresets: TABLE_STYLE_PRESETS,
      docx: global.docx
    });
  }

  const CP1252_MAP = {
    0x80: 0x20AC, 0x82: 0x201A, 0x83: 0x0192, 0x84: 0x201E, 0x85: 0x2026,
    0x86: 0x2020, 0x87: 0x2021, 0x88: 0x02C6, 0x89: 0x2030, 0x8A: 0x0160,
    0x8B: 0x2039, 0x8C: 0x0152, 0x8E: 0x017D, 0x91: 0x2018, 0x92: 0x2019,
    0x93: 0x201C, 0x94: 0x201D, 0x95: 0x2022, 0x96: 0x2013, 0x97: 0x2014,
    0x98: 0x02DC, 0x99: 0x2122, 0x9A: 0x0161, 0x9B: 0x203A, 0x9C: 0x0153,
    0x9E: 0x017E, 0x9F: 0x0178
  };

  function decodeCp1252(bytes, start, end) {
    let out = '';
    const lim = Math.min(bytes.length, end);
    for (let i = Math.max(0, start); i < lim; i++) out += String.fromCharCode(CP1252_MAP[bytes[i]] || bytes[i]);
    return out;
  }

  function decodeUtf16Le(bytes, start, end) {
    let out = '';
    const lim = Math.min(bytes.length - 1, end - 1);
    for (let i = Math.max(0, start); i < lim; i += 2) out += String.fromCharCode(bytes[i] | (bytes[i + 1] << 8));
    return out;
  }

  function isOle2Magic(bytes) {
    return bytes.length >= 8
      && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0
      && bytes[4] === 0xA1 && bytes[5] === 0xB1 && bytes[6] === 0x1A && bytes[7] === 0xE1;
  }

  function isZipDocxMagic(bytes) {
    return bytes.length >= 4
      && bytes[0] === 0x50 && bytes[1] === 0x4B
      && (bytes[2] === 0x03 || bytes[2] === 0x05 || bytes[2] === 0x07);
  }

  function cleanWordControlChars(rawStr) {
    let out = '';
    const fieldStack = [];
    for (let i = 0; i < rawStr.length; i++) {
      const code = rawStr.charCodeAt(i);
      if (code === 0x13) { fieldStack.push(false); continue; }
      if (code === 0x14) { if (fieldStack.length > 0) fieldStack[fieldStack.length - 1] = true; continue; }
      if (code === 0x15) { if (fieldStack.length > 0) fieldStack.pop(); continue; }
      if (fieldStack.some((v) => !v)) continue;

      if (code === 0x07) {
        if (i + 1 < rawStr.length && rawStr.charCodeAt(i + 1) === 0x07) { out += '\n'; i++; }
        else out += '\t';
      } else if (code === 0x0D) {
        if (i + 1 < rawStr.length && rawStr.charCodeAt(i + 1) === 0x0A) i++;
        out += '\n';
      } else if (code === 0x0B) out += '\n';
      else if (code === 0x0C) out += '\n\n';
      else if (code === 0x0A || code === 0x09 || code >= 0x20) out += rawStr[i];
    }
    return out.replace(/\n{4,}/g, '\n\n\n').trim();
  }

  function extractLegacyTextRuns(bytes) {
    const chunks = [];
    let cur = '';
    for (let i = 0; i + 1 < bytes.length; i += 2) {
      const ch = bytes[i] | (bytes[i + 1] << 8);
      const ok = (ch >= 0x20 && ch <= 0x7E) || (ch >= 0x1200 && ch <= 0x139F) || ch === 0x09 || ch === 0x0A || ch === 0x0D;
      if (ok) cur += (ch === 0x0D ? '\n' : String.fromCharCode(ch));
      else { if (cur.trim().length >= 5) chunks.push(cur.trim()); cur = ''; }
    }
    if (cur.trim().length >= 5) chunks.push(cur.trim());
    if (chunks.join('').length < 24) {
      const ac = [];
      let s = '';
      for (let i = 0; i < bytes.length; i++) {
        const b = bytes[i];
        if ((b >= 0x20 && b <= 0x7E) || b === 0x09 || b === 0x0A || b === 0x0D) s += (b === 0x0D ? '\n' : String.fromCharCode(b));
        else { if (s.trim().length >= 8) ac.push(s.trim()); s = ''; }
      }
      if (s.trim().length >= 8) ac.push(s.trim());
      if (ac.join('').length > chunks.join('').length) return ac.join('\n\n');
    }
    return chunks.join('\n');
  }

  function decodeRtfLite(bytes) {
    const src = decodeCp1252(bytes, 0, bytes.length);
    const skipWords = new Set(['fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'object', 'themedata', 'colorschememapping', 'datastore']);
    let out = '', i = 0, depth = 0, skipDepth = 0, ucSkip = 1;

    while (i < src.length) {
      const ch = src[i];
      if (ch === '{') {
        depth++;
        if (!skipDepth && src[i + 1] === '\\') {
          if (src[i + 2] === '*') skipDepth = depth;
          else {
            const m = src.slice(i + 2, i + 26).match(/^([a-zA-Z]+)/);
            if (m && skipWords.has(m[1])) skipDepth = depth;
          }
        }
        i++; continue;
      }
      if (ch === '}') { if (skipDepth && depth === skipDepth) skipDepth = 0; depth = Math.max(0, depth - 1); i++; continue; }
      if (skipDepth) { i++; continue; }
      if (ch === '\\') {
        i++; if (i >= src.length) break;
        const next = src[i];
        if (next === '\\' || next === '{' || next === '}') { out += next; i++; }
        else if (next === "'") {
          const hex = src.slice(i + 1, i + 3);
          if (/^[0-9a-fA-F]{2}$/.test(hex)) { const b = parseInt(hex, 16); out += String.fromCharCode(CP1252_MAP[b] || b); i += 3; }
          else i++;
        } else if (next === '~') { out += ' '; i++; }
        else {
          const wm = src.slice(i).match(/^([a-zA-Z]+)(-?\d+)? ?/);
          if (wm) {
            const word = wm[1], param = wm[2] !== undefined ? parseInt(wm[2], 10) : null;
            i += wm[0].length;
            if (word === 'par' || word === 'line' || word === 'row') out += '\n';
            else if (word === 'tab' || word === 'cell') out += '\t';
            else if (word === 'uc' && param !== null) ucSkip = Math.max(0, param);
            else if (word === 'u' && param !== null) {
              out += String.fromCharCode(param < 0 ? param + 65536 : param);
              if (ucSkip > 0 && i < src.length && src[i] !== '\\' && src[i] !== '{' && src[i] !== '}') i += ucSkip;
              else if (ucSkip > 0 && src.slice(i, i + 2) === "\\'") i += 4;
            }
          } else i++;
        }
        continue;
      }
      if (ch !== '\r' && ch !== '\n') out += ch;
      i++;
    }
    return out.replace(/\n{4,}/g, '\n\n\n').trim();
  }

  function parseHtmlAsDoc(text) {
    const doc = new DOMParser().parseFromString(text, 'text/html');
    doc.querySelectorAll('script, style, meta, link, head').forEach((el) => el.remove());
    return doc.body ? doc.body.innerHTML : '';
  }

  function parseClxPieceTable(wDoc, wView, tblBytes, ccpText) {
    const csw = wView.getUint16(32, true);
    const cslwOff = 34 + csw * 2;
    if (cslwOff + 2 > wDoc.length) return '';
    const cslw = wView.getUint16(cslwOff, true);
    const cbRgFcLcbOff = cslwOff + 2 + cslw * 4;
    if (cbRgFcLcbOff + 2 > wDoc.length) return '';
    const cbRgFcLcb = wView.getUint16(cbRgFcLcbOff, true);
    const clxPairOff = cbRgFcLcbOff + 2 + 33 * 8;
    if (cbRgFcLcb <= 33 || clxPairOff + 8 > wDoc.length) return '';

    const fcClx = wView.getUint32(clxPairOff, true);
    const lcbClx = wView.getUint32(clxPairOff + 4, true);
    if (lcbClx < 5 || fcClx + lcbClx > tblBytes.length) return '';

    const tView = new DataView(tblBytes.buffer, tblBytes.byteOffset, tblBytes.byteLength);
    let pos = fcClx;
    const endPos = fcClx + lcbClx;
    while (pos < endPos && tblBytes[pos] === 0x01) {
      if (pos + 3 > endPos) return '';
      pos += 3 + tView.getUint16(pos + 1, true);
    }
    if (pos + 5 > endPos || tblBytes[pos] !== 0x02) return '';

    const lcb = tView.getUint32(pos + 1, true);
    const plcStart = pos + 5;
    if (lcb < 16 || plcStart + lcb > endPos || ((lcb - 4) % 12) !== 0) return '';

    const n = (lcb - 4) / 12;
    const pcdBase = plcStart + (n + 1) * 4;
    let rawOut = '';

    for (let i = 0; i < n; i++) {
      const cpStart = tView.getUint32(plcStart + i * 4, true);
      const cpEnd = tView.getUint32(plcStart + (i + 1) * 4, true);
      if (cpEnd <= cpStart) continue;
      if (ccpText > 0 && rawOut.length >= ccpText) break;

      let charCount = cpEnd - cpStart;
      if (ccpText > 0 && rawOut.length + charCount > ccpText) charCount = ccpText - rawOut.length;

      const fcCompressed = tView.getUint32(pcdBase + i * 8 + 2, true);
      const isCompressed = (fcCompressed & 0x40000000) !== 0;
      const fcRaw = fcCompressed & 0x3FFFFFFF;

      if (isCompressed) {
        const byteOff = Math.floor(fcRaw / 2);
        if (byteOff < wDoc.length) rawOut += decodeCp1252(wDoc, byteOff, byteOff + charCount);
      } else if (fcRaw < wDoc.length) {
        rawOut += decodeUtf16Le(wDoc, fcRaw, fcRaw + charCount * 2);
      }
    }
    return cleanWordControlChars(rawOut);
  }

  function parseOle2DocBytes(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (bytes.length < 512) return null;

    const sectorShift = view.getUint16(30, true);
    const miniShift = view.getUint16(32, true);
    if (sectorShift !== 9 && sectorShift !== 12) return null;
    const sectorSize = 1 << sectorShift;
    const miniSize = 1 << ((miniShift >= 4 && miniShift <= 10) ? miniShift : 6);
    const ENDOFCHAIN = 0xFFFFFFFC;

    const firstDirSector = view.getUint32(48, true);
    const miniCutoff = view.getUint32(56, true) || 4096;
    const firstMiniFatSector = view.getUint32(60, true);
    const numMiniFatSectors = view.getUint32(64, true);
    const firstDifatSector = view.getUint32(68, true);
    const numDifatSectors = view.getUint32(72, true);

    const difat = [];
    for (let i = 0; i < 109; i++) {
      const sid = view.getUint32(76 + i * 4, true);
      if (sid < ENDOFCHAIN) difat.push(sid);
    }
    let nextDifat = firstDifatSector;
    const seenDifat = new Set();
    const entriesPerDifat = (sectorSize / 4) - 1;
    for (let d = 0; d < numDifatSectors && nextDifat < ENDOFCHAIN && !seenDifat.has(nextDifat); d++) {
      seenDifat.add(nextDifat);
      const off = (nextDifat + 1) * sectorSize;
      if (off + sectorSize > bytes.length) break;
      for (let j = 0; j < entriesPerDifat; j++) {
        const sid = view.getUint32(off + j * 4, true);
        if (sid < ENDOFCHAIN) difat.push(sid);
      }
      nextDifat = view.getUint32(off + entriesPerDifat * 4, true);
    }

    const fat = [];
    const intsPerSec = sectorSize / 4;
    for (let i = 0; i < difat.length; i++) {
      const off = (difat[i] + 1) * sectorSize;
      if (off + sectorSize > bytes.length) break;
      for (let j = 0; j < intsPerSec; j++) fat.push(view.getUint32(off + j * 4, true));
    }

    const readChain = (startSid, maxBytes) => {
      const chunks = [];
      let total = 0, sid = startSid;
      const visited = new Set();
      while (sid < ENDOFCHAIN && sid < fat.length && !visited.has(sid) && total < maxBytes) {
        visited.add(sid);
        const off = (sid + 1) * sectorSize;
        if (off + sectorSize > bytes.length) break;
        const take = Math.min(sectorSize, maxBytes - total);
        chunks.push(bytes.subarray(off, off + take));
        total += take;
        sid = fat[sid];
      }
      const out = new Uint8Array(total);
      let cursor = 0;
      for (let k = 0; k < chunks.length; k++) { out.set(chunks[k], cursor); cursor += chunks[k].length; }
      return out;
    };

    const dirBytes = readChain(firstDirSector, 4 * 1024 * 1024);
    const dirView = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
    const entries = {};
    let rootEntry = null;

    for (let off = 0; off + 128 <= dirBytes.length; off += 128) {
      const objType = dirBytes[off + 66];
      if (objType === 0) continue;
      const nameLen = dirView.getUint16(off + 64, true);
      if (nameLen < 2 || nameLen > 64) continue;
      const name = decodeUtf16Le(dirBytes, off, off + nameLen - 2).toLowerCase();
      const entry = { name, type: objType, startSid: dirView.getUint32(off + 116, true), size: dirView.getUint32(off + 120, true) };
      if (objType === 5 && !rootEntry) rootEntry = entry;
      if (objType === 2) entries[name] = entry;
    }

    const wDocEntry = entries.worddocument;
    if (!wDocEntry || wDocEntry.size < 64) return extractLegacyTextRuns(bytes);

    const miniStream = (rootEntry && rootEntry.startSid < ENDOFCHAIN && rootEntry.size > 0) ? readChain(rootEntry.startSid, rootEntry.size) : null;
    const miniFatRaw = (numMiniFatSectors > 0 && firstMiniFatSector < ENDOFCHAIN) ? readChain(firstMiniFatSector, numMiniFatSectors * sectorSize) : new Uint8Array(0);
    const miniFatView = new DataView(miniFatRaw.buffer, miniFatRaw.byteOffset, miniFatRaw.byteLength);
    const miniFat = [];
    for (let p = 0; p + 4 <= miniFatRaw.length; p += 4) miniFat.push(miniFatView.getUint32(p, true));

    const readStream = (entry) => {
      if (!entry) return null;
      if (entry.size < miniCutoff && miniStream && miniFat.length > 0) {
        const chunks = [];
        let total = 0, sid = entry.startSid;
        const visited = new Set();
        while (sid < ENDOFCHAIN && sid < miniFat.length && !visited.has(sid) && total < entry.size) {
          visited.add(sid);
          const off = sid * miniSize;
          if (off >= miniStream.length) break;
          const take = Math.min(miniSize, entry.size - total, miniStream.length - off);
          chunks.push(miniStream.subarray(off, off + take));
          total += take;
          sid = miniFat[sid];
        }
        const out = new Uint8Array(total);
        let c = 0;
        for (let k = 0; k < chunks.length; k++) { out.set(chunks[k], c); c += chunks[k].length; }
        return out;
      }
      return readChain(entry.startSid, entry.size);
    };

    const wDoc = readStream(wDocEntry);
    if (!wDoc || wDoc.length < 64) return extractLegacyTextRuns(bytes);

    const wView = new DataView(wDoc.buffer, wDoc.byteOffset, wDoc.byteLength);
    const wIdent = wView.getUint16(0, true);
    const flags = wView.getUint16(10, true);
    if ((flags & 0x0100) !== 0) throw new Error('Password-protected .doc files cannot be opened offline.');

    if (wIdent === 0xA5EC) {
      const tblBytes = readStream(entries[(flags & 0x0200) ? '1table' : '0table']);
      const csw = wView.getUint16(32, true);
      const fibRgLwOff = 34 + csw * 2 + 2;
      const ccpText = (fibRgLwOff + 16 <= wDoc.length) ? wView.getUint32(fibRgLwOff + 12, true) : 0;
      if (tblBytes && tblBytes.length > 0) {
        const pieceText = parseClxPieceTable(wDoc, wView, tblBytes, ccpText);
        if (pieceText && pieceText.length > 0) return pieceText;
      }
    }

    if (wIdent === 0xA5DC) {
      const fcMin = wView.getUint32(24, true);
      const fcMac = wView.getUint32(28, true);
      if (fcMac > fcMin && fcMac <= wDoc.length) {
        const tStr = cleanWordControlChars(decodeCp1252(wDoc, fcMin, fcMac));
        if (tStr.length > 0) return tStr;
      }
    }

    return extractLegacyTextRuns(wDoc);
  }

  function decodeLegacyDocFile(bytes) {
    if (isZipDocxMagic(bytes)) return { mode: 'docx' };
    if (isOle2Magic(bytes)) return { mode: 'text', text: parseOle2DocBytes(bytes) || '' };
    const head = decodeCp1252(bytes, 0, Math.min(bytes.length, 64)).trim().toLowerCase();
    if (head.startsWith('{\\rtf')) return { mode: 'text', text: decodeRtfLite(bytes) };
    if (head.startsWith('<!doctype html') || head.startsWith('<html') || head.startsWith('<meta') || head.startsWith('<?xml')) {
      return { mode: 'html', html: parseHtmlAsDoc(new TextDecoder('utf-8').decode(bytes)) };
    }
    return { mode: 'text', text: extractLegacyTextRuns(bytes) };
  }
    // =========================================================================
  // Document Open / Save / Export / Share Workflows
  // =========================================================================

  async function openExternalDocument(fileMeta) {
    if (!fileMeta || !fileMeta.uri) return;
    global.MicahApp.showLoading('Opening document...', fileMeta.name || '', 10);
    try {
      const { meta, bytes } = await global.MicahBridge.file.readFileBytes(fileMeta.uri, (pct) => {
        global.MicahApp.updateLoading(`Reading ${fileMeta.name || 'file'}...`, Math.round(pct * 0.55));
      });

      const ext = String(meta.extension || fileMeta.extension || '').toLowerCase();
      if ($('word-doc-title')) $('word-doc-title').value = meta.name || fileMeta.name || 'Document.docx';

      currentFileUri = meta.uri || fileMeta.uri;
      currentFileExt = ext || 'docx';
      currentCanWrite = Boolean(meta.canWrite);
      resetLayoutState();
      resetHeaderFooterState();
      applyLayoutToPaper();
      applyHeaderFooterToPaper();

      let openedMessage = `Opened ${meta.name || fileMeta.name}`;

      if (ext === 'docx' || isZipDocxMagic(bytes)) {
        clearExactDocxState();
        rawDocxBytes = bytes;
        editContentLoaded = false;
        currentFileExt = 'docx';

        global.MicahApp.updateLoading('Rendering Exact Original Layout...', 78);
        await yieldFrame();
        try {
          await renderExactDocxLayout(bytes);
          openedMessage = `Opened ${meta.name || fileMeta.name} (Exact Layout)`;
        } catch (previewErr) {
          console.warn('Exact layout fallback to Mammoth edit mode:', previewErr);
          rawDocxBytes = bytes;
          await loadDocxIntoQuillForEdit();
          isExactDocxMode = false;
          updateExactBannerUI();
        }
      } else if (ext === 'doc' || isOle2Magic(bytes)) {
        clearExactDocxState();
        global.MicahApp.updateLoading('Recovering legacy .DOC content...', 80);
        await yieldFrame();
        const recovered = decodeLegacyDocFile(bytes);
        quill.setContents([]);
        if (recovered.mode === 'html' && recovered.html) quill.clipboard.dangerouslyPasteHTML(recovered.html);
        else quill.setText(recovered.text || '');
        currentFileExt = 'doc';
        openedMessage = 'Opened legacy .doc (text recovered) — Save creates .docx';
      } else {
        clearExactDocxState();
        quill.setText(new TextDecoder('utf-8').decode(bytes).replace(/^\uFEFF/, ''));
      }

      quill.history.clear();
      isDirty = false;
      setAutosaveStatus('Opened', 'var(--neon-lime)');
      if (!isExactDocxMode && paginationCtrl) paginationCtrl.scheduleRecompute(80);
      if (proUICtrl) proUICtrl.refreshFootnotesPreview();
      updateStatusBar();
      global.MicahApp.hideLoading();
      global.MicahApp.toast(openedMessage, 'success', ext === 'doc' ? 3600 : 2200);
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Word open failed:', err);
      global.MicahApp.toast(err.message || 'Unable to open document', 'error', 4000);
    }
  }

  async function pickAndOpenDocument() {
    closeFileModal();
    try {
      const picked = await global.MicahBridge.file.openFilePicker([
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        'application/msword',
        'application/rtf',
        'text/rtf',
        'text/plain'
      ]);
      if (!picked || picked.cancelled) return;
      await openExternalDocument(picked);
    } catch (err) {
      global.MicahApp.toast(err.message || 'File picker failed', 'error');
    }
  }

  async function saveDocument(forceSaveAs = false) {
    closeFileModal();
    const titleEl = $('word-doc-title');
    const desiredName = ensureDocxFileName(titleEl ? titleEl.value : 'Untitled.docx');
    const mimeDocx = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

    try {
      let targetUri = (!forceSaveAs && currentFileUri && currentCanWrite && currentFileExt === 'docx') ? currentFileUri : '';
      let finalName = desiredName;

      if (!targetUri) {
        const created = await global.MicahBridge.file.createDocumentPicker(desiredName, mimeDocx);
        if (!created || created.cancelled) return;
        targetUri = created.uri;
        finalName = created.name || desiredName;
      }

      global.MicahApp.showLoading('Generating .DOCX...', finalName, 25);
      await yieldFrame();
      const docxBytes = await buildRealDocxBytes();
      global.MicahApp.updateLoading('Writing file...', 65);

      const saved = await global.MicahBridge.file.writeFileBytes(docxBytes, {
        targetUri,
        fileName: finalName,
        mimeType: mimeDocx,
        addToRecent: true,
        onProgress: (p) => global.MicahApp.updateLoading('Writing file...', p)
      });

      currentFileUri = saved.uri;
      currentFileExt = 'docx';
      currentCanWrite = true;
      if (titleEl && saved.name) titleEl.value = saved.name;
      isDirty = false;
      setAutosaveStatus('Saved', 'var(--neon-lime)');
      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Saved ${saved.name || finalName}`, 'success');
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('DOCX save failed:', err);
      global.MicahApp.toast(err.message || 'Save failed', 'error', 4000);
    }
  }

  async function exportAsTxt() {
    closeFileModal();
    const base = String($('word-doc-title') ? $('word-doc-title').value : 'Untitled').replace(/\.[^.]+$/, '');
    const fileName = `${base}.txt`;
    try {
      const created = await global.MicahBridge.file.createDocumentPicker(fileName, 'text/plain');
      if (!created || created.cancelled) return;
      global.MicahApp.showLoading('Exporting .TXT...');
      const plain = isExactDocxMode ? ($('word-exact-host') ? $('word-exact-host').innerText : '') : quill.getText();
      await global.MicahBridge.file.writeFileBytes(plain, {
        targetUri: created.uri,
        fileName: created.name || fileName,
        mimeType: 'text/plain',
        addToRecent: true
      });
      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Exported ${created.name || fileName}`, 'success');
    } catch (err) {
      global.MicahApp.hideLoading();
      global.MicahApp.toast(err.message || 'TXT export failed', 'error');
    }
  }

  async function exportAsPdfPrint() {
    closeFileModal();
    const jobName = sanitizeDocTitle($('word-doc-title') ? $('word-doc-title').value : 'MICAH_Document', 'pdf').replace(/\.[^.]+$/, '');
    try {
      await global.MicahBridge.pdf.printCurrentWebView(jobName);
    } catch (err) {
      console.error('Print/PDF failed:', err);
      global.MicahApp.toast(err.message || 'Print / Save as PDF unavailable', 'error');
    }
  }

  async function shareAsDocx() {
    closeFileModal();
    const fileName = ensureDocxFileName($('word-doc-title') ? $('word-doc-title').value : 'Untitled.docx');
    const mimeDocx = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    try {
      global.MicahApp.showLoading('Building .DOCX for Share...', fileName);
      await yieldFrame();
      const bytes = await buildRealDocxBytes();
      await global.MicahBridge.file.shareBytes(bytes, { fileName, mimeType: mimeDocx });
      global.MicahApp.hideLoading();
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Share DOCX failed:', err);
      global.MicahApp.toast(err.message || 'Share failed', 'error');
    }
  }

  async function createNewBlankDoc() {
    closeFileModal();
    if (isDirty) {
      const ok = await global.MicahApp.confirm({
        title: 'New Document',
        message: 'Start a fresh blank document? Current edits are preserved in local draft until overwritten.'
      });
      if (!ok) return;
    }
    currentFileUri = '';
    currentFileExt = 'docx';
    currentCanWrite = false;
    applyTemplate('blank_doc');
    setAutosaveStatus('New', 'var(--electric-cyan)');
  }

  function openFileModal() { if ($('word-file-modal')) $('word-file-modal').classList.remove('hidden'); }
  function closeFileModal() { if ($('word-file-modal')) $('word-file-modal').classList.add('hidden'); }

  // =========================================================================
  // Event Wiring & Studio Lifecycle (mount / unmount / onBack)
  // =========================================================================

  function wireUIEvents() {
    $('word-btn-back').addEventListener('click', () => global.MicahApp.closeActiveModule(false));
    $('word-doc-title').addEventListener('change', scheduleAutosave);
    $('word-btn-undo').addEventListener('click', () => !isExactDocxMode && quill && quill.history.undo());
    $('word-btn-redo').addEventListener('click', () => !isExactDocxMode && quill && quill.history.redo());
    $('word-btn-find-toggle').addEventListener('click', () => toggleFindBar());
    $('word-btn-file-menu').addEventListener('click', openFileModal);

    if ($('word-exact-toggle-btn')) {
      $('word-exact-toggle-btn').addEventListener('click', () => {
        if (isExactDocxMode) enterEditModeFromExact();
        else showExactDocxMode();
      });
    }

    if ($('word-btn-hf')) $('word-btn-hf').addEventListener('click', openHeaderFooterModal);
    if ($('word-ins-hf')) $('word-ins-hf').addEventListener('click', openHeaderFooterModal);
    if ($('word-paper-header')) $('word-paper-header').addEventListener('click', openHeaderFooterModal);
    if ($('word-paper-footer')) $('word-paper-footer').addEventListener('click', openHeaderFooterModal);
    if ($('word-hf-close')) $('word-hf-close').addEventListener('click', closeHeaderFooterModal);
    if ($('word-hf-apply')) $('word-hf-apply').addEventListener('click', applyHeaderFooterFromModal);
    if ($('word-hf-clear')) {
      $('word-hf-clear').addEventListener('click', () => {
        resetHeaderFooterState();
        applyHeaderFooterToPaper();
        scheduleAutosave();
        closeHeaderFooterModal();
      });
    }
    if ($('word-hf-modal')) {
      $('word-hf-modal').addEventListener('click', (e) => { if (e.target === $('word-hf-modal')) closeHeaderFooterModal(); });
    }
    if ($('word-tbl-style')) {
      $('word-tbl-style').addEventListener('change', (e) => {
        layoutState.tableStyle = e.target.value || 'blue';
        applyLayoutToPaper();
        scheduleAutosave();
      });
    }

    rootEl.querySelector('.word-ribbon-tabs').addEventListener('click', (e) => {
      const tab = e.target.closest('.ribbon-tab[data-ribbon-tab]');
      if (tab) switchRibbonTab(tab.getAttribute('data-ribbon-tab'));
    });

    rootEl.querySelectorAll('.rib-btn').forEach((btn) => {
      btn.addEventListener('mousedown', (e) => e.preventDefault());
    });

    $('word-fmt-header').addEventListener('change', (e) => {
      const val = e.target.value ? parseInt(e.target.value, 10) : false;
      restoreFocusAndApply(() => quill.format('header', val, 'user'));
    });
    $('word-fmt-font').addEventListener('change', (e) => {
      if (fontsCtrl) fontsCtrl.applyFont(e.target.value);
      else applyInlineFormatSafe('font', e.target.value || false);
    });
    $('word-fmt-size').addEventListener('change', (e) => {
      if (fontsCtrl) fontsCtrl.applySize(e.target.value);
      else applyInlineFormatSafe('size', e.target.value || false);
    });

    rootEl.querySelectorAll('.rib-btn[data-fmt]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const key = btn.getAttribute('data-fmt');
        const sel = getSafeSelection();
        const cur = quill.getFormat(sel.index, sel.length);
        if (key === 'blockquote') {
          restoreFocusAndApply(() => quill.format('blockquote', !cur.blockquote, 'user'));
        } else {
          applyInlineFormatSafe(key, !cur[key]);
        }
      });
    });

    rootEl.querySelectorAll('.rib-btn[data-script]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const val = btn.getAttribute('data-script');
        const sel = getSafeSelection();
        const cur = quill.getFormat(sel.index, sel.length);
        applyInlineFormatSafe('script', cur.script === val ? false : val);
      });
    });

    $('word-fmt-color').addEventListener('change', (e) => applyInlineFormatSafe('color', e.target.value));
    $('word-fmt-bg').addEventListener('change', (e) => applyInlineFormatSafe('background', e.target.value));
    $('word-btn-clear-bg').addEventListener('click', () => applyInlineFormatSafe('background', false));

    rootEl.querySelectorAll('.rib-btn[data-align]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const val = btn.getAttribute('data-align');
        restoreFocusAndApply(() => quill.format('align', val || false, 'user'));
      });
    });

    rootEl.querySelectorAll('.rib-btn[data-list]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const val = btn.getAttribute('data-list');
        restoreFocusAndApply((sel) => {
          const cur = quill.getFormat(sel.index, sel.length);
          quill.format('list', cur.list === val ? false : val, 'user');
        });
      });
    });

    rootEl.querySelectorAll('.rib-btn[data-indent]').forEach((btn) => {
      btn.addEventListener('click', () => {
        restoreFocusAndApply(() => quill.format('indent', btn.getAttribute('data-indent'), 'user'));
      });
    });

    $('word-btn-clear-fmt').addEventListener('click', () => {
      restoreFocusAndApply((sel) => quill.removeFormat(sel.index, Math.max(1, sel.length), 'user'));
    });

    $('word-ins-image').addEventListener('click', insertGalleryImage);
    $('word-ins-table').addEventListener('click', insertNewTable);
    $('word-tbl-add-row').addEventListener('click', () => runTableAction('insertRowBelow'));
    $('word-tbl-add-col').addEventListener('click', () => runTableAction('insertColumnRight'));
    $('word-tbl-del-row').addEventListener('click', () => runTableAction('deleteRow'));
    $('word-tbl-del-col').addEventListener('click', () => runTableAction('deleteColumn'));
    $('word-tbl-del-all').addEventListener('click', () => runTableAction('deleteTable'));
    $('word-ins-link').addEventListener('click', insertOrEditLink);
    $('word-ins-hr').addEventListener('click', insertDividerRule);
    $('word-ins-date').addEventListener('click', insertCurrentDate);

    $('word-lay-size').addEventListener('change', (e) => { layoutState.size = e.target.value; applyLayoutToPaper(); scheduleAutosave(); });
    $('word-lay-orient').addEventListener('change', (e) => { layoutState.orient = e.target.value; applyLayoutToPaper(); scheduleAutosave(); });
    $('word-lay-margin').addEventListener('change', (e) => { layoutState.margin = e.target.value; applyLayoutToPaper(); scheduleAutosave(); });
    $('word-lay-spacing').addEventListener('change', (e) => { layoutState.spacing = e.target.value; applyLayoutToPaper(); scheduleAutosave(); });

    $('word-view-zoom-out').addEventListener('click', () => applyViewZoom(viewZoom - 0.1));
    $('word-view-zoom-in').addEventListener('click', () => applyViewZoom(viewZoom + 0.1));
    $('word-view-zoom-reset').addEventListener('click', () => applyViewZoom(1.0));
    $('word-view-mode').addEventListener('click', toggleViewMode);
    $('word-view-dark-paper').addEventListener('click', toggleDarkPaper);
    $('word-view-open-find').addEventListener('click', () => toggleFindBar(true));

    $('word-find-input').addEventListener('input', () => runFindSearch(true));
    $('word-find-input').addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); jumpFindMatch(e.shiftKey ? -1 : 1); }
    });
    $('word-find-prev').addEventListener('click', () => jumpFindMatch(-1));
    $('word-find-next').addEventListener('click', () => jumpFindMatch(1));
    $('word-find-close').addEventListener('click', () => toggleFindBar(false));
    $('word-btn-replace-one').addEventListener('click', replaceCurrentMatch);
    $('word-btn-replace-all').addEventListener('click', replaceAllMatches);

    $('word-file-close').addEventListener('click', closeFileModal);
    $('word-file-modal').addEventListener('click', (e) => { if (e.target === $('word-file-modal')) closeFileModal(); });
    $('word-act-new').addEventListener('click', createNewBlankDoc);
    $('word-act-open').addEventListener('click', pickAndOpenDocument);
    $('word-act-save').addEventListener('click', () => saveDocument(false));
    $('word-act-saveas').addEventListener('click', () => saveDocument(true));
    $('word-act-export-pdf').addEventListener('click', exportAsPdfPrint);
    $('word-act-export-txt').addEventListener('click', exportAsTxt);
    $('word-act-share-docx').addEventListener('click', shareAsDocx);
  }

  async function restoreWordDraft(id) {
    try {
      const res = await global.MicahBridge.file.loadDraft('word', id);
      if (!res || !res.exists || !res.content) return false;
      const parsed = JSON.parse(res.content);
      clearExactDocxState();
      if (parsed.title && $('word-doc-title')) $('word-doc-title').value = parsed.title;
      currentFileUri = parsed.currentFileUri || '';
      currentFileExt = parsed.currentFileExt || 'docx';
      resetLayoutState();
      if (parsed.layout) layoutState = { ...layoutState, ...parsed.layout };
      if (parsed.headerFooter) headerFooterState = { ...headerFooterState, ...parsed.headerFooter };
      else resetHeaderFooterState();
      applyLayoutToPaper();
      applyHeaderFooterToPaper();
      if (parsed.delta) quill.setContents(parsed.delta);
      quill.history.clear();
      isDirty = false;
      setAutosaveStatus('Restored', 'var(--neon-lime)');
      if (paginationCtrl) paginationCtrl.scheduleRecompute(80);
      if (proUICtrl) proUICtrl.refreshFootnotesPreview();
      updateStatusBar();
      return true;
    } catch (err) {
      console.warn('Could not restore Word draft:', err);
      return false;
    }
  }

  global.MicahApp.registerModule('word', {
    async mount(containerEl, options = {}) {
      rootEl = containerEl;
      currentFileUri = '';
      currentFileExt = 'docx';
      currentCanWrite = false;
      draftId = options.resumeDraftId || 'word_active';
      isDirty = false;
      viewZoom = 1.0;
      isPageView = false;
      isDarkPaper = false;
      resetLayoutState();
      resetHeaderFooterState();
      pageStats = { currentPage: 1, totalPages: 1, lightweightMode: false, pagedVisualEnabled: true };
      findMatches = [];
      activeMatchIdx = -1;
      rawDocxBytes = null;
      isExactDocxMode = false;
      editContentLoaded = true;

      const mods = await ensureWordSubmodules();

      injectOfficeFontsAndProCssOnce();
      injectWordProContainers();
      registerQuillExtensionsOnce();

      const mountNode = $('word-quill-editor');
      quill = new global.Quill(mountNode, {
        theme: 'snow',
        placeholder: 'Start writing in English or አማርኛ...',
        modules: {
          toolbar: false,
          table: true,
          history: { delay: 600, maxStack: 200, userOnly: true }
        }
      });

            // Initialize modular sub-controllers cleanly after Quill mounts
      if (mods.fonts && typeof mods.fonts.createController === 'function') {
        fontsCtrl = mods.fonts.createController({
          rootEl,
          resolveAssetUrl,
          getQuill: () => quill,
          getSafeSelection,
          setLastSelection: (sel) => { lastSelection = sel; },
          isExactDocxMode: () => isExactDocxMode,
          enterEditMode: enterEditModeFromExact,
          scheduleAutosave,
          syncToolbarState
        });
        fontsCtrl.mountUI();
      }

      if (mods.pagination && typeof mods.pagination.createController === 'function') {
        paginationCtrl = mods.pagination.createController({
          rootEl,
          getQuill: () => quill,
          getLayoutState: () => layoutState,
          getHeaderFooterState: () => headerFooterState,
          isExactDocxMode: () => isExactDocxMode,
          enterEditMode: enterEditModeFromExact,
          getSafeSelection,
          onPageStatsChanged: (st) => {
            pageStats = st;
            updateStatusBar();
          }
        });
        paginationCtrl.mountUI();
      }

      if (mods.proUI && typeof mods.proUI.createController === 'function') {
        proUICtrl = mods.proUI.createController({
          rootEl,
          getQuill: () => quill,
          getLayoutState: () => layoutState,
          getSafeSelection,
          isExactDocxMode: () => isExactDocxMode,
          enterEditMode: enterEditModeFromExact,
          scheduleAutosave,
          onLayoutOrContentChanged: () => { if (paginationCtrl) paginationCtrl.scheduleRecompute(60); },
          openFontPicker: (anchorEl) => { if (fontsCtrl) fontsCtrl.openPopover('font', anchorEl); },
          stepFontSize: (delta) => { if (fontsCtrl) fontsCtrl.stepSize(delta); }
        });
        proUICtrl.mountUI();
      }

      if (global.MicahI18n) {
        global.MicahI18n.applyToDOM(rootEl);
      }

      quill.on('selection-change', (range) => {
        if (range) {
          lastSelection = range;
          if (fontsCtrl) fontsCtrl.syncFromSelection(range);
          syncToolbarState();
        }
        if (proUICtrl) proUICtrl.onSelectionChange(range);
      });

      quill.on('text-change', (delta, oldDelta, source) => {
        if (fontsCtrl) fontsCtrl.handleTextChange(delta, source);
        updateStatusBar();
        if (source === 'user') scheduleAutosave();
        if (paginationCtrl) paginationCtrl.scheduleRecompute(120);
        if (proUICtrl) proUICtrl.onTextChange();

        const bar = $('word-find-bar');
        if (bar && !bar.classList.contains('hidden')) {
          if (findRefreshTimer) clearTimeout(findRefreshTimer);
          findRefreshTimer = setTimeout(() => runFindSearch(false), 180);
        }
      });

      wireUIEvents();
      applyLayoutToPaper();
      applyHeaderFooterToPaper();

      resizeListener = () => {
        if (isExactDocxMode) computeAndApplyExactZoom();
        else if (paginationCtrl) {
          paginationCtrl.updateRuler();
          paginationCtrl.scheduleRecompute(120);
        }
      };
      global.addEventListener('resize', resizeListener);

      if (options.openFile) {
        await openExternalDocument(options.openFile);
      } else if (options.importPlainText) {
        clearExactDocxState();
        if ($('word-doc-title')) $('word-doc-title').value = ensureDocxFileName(options.importPlainText.title || 'OCR_Document.docx');
        quill.setText(options.importPlainText.text || '');
        quill.history.clear();
        scheduleAutosave();
        if (paginationCtrl) paginationCtrl.scheduleRecompute(60);
        updateStatusBar();
      } else if (options.resumeDraftId) {
        await restoreWordDraft(options.resumeDraftId);
      } else if (options.templateId) {
        applyTemplate(options.templateId);
      } else {
        applyTemplate('blank_doc');
      }
    },

    async unmount() {
      closeHeaderFooterModal();
      if (fontsCtrl) { fontsCtrl.destroy(); fontsCtrl = null; }
      if (paginationCtrl) { paginationCtrl.destroy(); paginationCtrl = null; }
      if (proUICtrl) { proUICtrl.destroy(); proUICtrl = null; }
      if (resizeListener) { global.removeEventListener('resize', resizeListener); resizeListener = null; }
      if (autosaveTimer) { clearTimeout(autosaveTimer); autosaveTimer = null; }
      if (findRefreshTimer) { clearTimeout(findRefreshTimer); findRefreshTimer = null; }
      if (isDirty) await persistDraftNow();
      clearExactDocxState();
      quill = null;
      rootEl = null;
    },

    onAppPause() {
      if (isDirty) persistDraftNow();
    },

    hasUnsavedChanges() {
      return isDirty;
    },

    onBack() {
      if (fontsCtrl && fontsCtrl.isPopoverOpen()) { fontsCtrl.closePopover(); return true; }
      if (paginationCtrl && paginationCtrl.isSectionModalOpen()) { paginationCtrl.closeSectionModal(); return true; }
      if (proUICtrl && proUICtrl.handleBack()) return true;
      if ($('word-hf-modal') && !$('word-hf-modal').classList.contains('hidden')) { closeHeaderFooterModal(); return true; }
      if ($('word-file-modal') && !$('word-file-modal').classList.contains('hidden')) { closeFileModal(); return true; }
      if ($('word-find-bar') && !$('word-find-bar').classList.contains('hidden')) { toggleFindBar(false); return true; }
      return false;
    }
  });
})(window);

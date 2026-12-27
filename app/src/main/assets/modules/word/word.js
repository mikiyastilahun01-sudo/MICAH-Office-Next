/**
 * MICAH Office Next — Word / DOCX Studio Module
 * Powered by Quill 2.0.2 (rich editing + native tables), Mammoth.js (.docx import),
 * and docx.js (real OOXML .docx generation with styles, tables, images & page layout).
 */
(function (global) {
  'use strict';

  // Register Word Studio bilingual strings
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
        'word.actOpen': 'Open .DOCX / .TXT',
        'word.actSaveAsDocx': 'Save As .DOCX',
        'word.actExportPdf': 'Export / Print PDF',
        'word.actExportTxt': 'Export .TXT',
        'word.actShareDocx': 'Share as .DOCX'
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
        'word.actOpen': '.DOCX / .TXT ክፈት',
        'word.actSaveAsDocx': 'እንደ .DOCX አስቀምጥ',
        'word.actExportPdf': 'ወደ PDF ላክ / ፕሪንት',
        'word.actExportTxt': 'እንደ .TXT አስቀምጥ',
        'word.actShareDocx': 'እንደ .DOCX አጋራ'
      }
    );
  }

  let quillRegistered = false;
  let rootEl = null;
  let quill = null;
  let lastSelection = { index: 0, length: 0 };

  let currentFileUri = '';
  let currentFileExt = 'docx';
  let currentCanWrite = false;
  let draftId = 'word_active';
  let isDirty = false;
  let autosaveTimer = null;

  // Layout & View State
  let layoutState = {
    size: 'a4',
    orient: 'portrait',
    margin: 'normal',
    spacing: '1.5'
  };
  let viewZoom = 1.0;
  let isPageView = false;
  let isDarkPaper = false;

  // Find & Replace State
  let findMatches = []; // [{ index, length }]
  let activeMatchIdx = -1;
  let findRefreshTimer = null;

  const $ = (id) => (rootEl ? rootEl.querySelector(`#${id}`) : null);

  function registerQuillExtensionsOnce() {
    if (quillRegistered || !global.Quill) return;
    const Quill = global.Quill;

    // Register custom font whitelist with offline NotoSansEthiopic
    const Font = Quill.import('formats/font');
    Font.whitelist = ['ethiopic', 'sans-serif', 'serif', 'monospace'];
    Quill.register(Font, true);

    // Register inline pixel font sizes
    const Size = Quill.import('attributors/style/size');
    Size.whitelist = ['11px', '12px', '14px', '16px', '18px', '22px', '28px', '36px'];
    Quill.register(Size, true);

    // Register horizontal rule (<hr>) block embed blot
    const BlockEmbed = Quill.import('blots/block/embed');
    class DividerBlot extends BlockEmbed {
      static create() {
        return super.create();
      }
    }
    DividerBlot.blotName = 'divider';
    DividerBlot.tagName = 'hr';
    Quill.register(DividerBlot, true);

    quillRegistered = true;
  }

  function sanitizeDocTitle(raw, defaultExt = 'docx') {
    let name = String(raw || '').replace(/[\\/:*?"<>|]/g, '_').trim();
    if (!name) name = `Untitled.${defaultExt}`;
    if (!/\.[a-z0-9]{2,5}$/i.test(name)) {
      name += `.${defaultExt}`;
    }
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
    if (!quill) return;
    const text = quill.getText().trim();
    const words = text ? text.split(/\s+/).length : 0;
    const chars = text.length;

    const countsEl = $('word-stat-counts');
    if (countsEl) {
      countsEl.textContent = `${words} words • ${chars} chars`;
    }

    const pageEl = $('word-stat-pageinfo');
    if (pageEl) {
      const sz = layoutState.size.toUpperCase();
      const ori = layoutState.orient === 'landscape' ? 'Landscape' : 'Portrait';
      pageEl.textContent = `${sz} • ${ori} • ${Math.round(viewZoom * 100)}%`;
    }
  }

  function scheduleAutosave() {
    isDirty = true;
    setAutosaveStatus('Saving...', 'var(--electric-cyan)');
    if (autosaveTimer) clearTimeout(autosaveTimer);
    autosaveTimer = setTimeout(() => {
      persistDraftNow();
    }, 1000);
  }

  async function persistDraftNow() {
    if (!quill) return;
    const titleEl = $('word-doc-title');
    const payload = {
      title: titleEl ? titleEl.value : 'Untitled.docx',
      currentFileUri,
      currentFileExt,
      layout: layoutState,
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
  // Built-In Pro Document Templates
  // =========================================================================

  function applyTemplate(templateId) {
    if (!quill) return;
    const titleEl = $('word-doc-title');

    if (templateId === 'resume_cv') {
      if (titleEl) titleEl.value = 'Professional_CV.docx';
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
          <li>Designed structured questionnaires and validated field datasets with zero missing records.</li>
          <li>Prepared executive reports and visual presentations for stakeholders.</li>
        </ul>
      `);
    } else if (templateId === 'project_report') {
      if (titleEl) titleEl.value = 'Project_Report.docx';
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

    quill.history.clear();
    isDirty = false;
    updateStatusBar();
  }

  // =========================================================================
  // Ribbon UI Sync & Rich Formatting Actions
  // =========================================================================

  function getSafeSelection() {
    if (!quill) return { index: 0, length: 0 };
    const sel = quill.getSelection();
    if (sel) {
      lastSelection = sel;
      return sel;
    }
    const maxIdx = Math.max(0, quill.getLength() - 1);
    return {
      index: Math.min(lastSelection.index || 0, maxIdx),
      length: Math.min(lastSelection.length || 0, maxIdx - Math.min(lastSelection.index || 0, maxIdx))
    };
  }

  function restoreFocusAndApply(fn) {
    if (!quill) return;
    const sel = getSafeSelection();
    quill.focus();
    quill.setSelection(sel.index, sel.length, 'silent');
    fn(sel);
    syncToolbarState();
  }

  function syncToolbarState() {
    if (!quill || !rootEl) return;
    const sel = getSafeSelection();
    const fmt = quill.getFormat(sel.index, sel.length);

    const hdrSel = $('word-fmt-header');
    if (hdrSel) hdrSel.value = fmt.header ? String(fmt.header) : '';

    const fontSel = $('word-fmt-font');
    if (fontSel) fontSel.value = fmt.font || 'ethiopic';

    const sizeSel = $('word-fmt-size');
    if (sizeSel) sizeSel.value = fmt.size || '14px';

    rootEl.querySelectorAll('.rib-btn[data-fmt]').forEach((btn) => {
      const key = btn.getAttribute('data-fmt');
      btn.classList.toggle('active', Boolean(fmt[key]));
    });

    rootEl.querySelectorAll('.rib-btn[data-script]').forEach((btn) => {
      const val = btn.getAttribute('data-script');
      btn.classList.toggle('active', fmt.script === val);
    });

    rootEl.querySelectorAll('.rib-btn[data-align]').forEach((btn) => {
      const val = btn.getAttribute('data-align');
      const currentAlign = fmt.align || '';
      btn.classList.toggle('active', currentAlign === val);
    });

    rootEl.querySelectorAll('.rib-btn[data-list]').forEach((btn) => {
      const val = btn.getAttribute('data-list');
      btn.classList.toggle('active', fmt.list === val);
    });
  }

  function switchRibbonTab(tabName) {
    if (!rootEl) return;
    rootEl.querySelectorAll('.ribbon-tab').forEach((t) => {
      t.classList.toggle('active', t.getAttribute('data-ribbon-tab') === tabName);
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
      'margin-normal', 'margin-narrow', 'margin-wide'
    );
    sheet.classList.add(
      `size-${layoutState.size}`,
      `orient-${layoutState.orient}`,
      `margin-${layoutState.margin}`
    );
    sheet.style.setProperty('--word-line-height', layoutState.spacing);

    if ($('word-lay-size')) $('word-lay-size').value = layoutState.size;
    if ($('word-lay-orient')) $('word-lay-orient').value = layoutState.orient;
    if ($('word-lay-margin')) $('word-lay-margin').value = layoutState.margin;
    if ($('word-lay-spacing')) $('word-lay-spacing').value = layoutState.spacing;

    updateStatusBar();
    refreshSearchHighlightsOverlay();
  }

  function applyViewZoom(nextZoom) {
    viewZoom = Math.max(0.5, Math.min(2.0, Math.round(nextZoom * 100) / 100));
    const zoomWrap = $('word-paper-zoom');
    const lbl = $('word-view-zoom-label');
    if (zoomWrap) {
      zoomWrap.style.transform = viewZoom === 1 ? '' : `scale(${viewZoom})`;
    }
    if (lbl) {
      lbl.textContent = `${Math.round(viewZoom * 100)}%`;
    }
    updateStatusBar();
    refreshSearchHighlightsOverlay();
  }

  function toggleViewMode() {
    isPageView = !isPageView;
    const viewport = $('word-viewport');
    const btn = $('word-view-mode');
    if (viewport) {
      viewport.classList.toggle('mode-page', isPageView);
      viewport.classList.toggle('mode-reflow', !isPageView);
    }
    if (btn) {
      const key = isPageView ? 'word.printPageView' : 'word.mobileReflow';
      btn.textContent = global.MicahI18n ? global.MicahI18n.t(key) : (isPageView ? 'Print Page View' : 'Mobile Reflow');
    }
    if (isPageView && viewport) {
      const sheet = $('word-paper-sheet');
      const availW = viewport.clientWidth - 24;
      const targetW = sheet ? sheet.offsetWidth : 794;
      if (availW > 0 && targetW > availW) {
        applyViewZoom(availW / targetW);
      }
    } else {
      applyViewZoom(1.0);
    }
  }

  function toggleDarkPaper() {
    isDarkPaper = !isDarkPaper;
    const sheet = $('word-paper-sheet');
    const btn = $('word-view-dark-paper');
    if (sheet) sheet.classList.toggle('dark-paper', isDarkPaper);
    if (btn) btn.classList.toggle('active', isDarkPaper);
  }
  // =========================================================================
  // Insert Actions (Image, Table, Link, Divider, Date)
  // =========================================================================

  async function insertGalleryImage() {
    try {
      const res = await global.MicahBridge.file.pickImageFromGallery(1400);
      if (!res || res.cancelled || !res.dataUrl) return;
      restoreFocusAndApply((sel) => {
        quill.insertEmbed(sel.index, 'image', res.dataUrl, 'user');
        quill.insertText(sel.index + 1, '\n', 'user');
        quill.setSelection(sel.index + 2, 0, 'silent');
      });
      global.MicahApp.toast('Image inserted', 'success', 1600);
    } catch (err) {
      console.error('Insert image failed:', err);
      global.MicahApp.toast(err.message || 'Unable to insert image', 'error');
    }
  }

  async function insertNewTable() {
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
      if (tableMod && typeof tableMod.insertTable === 'function') {
        tableMod.insertTable(rows, cols);
      } else {
        global.MicahApp.toast('Table module unavailable', 'error');
      }
    });
  }

  function runTableAction(actionName) {
    if (!quill) return;
    restoreFocusAndApply(() => {
      const tableMod = quill.getModule('table');
      if (!tableMod || typeof tableMod[actionName] !== 'function') {
        global.MicahApp.toast('Place cursor inside a table first.', 'info');
        return;
      }
      try {
        tableMod[actionName]();
      } catch (err) {
        global.MicahApp.toast('Place cursor inside a table cell first.', 'info');
      }
    });
  }

  async function insertOrEditLink() {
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
        quill.format('link', trimmed, 'user');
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
    const str = new Date().toLocaleDateString(undefined, {
      year: 'numeric',
      month: 'long',
      day: 'numeric'
    });
    restoreFocusAndApply((sel) => {
      quill.insertText(sel.index, str, 'user');
      quill.setSelection(sel.index + str.length, 0, 'silent');
    });
  }

  // =========================================================================
  // Non-Destructive Find & Replace Engine (Highlight Overlay + Next/Prev Jump)
  // =========================================================================

  function toggleFindBar(forceOpen) {
    const bar = $('word-find-bar');
    if (!bar) return;
    const shouldShow = typeof forceOpen === 'boolean' ? forceOpen : bar.classList.contains('hidden');
    bar.classList.toggle('hidden', !shouldShow);

    if (shouldShow) {
      const input = $('word-find-input');
      if (input) {
        setTimeout(() => {
          input.focus();
          input.select();
        }, 30);
      }
      runFindSearch(false);
    } else {
      clearFindHighlights();
    }
  }

  function clearFindHighlights() {
    findMatches = [];
    activeMatchIdx = -1;
    const overlay = $('word-search-overlay');
    if (overlay) overlay.innerHTML = '';
    const countEl = $('word-find-count');
    if (countEl) countEl.textContent = '0 / 0';
  }

  function runFindSearch(jumpToFirst = true) {
    if (!quill) return;
    const input = $('word-find-input');
    const query = input ? input.value : '';
    const countEl = $('word-find-count');

    findMatches = [];
    activeMatchIdx = -1;

    if (!query) {
      clearFindHighlights();
      return;
    }

    const fullText = quill.getText();
    const hay = fullText.toLowerCase();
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
      if (jumpToFirst) {
        scrollToActiveMatch();
      }
    } else {
      if (countEl) countEl.textContent = '0 / 0';
      const overlay = $('word-search-overlay');
      if (overlay) overlay.innerHTML = '';
    }
  }
  function getMatchClientRects(matchIndex, matchLength) {
    try {
      const startLeaf = quill.getLeaf(matchIndex);
      const endLeaf = quill.getLeaf(matchIndex + matchLength);
      if (!startLeaf || !startLeaf[0] || !endLeaf || !endLeaf[0]) return [];

      const startNode = startLeaf[0].domNode;
      const startOff = startLeaf[1];
      const endNode = endLeaf[0].domNode;
      const endOff = endLeaf[1];

      if (startNode.nodeType === Node.TEXT_NODE && endNode.nodeType === Node.TEXT_NODE) {
        const range = document.createRange();
        range.setStart(startNode, Math.min(startOff, startNode.length));
        range.setEnd(endNode, Math.min(endOff, endNode.length));
        return Array.from(range.getClientRects());
      }
    } catch (_) {
      // Fallback to Quill bounds below
    }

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
    } catch (_) {
      // Ignore out-of-range fallback
    }
    return [];
  }

  function refreshSearchHighlightsOverlay() {
    const overlay = $('word-search-overlay');
    const sheet = $('word-paper-sheet');
    if (!overlay || !sheet || !quill) return;

    const bar = $('word-find-bar');
    if (!bar || bar.classList.contains('hidden') || findMatches.length === 0) {
      overlay.innerHTML = '';
      return;
    }

    const sheetRect = sheet.getBoundingClientRect();
    const scale = viewZoom || 1;
    const frag = document.createDocumentFragment();

    const renderLimit = Math.min(findMatches.length, 300);
    for (let i = 0; i < renderLimit; i++) {
      const m = findMatches[i];
      const rects = getMatchClientRects(m.index, m.length);
      for (const r of rects) {
        if (r.width <= 0 || r.height <= 0) continue;
        const box = document.createElement('div');
        box.className = i === activeMatchIdx ? 'word-match-box active' : 'word-match-box';
        box.dataset.matchIdx = String(i);
        box.style.left = `${(r.left - sheetRect.left) / scale}px`;
        box.style.top = `${(r.top - sheetRect.top) / scale}px`;
        box.style.width = `${r.width / scale}px`;
        box.style.height = `${r.height / scale}px`;
        frag.appendChild(box);
      }
    }

    if (activeMatchIdx >= renderLimit && findMatches[activeMatchIdx]) {
      const m = findMatches[activeMatchIdx];
      const rects = getMatchClientRects(m.index, m.length);
      for (const r of rects) {
        if (r.width <= 0 || r.height <= 0) continue;
        const box = document.createElement('div');
        box.className = 'word-match-box active';
        box.dataset.matchIdx = String(activeMatchIdx);
        box.style.left = `${(r.left - sheetRect.left) / scale}px`;
        box.style.top = `${(r.top - sheetRect.top) / scale}px`;
        box.style.width = `${r.width / scale}px`;
        box.style.height = `${r.height / scale}px`;
        frag.appendChild(box);
      }
    }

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
    if (findMatches.length === 0) {
      runFindSearch(true);
      return;
    }
    activeMatchIdx = (activeMatchIdx + delta + findMatches.length) % findMatches.length;
    const countEl = $('word-find-count');
    if (countEl) {
      countEl.textContent = `${activeMatchIdx + 1} / ${findMatches.length}`;
    }
    refreshSearchHighlightsOverlay();
    scrollToActiveMatch();
  }

  function replaceCurrentMatch() {
    if (!quill || findMatches.length === 0 || activeMatchIdx < 0) return;
    const repInput = $('word-replace-input');
    const replacement = repInput ? repInput.value : '';
    const match = findMatches[activeMatchIdx];
    const fmt = quill.getFormat(match.index, match.length);

    quill.deleteText(match.index, match.length, 'user');
    if (replacement) {
      quill.insertText(match.index, replacement, fmt, 'user');
    }

    const prevIdx = activeMatchIdx;
    runFindSearch(false);
    if (findMatches.length > 0) {
      activeMatchIdx = Math.min(prevIdx, findMatches.length - 1);
      const countEl = $('word-find-count');
      if (countEl) countEl.textContent = `${activeMatchIdx + 1} / ${findMatches.length}`;
      refreshSearchHighlightsOverlay();
      scrollToActiveMatch();
    }
  }

  function replaceAllMatches() {
    if (!quill || findMatches.length === 0) return;
    const repInput = $('word-replace-input');
    const replacement = repInput ? repInput.value : '';
    const total = findMatches.length;

    for (let i = findMatches.length - 1; i >= 0; i--) {
      const m = findMatches[i];
      const fmt = quill.getFormat(m.index, m.length);
      quill.deleteText(m.index, m.length, 'user');
      if (replacement) {
        quill.insertText(m.index, replacement, fmt, 'user');
      }
    }

    runFindSearch(false);
    global.MicahApp.toast(`Replaced ${total} match(es)`, 'success');
  }

  // =========================================================================
  // Real .DOCX & .TXT Import (Mammoth.js) & Real .DOCX Export (docx.js)
  // =========================================================================

  function cssColorToHex(colorStr) {
    if (!colorStr) return undefined;
    const s = String(colorStr).trim();
    if (s.startsWith('#')) {
      const hex = s.slice(1);
      if (hex.length === 3) {
        return hex.split('').map((c) => c + c).join('').toUpperCase();
      }
      if (hex.length === 6) return hex.toUpperCase();
      return undefined;
    }
    const rgb = s.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
    if (rgb) {
      const toHex = (n) => Math.max(0, Math.min(255, parseInt(n, 10))).toString(16).padStart(2, '0');
      return (toHex(rgb[1]) + toHex(rgb[2]) + toHex(rgb[3])).toUpperCase();
    }
    return undefined;
  }

  function mapFontName(el, text) {
    const hasEthiopic = /[\u1200-\u137F\u1380-\u139F\u2D80-\u2DDF]/.test(text || '');
    if (hasEthiopic) return 'Noto Sans Ethiopic';
    if (el && el.closest) {
      if (el.closest('.ql-font-serif')) return 'Georgia';
      if (el.closest('.ql-font-monospace')) return 'Courier New';
      if (el.closest('.ql-font-sans-serif')) return 'Calibri';
    }
    return 'Noto Sans Ethiopic';
  }

  function extractInlineRuns(node, inherited, docx, outRuns) {
    if (!node) return;

    if (node.nodeType === Node.TEXT_NODE) {
      const txt = node.nodeValue;
      if (!txt) return;
      const runOpts = {
        text: txt,
        bold: Boolean(inherited.bold),
        italics: Boolean(inherited.italics),
        strike: Boolean(inherited.strike),
        superScript: Boolean(inherited.superScript),
        subScript: Boolean(inherited.subScript),
        font: mapFontName(node.parentElement, txt)
      };
      if (inherited.underline) {
        runOpts.underline = { type: docx.UnderlineType.SINGLE };
      }
      if (inherited.color) {
        runOpts.color = inherited.color;
      }
      if (inherited.sizeHalfPt) {
        runOpts.size = inherited.sizeHalfPt;
      }
      if (inherited.bgHex) {
        runOpts.shading = { type: docx.ShadingType.CLEAR, fill: inherited.bgHex };
      }
      const run = new docx.TextRun(runOpts);
      if (inherited.link && docx.ExternalHyperlink) {
        outRuns.push(new docx.ExternalHyperlink({ children: [run], link: inherited.link }));
      } else {
        outRuns.push(run);
      }
      return;
    }

    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const tag = node.tagName.toUpperCase();

    if (tag === 'BR') {
      outRuns.push(new docx.TextRun({ break: 1 }));
      return;
    }

    if (tag === 'IMG') {
      const src = node.getAttribute('src') || '';
      if (src.startsWith('data:image')) {
        try {
          const bytes = global.MicahBridge.utils.base64ToUint8Array(src);
          const natW = node.naturalWidth || node.width || 480;
          const natH = node.naturalHeight || node.height || 320;
          const maxW = 500;
          const scale = natW > maxW ? maxW / natW : 1;
          outRuns.push(new docx.ImageRun({
            data: bytes,
            transformation: {
              width: Math.max(40, Math.round(natW * scale)),
              height: Math.max(40, Math.round(natH * scale))
            }
          }));
        } catch (err) {
          console.warn('Skipped image in DOCX export:', err);
        }
      }
      return;
    }

    const next = { ...inherited };
    if (tag === 'STRONG' || tag === 'B') next.bold = true;
    if (tag === 'EM' || tag === 'I') next.italics = true;
    if (tag === 'U') next.underline = true;
    if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL') next.strike = true;
    if (tag === 'SUP') next.superScript = true;
    if (tag === 'SUB') next.subScript = true;
    if (tag === 'A' && node.getAttribute('href')) {
      next.link = node.getAttribute('href');
      next.color = next.color || '168BFF';
      next.underline = true;
    }

    const st = node.style;
    if (st) {
      if (st.color) {
        const hex = cssColorToHex(st.color);
        if (hex) next.color = hex;
      }
      if (st.backgroundColor) {
        const bgHex = cssColorToHex(st.backgroundColor);
        if (bgHex && bgHex !== 'FFFFFF') next.bgHex = bgHex;
      }
      if (st.fontSize) {
        const px = parseFloat(st.fontSize);
        if (px > 0) {
          next.sizeHalfPt = Math.round(px * 1.5);
        }
      }
    }

    for (const child of node.childNodes) {
      extractInlineRuns(child, next, docx, outRuns);
    }
  }
  function resolveAlignment(el, docx) {
    if (!el || !el.classList) return docx.AlignmentType.LEFT;
    if (el.classList.contains('ql-align-center')) return docx.AlignmentType.CENTER;
    if (el.classList.contains('ql-align-right')) return docx.AlignmentType.RIGHT;
    if (el.classList.contains('ql-align-justify')) return docx.AlignmentType.JUSTIFIED;
    return docx.AlignmentType.LEFT;
  }

  function resolveIndentLevel(el) {
    if (!el || !el.classList) return 0;
    for (const cls of el.classList) {
      const m = cls.match(/^ql-indent-(\d+)$/);
      if (m) return parseInt(m[1], 10);
    }
    return 0;
  }

  function buildParagraphFromElement(el, docx, extraOpts = {}) {
    const runs = [];
    extractInlineRuns(el, {}, docx, runs);
    if (runs.length === 0) {
      runs.push(new docx.TextRun(''));
    }

    const lineMult = parseFloat(layoutState.spacing) || 1.5;
    const indentLvl = resolveIndentLevel(el);
    const pOpts = {
      children: runs,
      alignment: resolveAlignment(el, docx),
      spacing: {
        after: 120,
        line: Math.round(lineMult * 240)
      },
      ...extraOpts
    };
    if (indentLvl > 0 && !pOpts.bullet && !pOpts.numbering) {
      pOpts.indent = { left: indentLvl * 720 };
    }
    return new docx.Paragraph(pOpts);
  }

  function buildTableFromElement(tableEl, docx) {
    const trNodes = Array.from(tableEl.querySelectorAll('tr'));
    if (trNodes.length === 0) return null;

    const borderSpec = { style: docx.BorderStyle.SINGLE, size: 4, color: '94A3B8' };
    const cellBorders = { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec };

    const rows = trNodes.map((tr, rIdx) => {
      const cellNodes = Array.from(tr.querySelectorAll('td, th'));
      const colCount = Math.max(1, cellNodes.length);
      const cellPct = Math.floor(100 / colCount);

      const cells = cellNodes.map((cellEl) => {
        const runs = [];
        extractInlineRuns(cellEl, rIdx === 0 ? { bold: true } : {}, docx, runs);
        if (runs.length === 0) runs.push(new docx.TextRun(''));

        const cellOpts = {
          width: { size: cellPct, type: docx.WidthType.PERCENTAGE },
          borders: cellBorders,
          margins: { top: 80, bottom: 80, left: 110, right: 110 },
          children: [new docx.Paragraph({ children: runs })]
        };
        if (rIdx === 0) {
          cellOpts.shading = { type: docx.ShadingType.CLEAR, fill: 'E8F3FF' };
        }
        return new docx.TableCell(cellOpts);
      });

      return new docx.TableRow({ children: cells });
    });

    return new docx.Table({
      width: { size: 100, type: docx.WidthType.PERCENTAGE },
      rows
    });
  }

  async function buildRealDocxBytes() {
    const docx = global.docx;
    if (!docx || !docx.Document || !docx.Packer) {
      throw new Error('docx.js engine is not loaded');
    }

    const editorRoot = quill.root;
    const children = [];

    for (const node of editorRoot.childNodes) {
      if (node.nodeType === Node.TEXT_NODE) {
        if (node.nodeValue && node.nodeValue.trim()) {
          children.push(new docx.Paragraph({ children: [new docx.TextRun(node.nodeValue)] }));
        }
        continue;
      }
      if (node.nodeType !== Node.ELEMENT_NODE) continue;

      const tag = node.tagName.toUpperCase();

      if (tag === 'H1') {
        children.push(buildParagraphFromElement(node, docx, { heading: docx.HeadingLevel.HEADING_1 }));
      } else if (tag === 'H2') {
        children.push(buildParagraphFromElement(node, docx, { heading: docx.HeadingLevel.HEADING_2 }));
      } else if (tag === 'H3') {
        children.push(buildParagraphFromElement(node, docx, { heading: docx.HeadingLevel.HEADING_3 }));
      } else if (tag === 'HR') {
        children.push(new docx.Paragraph({
          border: { bottom: { color: 'CBD5E1', space: 1, style: docx.BorderStyle.SINGLE, size: 6 } },
          children: [new docx.TextRun('')]
        }));
      } else if (tag === 'BLOCKQUOTE') {
        children.push(buildParagraphFromElement(node, docx, {
          indent: { left: 720 },
          border: { left: { color: '168BFF', space: 8, style: docx.BorderStyle.SINGLE, size: 18 } }
        }));
      } else if (tag === 'TABLE') {
        const tbl = buildTableFromElement(node, docx);
        if (tbl) children.push(tbl);
      } else if (tag === 'UL' || tag === 'OL') {
        const items = Array.from(node.querySelectorAll(':scope > li'));
        items.forEach((li) => {
          const dataList = li.getAttribute('data-list') || (tag === 'OL' ? 'ordered' : 'bullet');
          const lvl = Math.min(4, resolveIndentLevel(li));
          if (dataList === 'ordered') {
            children.push(buildParagraphFromElement(li, docx, {
              numbering: { reference: 'micah-ordered', level: lvl }
            }));
          } else if (dataList === 'checked' || dataList === 'unchecked') {
            const prefix = dataList === 'checked' ? '☑ ' : '☐ ';
            const runs = [new docx.TextRun({ text: prefix, font: 'Noto Sans Ethiopic' })];
            extractInlineRuns(li, {}, docx, runs);
            children.push(new docx.Paragraph({
              children: runs,
              indent: { left: (lvl + 1) * 360 },
              spacing: { after: 80 }
            }));
          } else {
            children.push(buildParagraphFromElement(li, docx, {
              bullet: { level: lvl }
            }));
          }
        });
      } else {
        children.push(buildParagraphFromElement(node, docx));
      }
    }

    if (children.length === 0) {
      children.push(new docx.Paragraph({ children: [new docx.TextRun('')] }));
    }

    const sizeDims = {
      a4: { w: 11906, h: 16838 },
      letter: { w: 12240, h: 15840 },
      legal: { w: 12240, h: 20160 }
    };
    const dim = sizeDims[layoutState.size] || sizeDims.a4;
    const isLand = layoutState.orient === 'landscape';
    const marginTwips = layoutState.margin === 'narrow' ? 720 : (layoutState.margin === 'wide' ? 2160 : 1440);

    const doc = new docx.Document({
      numbering: {
        config: [
          {
            reference: 'micah-ordered',
            levels: [0, 1, 2, 3, 4].map((lvl) => ({
              level: lvl,
              format: docx.LevelFormat.DECIMAL,
              text: `%${lvl + 1}.`,
              alignment: docx.AlignmentType.START,
              style: { paragraph: { indent: { left: (lvl + 1) * 720, hanging: 360 } } }
            }))
          }
        ]
      },
      sections: [
        {
          properties: {
            page: {
              size: {
                width: isLand ? dim.h : dim.w,
                height: isLand ? dim.w : dim.h,
                orientation: isLand ? docx.PageOrientation.LANDSCAPE : docx.PageOrientation.PORTRAIT
              },
              margin: {
                top: marginTwips,
                right: marginTwips,
                bottom: marginTwips,
                left: marginTwips
              }
            }
          },
          children
        }
      ]
    });

    if (typeof docx.Packer.toUint8Array === 'function') {
      return await docx.Packer.toUint8Array(doc);
    }
    const blob = await docx.Packer.toBlob(doc);
    return new Uint8Array(await blob.arrayBuffer());
  }

  async function openExternalDocument(fileMeta) {
    if (!fileMeta || !fileMeta.uri) return;
    global.MicahApp.showLoading('Opening document...', fileMeta.name || '', 10);
    try {
      const { meta, bytes } = await global.MicahBridge.file.readFileBytes(fileMeta.uri, (pct) => {
        global.MicahApp.updateLoading(`Reading ${fileMeta.name || 'file'}...`, pct);
      });

      const ext = String(meta.extension || fileMeta.extension || '').toLowerCase();
      const titleEl = $('word-doc-title');
      if (titleEl) titleEl.value = meta.name || fileMeta.name || 'Document.docx';

      currentFileUri = meta.uri || fileMeta.uri;
      currentFileExt = ext || 'docx';
      currentCanWrite = Boolean(meta.canWrite);

      if (ext === 'docx') {
        if (!global.mammoth) throw new Error('Mammoth.js DOCX importer is unavailable');
        global.MicahApp.updateLoading('Converting DOCX layout...', 85);
        const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
        const result = await global.mammoth.convertToHtml({ arrayBuffer: ab });
        quill.setContents([]);
        quill.clipboard.dangerouslyPasteHTML(result.value || '<p></p>');
      } else {
        const text = new TextDecoder('utf-8').decode(bytes);
        quill.setText(text);
      }

      quill.history.clear();
      isDirty = false;
      setAutosaveStatus('Opened', 'var(--neon-lime)');
      updateStatusBar();
      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Opened ${meta.name || fileMeta.name}`, 'success');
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
      let targetUri = (!forceSaveAs && currentFileUri && currentCanWrite && currentFileExt === 'docx')
        ? currentFileUri : '';
      let finalName = desiredName;

      if (!targetUri) {
        const created = await global.MicahBridge.file.createDocumentPicker(desiredName, mimeDocx);
        if (!created || created.cancelled) return;
        targetUri = created.uri;
        finalName = created.name || desiredName;
      }

      global.MicahApp.showLoading('Generating .DOCX...', finalName, 25);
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
      await global.MicahBridge.file.writeFileBytes(quill.getText(), {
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
    const jobName = sanitizeDocTitle($('word-doc-title') ? $('word-doc-title').value : 'MICAH_Document', 'pdf')
      .replace(/\.docx$/i, '');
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

  function openFileModal() {
    const m = $('word-file-modal');
    if (m) m.classList.remove('hidden');
  }

  function closeFileModal() {
    const m = $('word-file-modal');
    if (m) m.classList.add('hidden');
  }
  // =========================================================================
  // Event Wiring & Studio Lifecycle (mount / unmount / onBack)
  // =========================================================================

  function wireUIEvents() {
    $('word-btn-back').addEventListener('click', () => global.MicahApp.closeActiveModule(false));
    $('word-doc-title').addEventListener('change', scheduleAutosave);
    $('word-btn-undo').addEventListener('click', () => quill && quill.history.undo());
    $('word-btn-redo').addEventListener('click', () => quill && quill.history.redo());
    $('word-btn-find-toggle').addEventListener('click', () => toggleFindBar());
    $('word-btn-file-menu').addEventListener('click', openFileModal);

    // Ribbon Tabs
    rootEl.querySelector('.word-ribbon-tabs').addEventListener('click', (e) => {
      const tab = e.target.closest('.ribbon-tab[data-ribbon-tab]');
      if (!tab) return;
      switchRibbonTab(tab.getAttribute('data-ribbon-tab'));
    });

    // Prevent toolbar buttons from stealing selection focus on touch/click
    rootEl.querySelectorAll('.rib-btn').forEach((btn) => {
      btn.addEventListener('mousedown', (e) => e.preventDefault());
    });

    // Home Tab Formatting
    $('word-fmt-header').addEventListener('change', (e) => {
      const val = e.target.value ? parseInt(e.target.value, 10) : false;
      restoreFocusAndApply(() => quill.format('header', val, 'user'));
    });
    $('word-fmt-font').addEventListener('change', (e) => {
      restoreFocusAndApply(() => quill.format('font', e.target.value || false, 'user'));
    });
    $('word-fmt-size').addEventListener('change', (e) => {
      restoreFocusAndApply(() => quill.format('size', e.target.value || false, 'user'));
    });

    rootEl.querySelectorAll('.rib-btn[data-fmt]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const key = btn.getAttribute('data-fmt');
        restoreFocusAndApply((sel) => {
          const cur = quill.getFormat(sel.index, sel.length);
          quill.format(key, !cur[key], 'user');
        });
      });
    });

    rootEl.querySelectorAll('.rib-btn[data-script]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const val = btn.getAttribute('data-script');
        restoreFocusAndApply((sel) => {
          const cur = quill.getFormat(sel.index, sel.length);
          quill.format('script', cur.script === val ? false : val, 'user');
        });
      });
    });

    $('word-fmt-color').addEventListener('change', (e) => {
      restoreFocusAndApply(() => quill.format('color', e.target.value, 'user'));
    });
    $('word-fmt-bg').addEventListener('change', (e) => {
      restoreFocusAndApply(() => quill.format('background', e.target.value, 'user'));
    });
    $('word-btn-clear-bg').addEventListener('click', () => {
      restoreFocusAndApply(() => quill.format('background', false, 'user'));
    });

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
        const val = btn.getAttribute('data-indent');
        restoreFocusAndApply(() => quill.format('indent', val, 'user'));
      });
    });

    $('word-btn-clear-fmt').addEventListener('click', () => {
      restoreFocusAndApply((sel) => {
        quill.removeFormat(sel.index, Math.max(1, sel.length), 'user');
      });
    });

    // Insert Tab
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

    // Layout Tab
    $('word-lay-size').addEventListener('change', (e) => {
      layoutState.size = e.target.value;
      applyLayoutToPaper();
      scheduleAutosave();
    });
    $('word-lay-orient').addEventListener('change', (e) => {
      layoutState.orient = e.target.value;
      applyLayoutToPaper();
      scheduleAutosave();
    });
    $('word-lay-margin').addEventListener('change', (e) => {
      layoutState.margin = e.target.value;
      applyLayoutToPaper();
      scheduleAutosave();
    });
    $('word-lay-spacing').addEventListener('change', (e) => {
      layoutState.spacing = e.target.value;
      applyLayoutToPaper();
      scheduleAutosave();
    });

    // View Tab
    $('word-view-zoom-out').addEventListener('click', () => applyViewZoom(viewZoom - 0.1));
    $('word-view-zoom-in').addEventListener('click', () => applyViewZoom(viewZoom + 0.1));
    $('word-view-zoom-reset').addEventListener('click', () => applyViewZoom(1.0));
    $('word-view-mode').addEventListener('click', toggleViewMode);
    $('word-view-dark-paper').addEventListener('click', toggleDarkPaper);
    $('word-view-open-find').addEventListener('click', () => toggleFindBar(true));

    // Find & Replace Controls
    $('word-find-input').addEventListener('input', () => runFindSearch(true));
    $('word-find-input').addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        jumpFindMatch(e.shiftKey ? -1 : 1);
      }
    });
    $('word-find-prev').addEventListener('click', () => jumpFindMatch(-1));
    $('word-find-next').addEventListener('click', () => jumpFindMatch(1));
    $('word-find-close').addEventListener('click', () => toggleFindBar(false));
    $('word-btn-replace-one').addEventListener('click', replaceCurrentMatch);
    $('word-btn-replace-all').addEventListener('click', replaceAllMatches);

    // File Actions Modal
    $('word-file-close').addEventListener('click', closeFileModal);
    $('word-file-modal').addEventListener('click', (e) => {
      if (e.target === $('word-file-modal')) closeFileModal();
    });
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
      if (parsed.title && $('word-doc-title')) $('word-doc-title').value = parsed.title;
      currentFileUri = parsed.currentFileUri || '';
      currentFileExt = parsed.currentFileExt || 'docx';
      if (parsed.layout) layoutState = { ...layoutState, ...parsed.layout };
      applyLayoutToPaper();
      if (parsed.delta) quill.setContents(parsed.delta);
      quill.history.clear();
      isDirty = false;
      setAutosaveStatus('Restored', 'var(--neon-lime)');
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
      layoutState = { size: 'a4', orient: 'portrait', margin: 'normal', spacing: '1.5' };
      findMatches = [];
      activeMatchIdx = -1;

      if (global.MicahI18n) {
        global.MicahI18n.applyToDOM(rootEl);
      }

      registerQuillExtensionsOnce();

      const mountNode = $('word-quill-editor');
      quill = new global.Quill(mountNode, {
        theme: 'snow',
        placeholder: 'Start writing in English or አማርኛ...',
        modules: {
          toolbar: false,
          table: true,
          history: {
            delay: 600,
            maxStack: 200,
            userOnly: true
          }
        }
      });

      quill.on('selection-change', (range) => {
        if (range) {
          lastSelection = range;
          syncToolbarState();
        }
      });

      quill.on('text-change', (delta, oldDelta, source) => {
        updateStatusBar();
        if (source === 'user') {
          scheduleAutosave();
        }
        const bar = $('word-find-bar');
        if (bar && !bar.classList.contains('hidden')) {
          if (findRefreshTimer) clearTimeout(findRefreshTimer);
          findRefreshTimer = setTimeout(() => runFindSearch(false), 180);
        }
      });

      wireUIEvents();
      applyLayoutToPaper();

      if (options.openFile) {
        await openExternalDocument(options.openFile);
      } else if (options.importPlainText) {
        const titleEl = $('word-doc-title');
        if (titleEl) titleEl.value = ensureDocxFileName(options.importPlainText.title || 'OCR_Document.docx');
        quill.setText(options.importPlainText.text || '');
        quill.history.clear();
        scheduleAutosave();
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
      if (autosaveTimer) {
        clearTimeout(autosaveTimer);
        autosaveTimer = null;
      }
      if (findRefreshTimer) {
        clearTimeout(findRefreshTimer);
        findRefreshTimer = null;
      }
      if (isDirty) {
        await persistDraftNow();
      }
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
      const fileModal = $('word-file-modal');
      if (fileModal && !fileModal.classList.contains('hidden')) {
        closeFileModal();
        return true;
      }
      const findBar = $('word-find-bar');
      if (findBar && !findBar.classList.contains('hidden')) {
        toggleFindBar(false);
        return true;
      }
      return false;
    }
  });
})(window);

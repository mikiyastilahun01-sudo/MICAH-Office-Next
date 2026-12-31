/**
 * MICAH Office Next — Word Studio Pro UI & MS Word Features Module
 * Adds MS Word-style touch-safe Styles Gallery, Floating Selection Mini-Toolbar,
 * Document Outline Drawer, Auto Table of Contents (TOC), Real OOXML Footnotes,
 * Page Design (Borders, Page Color, Watermark), and 1/2-Column Layout.
 */
(function (global) {
  'use strict';

  let proBlotsRegistered = false;

  if (global.MicahI18n && typeof global.MicahI18n.extendDictionary === 'function') {
    global.MicahI18n.extendDictionary(
      {
        'word.stylesBtn': 'Styles',
        'word.insFootnote': '+ Footnote',
        'word.insToc': '+ TOC',
        'word.pageDesign': 'Page Design',
        'word.columns': 'Cols',
        'word.outlineBtn': 'Outline',
        'word.outlineTitle': 'Document Outline',
        'word.outlineEmpty': 'Add Heading 1–3 styles to navigate your document here.',
        'word.designTitle': 'Page Design & Watermark',
        'word.pageBorder': 'Page Border',
        'word.pageColor': 'Page Color',
        'word.watermarkLabel': 'Watermark Text (blank to remove)',
        'word.applyDesign': 'Apply Design',
        'word.resetDesign': 'Reset',
        'word.footnotesHdr': 'Footnotes'
      },
      {
        'word.stylesBtn': 'ቅጾች (Styles)',
        'word.insFootnote': '+ ግርጌ ማስታወሻ',
        'word.insToc': '+ ማውጫ (TOC)',
        'word.pageDesign': 'የገጽ ዲዛይን',
        'word.columns': 'ዓምድ',
        'word.outlineBtn': 'ማውጫ ዝርዝር',
        'word.outlineTitle': 'የሰነድ ማውጫ (Outline)',
        'word.outlineEmpty': 'ሰነድዎን ለመዳሰስ Heading 1–3 ርዕሶችን ይጠቀሙ።',
        'word.designTitle': 'የገጽ ዲዛይን እና Watermark',
        'word.pageBorder': 'የገጽ ጠርዝ (Border)',
        'word.pageColor': 'የገጽ ቀለም',
        'word.watermarkLabel': 'Watermark ጽሑፍ (ለማጥፋት ባዶ ይተዉት)',
        'word.applyDesign': 'ተግብር',
        'word.resetDesign': 'መልስ',
        'word.footnotesHdr': 'የግርጌ ማስታወሻዎች'
      }
    );
  }

  const STYLES_GALLERY = [
    { id: 'normal', label: 'Normal', previewCss: 'font-size:13px;font-weight:400;color:#F5FAFF;', header: false, blockquote: false, size: '14px', bold: false, italic: false, color: false },
    { id: 'title', label: 'Title', previewCss: 'font-size:20px;font-weight:800;color:#00C8F0;', header: 1, blockquote: false, size: '28px', bold: true, italic: false, color: '#0C2144' },
    { id: 'subtitle', label: 'Subtitle', previewCss: 'font-size:15px;font-weight:600;font-style:italic;color:#91A5BD;', header: 2, blockquote: false, size: '18px', bold: false, italic: true, color: '#475569' },
    { id: 'h1', label: 'Heading 1', previewCss: 'font-size:18px;font-weight:700;color:#168BFF;', header: 1, blockquote: false, size: false, bold: true, italic: false, color: '#0C2144' },
    { id: 'h2', label: 'Heading 2', previewCss: 'font-size:16px;font-weight:700;color:#00C8F0;', header: 2, blockquote: false, size: false, bold: true, italic: false, color: '#168BFF' },
    { id: 'h3', label: 'Heading 3', previewCss: 'font-size:14px;font-weight:700;color:#96FF00;', header: 3, blockquote: false, size: false, bold: true, italic: false, color: '#334155' },
    { id: 'quote', label: 'Intense Quote', previewCss: 'font-size:13px;font-style:italic;border-left:3px solid #168BFF;padding-left:6px;color:#CBD5E1;', header: false, blockquote: true, size: false, bold: false, italic: true, color: false }
  ];

  const PAGE_COLOR_SWATCHES = [
    { hex: '#FFFFFF', label: 'White' },
    { hex: '#FFFBEB', label: 'Ivory' },
    { hex: '#F0F9FF', label: 'Sky' },
    { hex: '#F0FDF4', label: 'Mint' },
    { hex: '#F8FAFC', label: 'Slate' }
  ];

  function extractHeadings(editorRoot) {
    if (!editorRoot || typeof editorRoot.querySelectorAll !== 'function') return [];
    const nodes = Array.from(editorRoot.querySelectorAll('h1, h2, h3'));
    return nodes
      .map((el, idx) => {
        const text = String(el.textContent || '').trim();
        const tag = String(el.tagName || 'H1').toUpperCase();
        const level = tag === 'H1' ? 1 : (tag === 'H2' ? 2 : 3);
        return { idx, level, text, el };
      })
      .filter((h) => h.text.length > 0);
  }

  function registerQuillProBlots(Quill) {
    if (proBlotsRegistered || !Quill) return;
    const Embed = Quill.import('blots/embed');

    class FootnoteBlot extends Embed {
      static create(val) {
        const node = super.create();
        const cfg = (val && typeof val === 'object') ? val : { text: String(val || '') };
        const id = cfg.id || `fn_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`;
        const text = String(cfg.text || '').trim();
        node.setAttribute('data-footnote-id', id);
        node.setAttribute('data-footnote-text', text);
        node.setAttribute('title', text);
        node.textContent = `[${cfg.num || '*'}]`;
        return node;
      }

      static value(node) {
        return {
          id: node.getAttribute('data-footnote-id') || '',
          text: node.getAttribute('data-footnote-text') || ''
        };
      }
    }
    FootnoteBlot.blotName = 'footnote';
    FootnoteBlot.tagName = 'sup';
    FootnoteBlot.className = 'word-fn-ref';
    Quill.register(FootnoteBlot, true);

    proBlotsRegistered = true;
  }

  function injectProUIStylesOnce() {
    if (typeof document === 'undefined' || document.getElementById('micah-word-proui-css')) return;
    const style = document.createElement('style');
    style.id = 'micah-word-proui-css';
    style.textContent = `
      /* MS Word-Style Polished Ribbon Accents */
      .word-ribbon-tabs {
        background: linear-gradient(180deg, #0A1E40 0%, #06142B 100%) !important;
      }
      .word-ribbon-body {
        background: #0C2144 !important;
        box-shadow: 0 3px 10px rgba(0, 0, 0, 0.25);
      }

      /* Floating Selection Mini-Toolbar */
      .word-mini-toolbar {
        position: fixed; z-index: 930; display: flex; align-items: center; gap: 4px;
        padding: 5px 7px; border-radius: 11px; background: #0C2144;
        border: 1px solid rgba(0, 200, 240, 0.55); box-shadow: 0 8px 24px rgba(0, 0, 0, 0.55);
      }
      .word-mini-toolbar.hidden { display: none !important; }
      .word-mini-tb-btn {
        height: 30px; min-width: 30px; padding: 0 7px; border-radius: 7px;
        border: 1px solid rgba(145, 165, 189, 0.28); background: #06142B; color: #F5FAFF;
        font-size: 12px; font-weight: 700; cursor: pointer;
      }
      .word-mini-tb-btn.active { background: #168BFF; border-color: #00C8F0; }

      /* Inline Footnote Superscript & Bottom Footnote Preview Strip */
      .ql-editor sup.word-fn-ref {
        display: inline-block; padding: 0 3px; margin: 0 1px; border-radius: 4px;
        background: rgba(22, 139, 255, 0.14); color: #168BFF; font-weight: 700;
        font-size: 10.5px; cursor: pointer; vertical-align: super; user-select: none;
      }
      .word-footnotes-box {
        margin-top: 18px; padding: 8px 16px 4px; border-top: 1px solid #CBD5E1;
        font-size: 11.5px; color: #475569;
      }
      .word-footnotes-box.hidden { display: none !important; }
      .word-footnotes-item { margin: 3px 0; cursor: pointer; }
      .word-footnotes-item strong { color: #168BFF; margin-right: 4px; }
      .dark-paper .word-footnotes-box { border-color: rgba(145, 165, 189, 0.3); color: #91A5BD; }

      /* Page Borders, Watermark & 2-Column Layout */
      #word-paper-sheet.pg-border-single { outline: 2px solid #475569; outline-offset: -10px; }
      #word-paper-sheet.pg-border-double { outline: 4px double #0C2144; outline-offset: -12px; }
      #word-paper-sheet.pg-border-accent { outline: 3px solid #168BFF; outline-offset: -10px; }

      #word-paper-sheet.cols-2 .ql-editor {
        column-count: 2; column-gap: 28px; column-rule: 1px solid rgba(148, 163, 184, 0.3);
      }
      #word-paper-sheet.cols-2 .ql-editor .word-page-break,
      #word-paper-sheet.cols-2 .ql-editor .word-section-break,
      #word-paper-sheet.cols-2 .ql-editor h1,
      #word-paper-sheet.cols-2 .ql-editor table {
        column-span: all;
      }

      .word-watermark-layer {
        position: absolute; inset: 0; pointer-events: none; z-index: 1;
        display: flex; align-items: center; justify-content: center; overflow: hidden;
      }
      .word-watermark-layer.hidden { display: none !important; }
      .word-watermark-text {
        font-size: clamp(36px, 9vw, 72px); font-weight: 800; letter-spacing: 6px;
        text-transform: uppercase; color: rgba(100, 116, 139, 0.14);
        transform: rotate(-34deg); white-space: nowrap; user-select: none;
      }
      .dark-paper .word-watermark-text { color: rgba(245, 250, 255, 0.08); }

      /* Document Outline Slide-Over Drawer */
      .word-outline-backdrop {
        position: fixed; inset: 0; z-index: 945; background: rgba(4, 12, 28, 0.65);
        display: flex; justify-content: flex-start;
      }
      .word-outline-backdrop.hidden { display: none !important; }
      .word-outline-drawer {
        width: min(82vw, 310px); height: 100%; background: #0C2144; color: #F5FAFF;
        border-right: 1px solid rgba(0, 200, 240, 0.35); display: flex; flex-direction: column;
      }
      .word-outline-hdr {
        display: flex; align-items: center; justify-content: space-between;
        padding: 13px 14px; border-bottom: 1px solid rgba(145, 165, 189, 0.2); font-weight: 700;
      }
      .word-outline-list {
        flex: 1 1 auto; overflow-y: auto; padding: 10px; display: flex; flex-direction: column; gap: 4px;
      }
      .word-outline-item {
        width: 100%; text-align: left; border: 1px solid transparent; background: rgba(6, 20, 43, 0.7);
        color: #F5FAFF; border-radius: 8px; padding: 8px 10px; font-size: 13px; cursor: pointer;
        white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
      }
      .word-outline-item:active { border-color: #00C8F0; background: rgba(0, 200, 240, 0.16); }
      .word-outline-item.lvl-1 { font-weight: 700; color: #00C8F0; }
      .word-outline-item.lvl-2 { padding-left: 20px; font-weight: 600; }
      .word-outline-item.lvl-3 { padding-left: 32px; font-size: 12px; color: #91A5BD; }

      /* Page Color Swatches inside Design Modal */
      .word-pgclr-row { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
      .word-pgclr-chip {
        width: 30px; height: 30px; border-radius: 8px; border: 2px solid rgba(145, 165, 189, 0.45);
        cursor: pointer;
      }
      .word-pgclr-chip.active { border-color: #96FF00; transform: scale(1.1); }

      @media print {
        .word-mini-toolbar, .word-outline-backdrop { display: none !important; }
      }
    `;
    document.head.appendChild(style);
  }
  function createController(ctx) {
    let stylePopoverEl = null;
    let stylePopoverOpen = false;
    let savedStyleRange = null;
    let miniToolbarEl = null;
    let docOutsideHandler = null;
    let fnRefreshTimer = null;
    let selectedPageColorDraft = '#FFFFFF';

    const $ = (id) => (ctx.rootEl ? ctx.rootEl.querySelector(`#${id}`) : null);

    function t(key, fallback) {
      if (global.MicahI18n && typeof global.MicahI18n.t === 'function') {
        const v = global.MicahI18n.t(key);
        if (v && v !== key) return v;
      }
      return fallback;
    }

    function getQuill() {
      return ctx.getQuill ? ctx.getQuill() : null;
    }

    function getLayout() {
      return ctx.getLayoutState ? ctx.getLayoutState() : {};
    }

    // =========================================================================
    // 1. Touch-Safe MS Word Styles Gallery
    // =========================================================================

    function closeStylePopover() {
      stylePopoverOpen = false;
      savedStyleRange = null;
      if (stylePopoverEl) stylePopoverEl.classList.add('hidden');
      if ($('word-styles-btn'))$('word-styles-btn').classList.remove('open');
    }

    function applyNamedStyle(styleId) {
      const q = getQuill();
      const spec = STYLES_GALLERY.find((s) => s.id === styleId);
      if (!q || !spec) return;
      if (ctx.isExactDocxMode && ctx.isExactDocxMode()) {
        if (ctx.enterEditMode) ctx.enterEditMode();
        return;
      }

      const sel = savedStyleRange || q.getSelection() || (ctx.getSafeSelection ? ctx.getSafeSelection() : { index: 0, length: 0 });
      const maxIdx = Math.max(0, q.getLength() - 1);
      const idx = Math.max(0, Math.min(sel.index || 0, maxIdx));
      const len = Math.max(0, Math.min(sel.length || 0, maxIdx - idx));

      q.focus();
      q.setSelection(idx, len, 'silent');
      q.formatLine(idx, Math.max(1, len), 'header', spec.header, 'user');
      q.formatLine(idx, Math.max(1, len), 'blockquote', spec.blockquote, 'user');

      if (len > 0) {
        q.formatText(idx, len, 'bold', spec.bold, 'user');
        q.formatText(idx, len, 'italic', spec.italic, 'user');
        if (spec.size !== false) q.formatText(idx, len, 'size', spec.size, 'user');
        if (spec.color !== false) q.formatText(idx, len, 'color', spec.color, 'user');
      } else {
        q.format('bold', spec.bold, 'user');
        q.format('italic', spec.italic, 'user');
        if (spec.size !== false) q.format('size', spec.size, 'user');
        if (spec.color !== false) q.format('color', spec.color, 'user');
      }

      const btn = $('word-styles-btn');
      if (btn) btn.textContent = `${spec.label} ▾`;
      if (ctx.scheduleAutosave) ctx.scheduleAutosave();
      if (ctx.onLayoutOrContentChanged) ctx.onLayoutOrContentChanged();
    }

    function openStylePopover(anchorEl) {
      if (!stylePopoverEl || !anchorEl) return;
      if (stylePopoverOpen) {
        closeStylePopover();
        return;
      }
      const q = getQuill();
      const sel = q ? (q.getSelection() || (ctx.getSafeSelection ? ctx.getSafeSelection() : null)) : null;
      savedStyleRange = sel ? { index: sel.index, length: sel.length } : { index: 0, length: 0 };
      stylePopoverOpen = true;

      stylePopoverEl.innerHTML = STYLES_GALLERY.map((st) => `
        <button type="button" class="word-picker-item" data-word-style="${st.id}">
          <span style="${st.previewCss}">${st.label}</span>
        </button>
      `).join('');

      const rect = anchorEl.getBoundingClientRect();
      stylePopoverEl.style.left = `${Math.max(8, Math.min(window.innerWidth - 236, rect.left))}px`;
      stylePopoverEl.style.top = `${Math.min(window.innerHeight - 260, rect.bottom + 6)}px`;
      stylePopoverEl.classList.remove('hidden');
      anchorEl.classList.add('open');
    }

    // =========================================================================
    // 2. Floating Selection Mini-Toolbar
    // =========================================================================

    function hideMiniToolbar() {
      if (miniToolbarEl) miniToolbarEl.classList.add('hidden');
    }

    function updateMiniToolbarForSelection(range) {
      const q = getQuill();
      if (!miniToolbarEl || !q || !range || range.length <= 0 || (ctx.isExactDocxMode && ctx.isExactDocxMode())) {
        hideMiniToolbar();
        return;
      }
      try {
        const bounds = q.getBounds(range.index, range.length);
        const containerRect = q.root.parentElement.getBoundingClientRect();
        const fmt = q.getFormat(range.index, range.length);

        miniToolbarEl.querySelectorAll('[data-mini-fmt]').forEach((b) => {
          b.classList.toggle('active', Boolean(fmt[b.getAttribute('data-mini-fmt')]));
        });
        const hlBtn = miniToolbarEl.querySelector('[data-mini-act="hl"]');
        if (hlBtn) hlBtn.classList.toggle('active', Boolean(fmt.background));

        const top = Math.max(54, containerRect.top + bounds.top - 46);
        const centerX = containerRect.left + bounds.left + bounds.width / 2;
        const left = Math.max(8, Math.min(window.innerWidth - 296, centerX - 140));
        miniToolbarEl.style.top = `${top}px`;
        miniToolbarEl.style.left = `${left}px`;
        miniToolbarEl.classList.remove('hidden');
      } catch (_) {
        hideMiniToolbar();
      }
    }

    // =========================================================================
    // 3. Footnotes (Inline Superscript + Numbered Footnotes Preview Strip)
    // =========================================================================

    function refreshFootnotesPreview() {
      const q = getQuill();
      const box = $('word-footnotes-box');
      if (!q || !box) return;
      const refs = Array.from(q.root.querySelectorAll('sup.word-fn-ref'));
      if (refs.length === 0) {
        box.innerHTML = '';
        box.classList.add('hidden');
        return;
      }

      const itemsHtml = refs.map((el, i) => {
        const num = i + 1;
        el.textContent = `[${num}]`;
        const fnText = el.getAttribute('data-footnote-text') || '';
        const esc = global.MicahApp ? global.MicahApp.escapeHtml(fnText) : fnText;
        return `<div class="word-footnotes-item" data-fn-idx="${i}"><strong>${num}.</strong>${esc}</div>`;
      }).join('');

      box.innerHTML = `<div style="font-weight:700;font-size:10.5px;margin-bottom:4px;opacity:0.8;">${t('word.footnotesHdr', 'Footnotes')}</div>${itemsHtml}`;
      box.classList.remove('hidden');
    }

    function scheduleFootnotesRefresh() {
      if (fnRefreshTimer) clearTimeout(fnRefreshTimer);
      fnRefreshTimer = setTimeout(refreshFootnotesPreview, 90);
    }

    async function insertFootnote() {
      const q = getQuill();
      if (!q) return;
      if (ctx.isExactDocxMode && ctx.isExactDocxMode()) {
        if (ctx.enterEditMode) await ctx.enterEditMode();
      }
      const text = await global.MicahApp.prompt({
        title: t('word.insFootnote', '+ Footnote'),
        message: 'Enter footnote text (exported as real MS Word footnote):',
        defaultValue: '',
        placeholder: 'Source or explanatory note...'
      });
      if (!text || !text.trim()) return;

      const sel = ctx.getSafeSelection ? ctx.getSafeSelection() : { index: 0, length: 0 };
      const existingCount = q.root.querySelectorAll('sup.word-fn-ref').length;
      const insertAt = sel.index + sel.length;
      q.focus();
      q.insertEmbed(insertAt, 'footnote', { text: text.trim(), num: existingCount + 1 }, 'user');
      q.setSelection(insertAt + 1, 0, 'silent');
      refreshFootnotesPreview();
      if (ctx.scheduleAutosave) ctx.scheduleAutosave();
      if (ctx.onLayoutOrContentChanged) ctx.onLayoutOrContentChanged();
      global.MicahApp.toast(`Footnote [${existingCount + 1}] added`, 'success', 1600);
    }

    async function editFootnoteElement(fnEl) {
      if (!fnEl) return;
      const curText = fnEl.getAttribute('data-footnote-text') || '';
      const updated = await global.MicahApp.prompt({
        title: 'Edit Footnote',
        message: 'Update footnote text (leave blank to remove):',
        defaultValue: curText,
        placeholder: 'Footnote text...'
      });
      if (updated === null) return;
      if (!updated.trim()) {
        fnEl.remove();
      } else {
        fnEl.setAttribute('data-footnote-text', updated.trim());
        fnEl.setAttribute('title', updated.trim());
      }
      refreshFootnotesPreview();
      if (ctx.scheduleAutosave) ctx.scheduleAutosave();
    }

    // =========================================================================
    // 4. Document Outline Drawer & Auto Table of Contents (+ TOC)
    // =========================================================================

    function openOutlineDrawer() {
      const q = getQuill();
      const backdrop = $('word-outline-backdrop');
      const listEl = $('word-outline-list');
      if (!q || !backdrop || !listEl) return;

      const headings = extractHeadings(q.root);
      if (headings.length === 0) {
        listEl.innerHTML = `<div style="padding:18px 8px;color:#91A5BD;font-size:12.5px;line-height:1.5;">${t('word.outlineEmpty', 'Add Heading 1–3 styles to navigate your document here.')}</div>`;
      } else {
        listEl.innerHTML = headings.map((h, i) => {
          const esc = global.MicahApp ? global.MicahApp.escapeHtml(h.text) : h.text;
          return `<button type="button" class="word-outline-item lvl-${h.level}" data-outline-idx="${i}">${esc}</button>`;
        }).join('');
      }
      backdrop.classList.remove('hidden');
    }

    function closeOutlineDrawer() {
      const b = $('word-outline-backdrop');
      if (b) b.classList.add('hidden');
    }

    function jumpToOutlineHeading(idx) {
      const q = getQuill();
      if (!q) return;
      const headings = extractHeadings(q.root);
      const target = headings[idx];
      closeOutlineDrawer();
      if (target && target.el && typeof target.el.scrollIntoView === 'function') {
        target.el.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    }

    async function insertTableOfContents() {
      const q = getQuill();
      if (!q) return;
      if (ctx.isExactDocxMode && ctx.isExactDocxMode()) {
        if (ctx.enterEditMode) await ctx.enterEditMode();
      }
      const headings = extractHeadings(q.root);
      if (headings.length === 0) {
        global.MicahApp.toast('Add Heading 1–3 titles first to build a Table of Contents.', 'info', 2600);
        return;
      }

      const sel = ctx.getSafeSelection ? ctx.getSafeSelection() : { index: 0, length: 0 };
      const lines = ['Table of Contents'];
      headings.forEach((h, i) => {
        const prefix = h.level === 1 ? `${i + 1}. ` : (h.level === 2 ? '    • ' : '        – ');
        lines.push(`${prefix}${h.text}`);
      });

      const insertPos = sel.index;
      q.focus();
      q.insertText(insertPos, `${lines.join('\n')}\n`, 'user');
      q.formatLine(insertPos, 1, 'header', 2, 'user');
      q.setSelection(insertPos + lines.join('\n').length + 1, 0, 'silent');
      if (ctx.scheduleAutosave) ctx.scheduleAutosave();
      if (ctx.onLayoutOrContentChanged) ctx.onLayoutOrContentChanged();
      global.MicahApp.toast(`Inserted Table of Contents (${headings.length} headings)`, 'success', 2000);
    }

    // =========================================================================
    // 5. Page Design (Borders, Page Color, Watermark) & 2-Column Toggle
    // =========================================================================

    function applyDesignToPaper() {
      const sheet = $('word-paper-sheet');
      const wmLayer = $('word-watermark-layer');
      const wmText = $('word-watermark-text');
      const lay = getLayout();
      if (!sheet) return;

      sheet.classList.remove('pg-border-single', 'pg-border-double', 'pg-border-accent', 'cols-2');
      if (lay.pageBorder && lay.pageBorder !== 'none') {
        sheet.classList.add(`pg-border-${lay.pageBorder}`);
      }
      if (Number(lay.cols) === 2) {
        sheet.classList.add('cols-2');
      }

      const isDark = sheet.classList.contains('dark-paper');
      if (!isDark && lay.pageColor && lay.pageColor !== '#FFFFFF') {
        sheet.style.backgroundColor = lay.pageColor;
      } else {
        sheet.style.backgroundColor = '';
      }

      const wm = String(lay.watermark || '').trim();
      if (wmLayer && wmText) {
        wmText.textContent = wm;
        wmLayer.classList.toggle('hidden', !wm);
      }

      if ($('word-lay-cols'))$('word-lay-cols').value = String(Number(lay.cols) === 2 ? 2 : 1);
      const designActive = Boolean((lay.pageBorder && lay.pageBorder !== 'none') || (lay.pageColor && lay.pageColor !== '#FFFFFF') || wm);
      if ($('word-btn-design'))$('word-btn-design').classList.toggle('active', designActive);
    }

    async function openDesignModal() {
      if (ctx.isExactDocxMode && ctx.isExactDocxMode()) {
        if (ctx.enterEditMode) await ctx.enterEditMode();
      }
      const lay = getLayout();
      selectedPageColorDraft = lay.pageColor || '#FFFFFF';
      if ($('word-des-border'))$('word-des-border').value = lay.pageBorder || 'none';
      if ($('word-des-watermark'))$('word-des-watermark').value = lay.watermark || '';
      if ($('word-des-colors')) {$('word-des-colors').querySelectorAll('[data-pgclr]').forEach((c) => {
          c.classList.toggle('active', c.getAttribute('data-pgclr').toUpperCase() === selectedPageColorDraft.toUpperCase());
        });
      }
      const m = $('word-design-modal');
      if (m) m.classList.remove('hidden');
    }

    function closeDesignModal() {
      const m = $('word-design-modal');
      if (m) m.classList.add('hidden');
    }

    function applyDesignFromModal() {
      const lay = getLayout();
      lay.pageBorder = ($('word-des-border') ?$('word-des-border').value : 'none') || 'none';
      lay.pageColor = selectedPageColorDraft || '#FFFFFF';
      lay.watermark = ($('word-des-watermark') ?$('word-des-watermark').value : '').trim();
      applyDesignToPaper();
      if (ctx.scheduleAutosave) ctx.scheduleAutosave();
      if (ctx.onLayoutOrContentChanged) ctx.onLayoutOrContentChanged();
      closeDesignModal();
      global.MicahApp.toast('Page Design updated', 'success', 1600);
    }
    function mountUI() {
      injectProUIStylesOnce();

      // 1. Replace native Heading <select> with touch-safe MS Word Styles Gallery button
      const nativeHdr = $('word-fmt-header');
      if (nativeHdr && !$('word-styles-btn')) {
        nativeHdr.classList.add('hidden');
        const stBtn = document.createElement('button');
        stBtn.id = 'word-styles-btn';
        stBtn.type = 'button';
        stBtn.className = 'word-picker-trigger';
        stBtn.title = 'Word Styles Gallery';
        stBtn.textContent = `${t('word.stylesBtn', 'Styles')} ▾`;
        nativeHdr.parentElement.insertBefore(stBtn, nativeHdr);
      }

      if (ctx.rootEl && !$('word-styles-popover')) {
        stylePopoverEl = document.createElement('div');
        stylePopoverEl.id = 'word-styles-popover';
        stylePopoverEl.className = 'word-picker-popover hidden no-print';
        ctx.rootEl.appendChild(stylePopoverEl);
      } else {
        stylePopoverEl = $('word-styles-popover');
      }

      // 2. Floating Selection Mini-Toolbar
      if (ctx.rootEl && !$('word-mini-toolbar')) {
        miniToolbarEl = document.createElement('div');
        miniToolbarEl.id = 'word-mini-toolbar';
        miniToolbarEl.className = 'word-mini-toolbar hidden no-print';
        miniToolbarEl.innerHTML = `
          <button type="button" class="word-mini-tb-btn" data-mini-fmt="bold"><strong>B</strong></button>
          <button type="button" class="word-mini-tb-btn" data-mini-fmt="italic"><em>I</em></button>
          <button type="button" class="word-mini-tb-btn" data-mini-fmt="underline"><u>U</u></button>
          <button type="button" class="word-mini-tb-btn" data-mini-act="hl">HL</button>
          <button type="button" class="word-mini-tb-btn" data-mini-act="font">Font</button>
          <button type="button" class="word-mini-tb-btn" data-mini-act="grow">A+</button>
          <button type="button" class="word-mini-tb-btn" data-mini-act="shrink">A-</button>
          <button type="button" class="word-mini-tb-btn" data-mini-act="clear">✕</button>
        `;
        ctx.rootEl.appendChild(miniToolbarEl);
      } else {
        miniToolbarEl = $('word-mini-toolbar');
      }

      // 3. Watermark & Footnotes preview containers inside paper sheet
      const sheet = $('word-paper-sheet');
      if (sheet) {
        if (!$('word-watermark-layer')) {
          const wm = document.createElement('div');
          wm.id = 'word-watermark-layer';
          wm.className = 'word-watermark-layer hidden';
          wm.innerHTML = '<span id="word-watermark-text" class="word-watermark-text"></span>';
          sheet.insertBefore(wm, sheet.firstChild);
        }
        if (!$('word-footnotes-box')) {
          const fnBox = document.createElement('div');
          fnBox.id = 'word-footnotes-box';
          fnBox.className = 'word-footnotes-box hidden';
          const ftr = $('word-paper-footer');
          if (ftr && ftr.parentElement === sheet) sheet.insertBefore(fnBox, ftr);
          else sheet.appendChild(fnBox);
        }
      }

      // 4. Add Pro buttons inside existing responsive .ribbon-row containers
      const insertRow = $('word-panel-insert') ? $('word-panel-insert').querySelector('.ribbon-row') : null;
      if (insertRow && !$('word-ins-footnote')) {
        const fnBtn = document.createElement('button');
        fnBtn.id = 'word-ins-footnote';
        fnBtn.type = 'button';
        fnBtn.className = 'rib-btn';
        fnBtn.textContent = `¹ ${t('word.insFootnote', '+ Footnote')}`;

        const tocBtn = document.createElement('button');
        tocBtn.id = 'word-ins-toc';
        tocBtn.type = 'button';
        tocBtn.className = 'rib-btn';
        tocBtn.textContent = `☰ ${t('word.insToc', '+ TOC')}`;

        insertRow.appendChild(fnBtn);
        insertRow.appendChild(tocBtn);
      }

      const layoutRow = $('word-panel-layout') ? $('word-panel-layout').querySelector('.ribbon-row') : null;
      if (layoutRow && !$('word-lay-cols')) {
        const colWrap = document.createElement('label');
        colWrap.className = 'rib-field';
        colWrap.innerHTML = `
          <span>${t('word.columns', 'Cols')}</span>
          <select id="word-lay-cols" class="ribbon-select">
            <option value="1" selected>1 Col</option>
            <option value="2">2 Cols</option>
          </select>
        `;
        const desBtn = document.createElement('button');
        desBtn.id = 'word-btn-design';
        desBtn.type = 'button';
        desBtn.className = 'rib-btn rib-btn-accent';
        desBtn.textContent = `🎨 ${t('word.pageDesign', 'Page Design')}`;

        layoutRow.appendChild(colWrap);
        layoutRow.appendChild(desBtn);
      }

      const viewRow = $('word-panel-view') ? $('word-panel-view').querySelector('.ribbon-row') : null;
      if (viewRow && !$('word-view-outline')) {
        const outBtn = document.createElement('button');
        outBtn.id = 'word-view-outline';
        outBtn.type = 'button';
        outBtn.className = 'rib-btn rib-btn-accent';
        outBtn.textContent = `☰ ${t('word.outlineBtn', 'Outline')}`;
        viewRow.appendChild(outBtn);
      }

      // 5. Document Outline Drawer & Page Design Modal
      if (ctx.rootEl && !$('word-outline-backdrop')) {
        const ob = document.createElement('div');
        ob.id = 'word-outline-backdrop';
        ob.className = 'word-outline-backdrop hidden no-print';
        ob.innerHTML = `
          <div class="word-outline-drawer">
            <div class="word-outline-hdr">
              <span>☰ ${t('word.outlineTitle', 'Document Outline')}</span>
              <button type="button" id="word-outline-close" style="background:none;border:none;color:#91A5BD;font-size:20px;cursor:pointer;">&times;</button>
            </div>
            <div id="word-outline-list" class="word-outline-list"></div>
          </div>
        `;
        ctx.rootEl.appendChild(ob);
      }

      if (ctx.rootEl && !$('word-design-modal')) {
        const dm = document.createElement('div');
        dm.id = 'word-design-modal';
        dm.className = 'word-hf-overlay hidden no-print';
        dm.innerHTML = `
          <div class="word-hf-card">
            <div class="word-hf-hdr">
              <span>🎨 ${t('word.designTitle', 'Page Design & Watermark')}</span>
              <button type="button" id="word-des-close" style="background:none;border:none;color:#91A5BD;font-size:20px;cursor:pointer;">&times;</button>
            </div>
            <div class="word-hf-body">
              <div class="word-hf-field">
                <label for="word-des-border">${t('word.pageBorder', 'Page Border')}</label>
                <select id="word-des-border" class="word-hf-select">
                  <option value="none">None</option>
                  <option value="single">Single Line</option>
                  <option value="double">Double Classic</option>
                  <option value="accent">MICAH Blue Accent</option>
                </select>
              </div>
              <div class="word-hf-field">
                <label>${t('word.pageColor', 'Page Color')}</label>
                <div id="word-des-colors" class="word-pgclr-row">
                  ${PAGE_COLOR_SWATCHES.map((sw) => `
                    <button type="button" class="word-pgclr-chip" data-pgclr="${sw.hex}" title="${sw.label}" style="background:${sw.hex};"></button>
                  `).join('')}
                </div>
              </div>
              <div class="word-hf-field">
                <label for="word-des-watermark">${t('word.watermarkLabel', 'Watermark Text (blank to remove)')}</label>
                <input type="text" id="word-des-watermark" class="word-hf-input" placeholder="e.g. DRAFT / CONFIDENTIAL / ረቂቅ" />
              </div>
            </div>
            <div class="word-hf-ftr">
              <button type="button" id="word-des-reset" class="word-hf-btn">${t('word.resetDesign', 'Reset')}</button>
              <button type="button" id="word-des-apply" class="word-hf-btn lime">${t('word.applyDesign', 'Apply Design')}</button>
            </div>
          </div>
        `;
        ctx.rootEl.appendChild(dm);
      }

      // Wire focus-safe interactions
      const noSteal = (el) => {
        if (!el) return;
        el.addEventListener('mousedown', (e) => e.preventDefault());
        el.addEventListener('pointerdown', (e) => e.preventDefault());
      };

      const stBtn = $('word-styles-btn');
      [stBtn, stylePopoverEl, miniToolbarEl].forEach(noSteal);

      if (stBtn) stBtn.addEventListener('click', () => openStylePopover(stBtn));
      if (stylePopoverEl) {
        stylePopoverEl.addEventListener('click', (e) => {
          const item = e.target.closest('[data-word-style]');
          if (!item) return;
          const sid = item.getAttribute('data-word-style');
          applyNamedStyle(sid);
          closeStylePopover();
        });
      }

      if (miniToolbarEl) {
        miniToolbarEl.addEventListener('click', (e) => {
          const q = getQuill();
          if (!q) return;
          const fmtBtn = e.target.closest('[data-mini-fmt]');
          if (fmtBtn) {
            const key = fmtBtn.getAttribute('data-mini-fmt');
            const sel = q.getSelection() || (ctx.getSafeSelection ? ctx.getSafeSelection() : null);
            if (!sel || sel.length <= 0) return;
            const cur = q.getFormat(sel.index, sel.length);
            q.formatText(sel.index, sel.length, key, !cur[key], 'user');
            updateMiniToolbarForSelection(sel);
            return;
          }
          const actBtn = e.target.closest('[data-mini-act]');
          if (!actBtn) return;
          const act = actBtn.getAttribute('data-mini-act');
          const sel = q.getSelection() || (ctx.getSafeSelection ? ctx.getSafeSelection() : null);
          if (!sel || sel.length <= 0) return;

          if (act === 'hl') {
            const cur = q.getFormat(sel.index, sel.length);
            q.formatText(sel.index, sel.length, 'background', cur.background ? false : '#FFF59D', 'user');
            updateMiniToolbarForSelection(sel);
          } else if (act === 'font' && ctx.openFontPicker) {
            ctx.openFontPicker(actBtn);
          } else if (act === 'grow' && ctx.stepFontSize) {
            ctx.stepFontSize(+1);
          } else if (act === 'shrink' && ctx.stepFontSize) {
            ctx.stepFontSize(-1);
          } else if (act === 'clear') {
            q.removeFormat(sel.index, sel.length, 'user');
            hideMiniToolbar();
          }
        });
      }

      const wireBtn = (id, fn) => {
        const el = $(id);
        if (!el) return;
        el.addEventListener('mousedown', (e) => e.preventDefault());
        el.addEventListener('click', fn);
      };

      wireBtn('word-ins-footnote', insertFootnote);
      wireBtn('word-ins-toc', insertTableOfContents);
      wireBtn('word-btn-design', openDesignModal);
      wireBtn('word-view-outline', openOutlineDrawer);
      wireBtn('word-outline-close', closeOutlineDrawer);
      wireBtn('word-des-close', closeDesignModal);
      wireBtn('word-des-apply', applyDesignFromModal);
      wireBtn('word-des-reset', () => {
        const lay = getLayout();
        lay.pageBorder = 'none';
        lay.pageColor = '#FFFFFF';
        lay.watermark = '';
        applyDesignToPaper();
        if (ctx.scheduleAutosave) ctx.scheduleAutosave();
        closeDesignModal();
      });

      if ($('word-lay-cols')) {
        $('word-lay-cols').addEventListener('change', (e) => {
          const lay = getLayout();
          lay.cols = Number(e.target.value) === 2 ? 2 : 1;
          applyDesignToPaper();
          if (ctx.scheduleAutosave) ctx.scheduleAutosave();
          if (ctx.onLayoutOrContentChanged) ctx.onLayoutOrContentChanged();
        });
      }

      if ($('word-des-colors')) {
        $('word-des-colors').addEventListener('click', (e) => {
          const chip = e.target.closest('[data-pgclr]');
          if (!chip) return;
          selectedPageColorDraft = chip.getAttribute('data-pgclr');
          $('word-des-colors').querySelectorAll('[data-pgclr]').forEach((c) => c.classList.toggle('active', c === chip));
        });
      }

      if ($('word-design-modal')) {
        $('word-design-modal').addEventListener('click', (e) => {
          if (e.target === $('word-design-modal')) closeDesignModal();
        });
      }

      if ($('word-outline-backdrop')) {
        $('word-outline-backdrop').addEventListener('click', (e) => {
          if (e.target === $('word-outline-backdrop')) { closeOutlineDrawer(); return; }
          const item = e.target.closest('[data-outline-idx]');
          if (item) jumpToOutlineHeading(Number(item.getAttribute('data-outline-idx')));
        });
      }

      // Click on inline footnote or footnotes preview strip to edit it
      const q = getQuill();
      if (q && q.root) {
        q.root.addEventListener('click', (e) => {
          const fnSup = e.target.closest('sup.word-fn-ref');
          if (fnSup) editFootnoteElement(fnSup);
        });
      }
      if ($('word-footnotes-box')) {
        $('word-footnotes-box').addEventListener('click', (e) => {
          const row = e.target.closest('[data-fn-idx]');
          if (!row || !getQuill()) return;
          const idx = Number(row.getAttribute('data-fn-idx'));
          const refs = getQuill().root.querySelectorAll('sup.word-fn-ref');
          if (refs[idx]) editFootnoteElement(refs[idx]);
        });
      }

      docOutsideHandler = (e) => {
        if (stylePopoverOpen && stylePopoverEl && !stylePopoverEl.contains(e.target) && !e.target.closest('#word-styles-btn')) {
          closeStylePopover();
        }
      };
      document.addEventListener('pointerdown', docOutsideHandler);

      applyDesignToPaper();
      refreshFootnotesPreview();
    }

    function syncStyleLabelFromSelection(range) {
      const q = getQuill();
      const btn = $('word-styles-btn');
      if (!q || !btn || !range) return;
      const fmt = q.getFormat(range.index, range.length);
      if (fmt.blockquote) btn.textContent = 'Quote ▾';
      else if (fmt.header === 1) btn.textContent = 'Heading 1 ▾';
      else if (fmt.header === 2) btn.textContent = 'Heading 2 ▾';
      else if (fmt.header === 3) btn.textContent = 'Heading 3 ▾';
      else btn.textContent = 'Normal ▾';
    }

    function onSelectionChange(range) {
      syncStyleLabelFromSelection(range);
      updateMiniToolbarForSelection(range);
    }

    function handleBack() {
      if (stylePopoverOpen) { closeStylePopover(); return true; }
      if ($('word-outline-backdrop') && !$('word-outline-backdrop').classList.contains('hidden')) {
        closeOutlineDrawer();
        return true;
      }
      if ($('word-design-modal') && !$('word-design-modal').classList.contains('hidden')) {
        closeDesignModal();
        return true;
      }
      return false;
    }

    function destroy() {
      closeStylePopover();
      closeOutlineDrawer();
      closeDesignModal();
      hideMiniToolbar();
      if (fnRefreshTimer) { clearTimeout(fnRefreshTimer); fnRefreshTimer = null; }
      if (docOutsideHandler) {
        document.removeEventListener('pointerdown', docOutsideHandler);
        docOutsideHandler = null;
      }
      stylePopoverEl = null;
      miniToolbarEl = null;
    }

    return {
      mountUI,
      destroy,
      onSelectionChange,
      onTextChange: scheduleFootnotesRefresh,
      refreshFootnotesPreview,
      applyDesignToPaper,
      openOutlineDrawer,
      closeOutlineDrawer,
      openDesignModal,
      closeDesignModal,
      insertFootnote,
      insertTableOfContents,
      handleBack
    };
  }

  global.MicahWordModules = global.MicahWordModules || {};
  global.MicahWordModules.proUI = {
    STYLES_GALLERY,
    PAGE_COLOR_SWATCHES,
    extractHeadings,
    registerQuillProBlots,
    createController
  };
})(typeof window !== 'undefined' ? window : globalThis);

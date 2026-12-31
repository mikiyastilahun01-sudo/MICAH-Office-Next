/**
 * MICAH Office Next — Word Studio Pagination, Page/Section Breaks & Ruler Module
 * Provides real MS Word-style visual page separation (zero text overlap),
 * Page Break & Section Break Quill Blots, per-section layout metadata,
 * horizontal margin ruler, live "Page X of Y" tracking, and automatic
 * Lightweight Performance Mode for large (30+ page) documents.
 */
(function (global) {
  'use strict';

  const PAGE_DIMENSIONS_PX = {
    a4: { w: 794, h: 1123, inchesW: 8.27 },
    letter: { w: 816, h: 1056, inchesW: 8.5 },
    legal: { w: 816, h: 1344, inchesW: 8.5 }
  };

  const MARGIN_PX = {
    narrow: { top: 44, bottom: 44, side: 44 },
    normal: { top: 72, bottom: 72, side: 64 },
    wide: { top: 88, bottom: 88, side: 96 }
  };

  const PAGE_GAP_PX = 36;
  const LIGHTWEIGHT_PAGE_THRESHOLD = 30;
  let breaksRegistered = false;

  if (global.MicahI18n && typeof global.MicahI18n.extendDictionary === 'function') {
    global.MicahI18n.extendDictionary(
      {
        'word.insPageBreak': '+ Page Break',
        'word.insSectionBreak': '+ Section',
        'word.secModalTitle': 'Insert Section Break (Next Page)',
        'word.secOrient': 'Next Section Orientation',
        'word.secCols': 'Columns',
        'word.secHeader': 'Section Header (optional)',
        'word.secFooter': 'Section Footer (optional)',
        'word.secInsertBtn': 'Insert Section Break',
        'word.toggleRuler': 'Ruler',
        'word.pageModeLabel': 'Paged View'
      },
      {
        'word.insPageBreak': '+ የገጽ መለያ',
        'word.insSectionBreak': '+ ክፍል (Section)',
        'word.secModalTitle': 'አዲስ ክፍል (Section Break) አስገባ',
        'word.secOrient': 'የቀጣዩ ክፍል አቅጣጫ',
        'word.secCols': 'ዓምዶች (Columns)',
        'word.secHeader': 'የክፍሉ ራስጌ (አማራጭ)',
        'word.secFooter': 'የክፍሉ ግርጌ (አማራጭ)',
        'word.secInsertBtn': 'Section Break አስገባ',
        'word.toggleRuler': 'ማስመሪያ (Ruler)',
        'word.pageModeLabel': 'የገጽ ዕይታ'
      }
    );
  }

  function getPageMetrics(layoutState, renderedSheetWidth) {
    const sizeKey = (layoutState && layoutState.size) || 'a4';
    const orient = (layoutState && layoutState.orient) || 'portrait';
    const marginKey = (layoutState && layoutState.margin) || 'normal';
    const base = PAGE_DIMENSIONS_PX[sizeKey] || PAGE_DIMENSIONS_PX.a4;
    const mBase = MARGIN_PX[marginKey] || MARGIN_PX.normal;

    const fullW = orient === 'landscape' ? base.h : base.w;
    const fullH = orient === 'landscape' ? base.w : base.h;
    const sheetW = Math.max(280, renderedSheetWidth || fullW);
    const scale = Math.min(1, sheetW / fullW);

    const pageH = Math.max(380, Math.round(fullH * scale));
    const padTop = Math.round(mBase.top * scale);
    const padBottom = Math.round(mBase.bottom * scale);
    const padSide = Math.round(mBase.side * scale);
    const usableH = Math.max(220, pageH - padTop - padBottom);

    return {
      fullW,
      fullH,
      sheetW,
      scale,
      pageH,
      usableH,
      padTop,
      padBottom,
      padSide,
      inchesW: orient === 'landscape' ? Number((base.inchesW * (base.h / base.w)).toFixed(2)) : base.inchesW
    };
  }

  function registerQuillBreakBlots(Quill) {
    if (breaksRegistered || !Quill) return;
    const BlockEmbed = Quill.import('blots/block/embed');

    class PageBreakBlot extends BlockEmbed {
      static create() {
        const node = super.create();
        node.setAttribute('contenteditable', 'false');
        node.setAttribute('data-break', 'page');
        node.innerHTML = '<span class="word-break-pill">Page Break</span>';
        return node;
      }

      static value() {
        return true;
      }
    }
    PageBreakBlot.blotName = 'pageBreak';
    PageBreakBlot.tagName = 'div';
    PageBreakBlot.className = 'word-page-break';
    Quill.register(PageBreakBlot, true);

    class SectionBreakBlot extends BlockEmbed {
      static create(val) {
        const node = super.create();
        const cfg = (val && typeof val === 'object') ? val : {};
        const orient = cfg.orient === 'landscape' ? 'landscape' : 'portrait';
        const cols = cfg.cols === 2 || String(cfg.cols) === '2' ? '2' : '1';
        const header = String(cfg.header || '').trim();
        const footer = String(cfg.footer || '').trim();

        node.setAttribute('contenteditable', 'false');
        node.setAttribute('data-break', 'section');
        node.setAttribute('data-orient', orient);
        node.setAttribute('data-cols', cols);
        if (header) node.setAttribute('data-header', header);
        if (footer) node.setAttribute('data-footer', footer);

        const parts = ['Section Break (Next Page)', orient === 'landscape' ? 'Landscape' : 'Portrait'];
        if (cols === '2') parts.push('2 Cols');
        if (header) parts.push('Hdr');
        node.innerHTML = `<span class="word-break-pill section">${parts.join(' • ')}</span>`;
        return node;
      }

      static value(node) {
        return {
          orient: node.getAttribute('data-orient') || 'portrait',
          cols: Number(node.getAttribute('data-cols') || 1),
          header: node.getAttribute('data-header') || '',
          footer: node.getAttribute('data-footer') || ''
        };
      }
    }
    SectionBreakBlot.blotName = 'sectionBreak';
    SectionBreakBlot.tagName = 'div';
    SectionBreakBlot.className = 'word-section-break';
    Quill.register(SectionBreakBlot, true);

    breaksRegistered = true;
  }

  function injectPaginationStylesOnce() {
    if (typeof document === 'undefined' || document.getElementById('micah-word-pagination-css')) return;
    const style = document.createElement('style');
    style.id = 'micah-word-pagination-css';
    style.textContent = `
      /* Horizontal Word Ruler */
      .word-ruler-bar {
        height: 22px; background: #091B3A; border-bottom: 1px solid rgba(0, 200, 240, 0.22);
        display: flex; align-items: flex-end; justify-content: center; flex-shrink: 0;
        overflow: hidden; user-select: none; padding: 0 10px;
      }
      .word-ruler-bar.hidden { display: none !important; }
      .word-ruler-track {
        position: relative; width: 100%; max-width: 820px; height: 18px;
        background: #0D2349; border-radius: 3px 3px 0 0; overflow: hidden;
      }
      .word-ruler-margin {
        position: absolute; top: 0; bottom: 0; background: rgba(145, 165, 189, 0.22);
      }
      .word-ruler-margin.left { left: 0; border-right: 1.5px solid #00C8F0; }
      .word-ruler-margin.right { right: 0; border-left: 1.5px solid #00C8F0; }
      .word-ruler-ticks {
        position: absolute; inset: 0; display: flex; justify-content: space-between; align-items: flex-end;
        padding: 0 4px; font-size: 9px; color: #91A5BD; font-weight: 600; pointer-events: none;
      }
      .word-ruler-tick { display: flex; flex-direction: column; align-items: center; line-height: 1; }
      .word-ruler-tick::after { content: ''; width: 1px; height: 5px; background: rgba(145,165,189,0.55); margin-top: 2px; }

      /* Visual Page Gap Layer (Zero Text Overlap) */
      .word-page-guides {
        position: absolute; inset: 0; pointer-events: none; z-index: 3; overflow: visible;
      }
      .word-page-gap-band {
        position: absolute; left: -1px; right: -1px; height: ${PAGE_GAP_PX}px;
        background: #051024;
        border-top: 1px solid rgba(0, 200, 240, 0.25);
        border-bottom: 1px solid rgba(0, 200, 240, 0.25);
        box-shadow: inset 0 6px 8px -6px rgba(0, 0, 0, 0.7), inset 0 -6px 8px -6px rgba(0, 0, 0, 0.7);
        display: flex; align-items: center; justify-content: space-between;
        padding: 0 14px; box-sizing: border-box;
      }
      .word-page-gap-tag {
        font-size: 10px; font-weight: 700; color: #91A5BD; letter-spacing: 0.3px;
        background: #0C2144; border: 1px solid rgba(0, 200, 240, 0.3);
        padding: 2px 8px; border-radius: 999px;
      }
      .word-page-gap-tag.next { color: #00C8F0; }
      .word-page-lite-line {
        position: absolute; left: 0; right: 0; height: 0;
        border-top: 1.5px dashed rgba(22, 139, 255, 0.45);
        display: flex; justify-content: flex-end;
      }
      .word-page-lite-line span {
        transform: translateY(-50%); background: #0C2144; color: #00C8F0;
        font-size: 9.5px; font-weight: 700; padding: 1px 7px; border-radius: 999px;
      }

      /* Manual Page Break & Section Break Blots inside Quill */
      .ql-editor .word-page-break,
      .ql-editor .word-section-break {
        position: relative;
        height: 30px;
        margin: 14px -22px;
        background: #051024;
        border-top: 1.5px dashed rgba(0, 200, 240, 0.55);
        border-bottom: 1.5px dashed rgba(0, 200, 240, 0.55);
        box-shadow: inset 0 5px 7px -5px rgba(0, 0, 0, 0.65), inset 0 -5px 7px -5px rgba(0, 0, 0, 0.65);
        display: flex; align-items: center; justify-content: center;
        user-select: none; cursor: default;
      }
      .ql-editor .word-section-break {
        border-top-color: rgba(150, 255, 0, 0.65);
        border-bottom-color: rgba(150, 255, 0, 0.65);
      }
      .word-break-pill {
        font-size: 10px; font-weight: 700; letter-spacing: 0.4px; text-transform: uppercase;
        color: #00C8F0; background: #0C2144; border: 1px solid rgba(0, 200, 240, 0.45);
        padding: 2px 10px; border-radius: 999px;
      }
      .word-break-pill.section {
        color: #96FF00; border-color: rgba(150, 255, 0, 0.5);
      }

      /* Floating Page Pill while Scrolling */
      .word-page-float-pill {
        position: fixed; right: 14px; bottom: 40px; z-index: 40;
        background: rgba(12, 33, 68, 0.92); color: #F5FAFF;
        border: 1px solid rgba(0, 200, 240, 0.4); border-radius: 999px;
        padding: 4px 11px; font-size: 11px; font-weight: 700; pointer-events: none;
        opacity: 0; transition: opacity 0.2s ease;
      }
      .word-page-float-pill.visible { opacity: 1; }

      /* Section Break Modal */
      .word-sec-overlay {
        position: fixed; inset: 0; z-index: 950; background: rgba(4, 12, 28, 0.86);
        display: flex; align-items: center; justify-content: center; padding: 14px;
      }
      .word-sec-overlay.hidden { display: none !important; }

      @media print {
        .word-ruler-bar, .word-page-guides, .word-page-float-pill { display: none !important; }
        .ql-editor .word-page-break, .ql-editor .word-section-break {
          height: 0 !important; margin: 0 !important; border: none !important;
          background: transparent !important; box-shadow: none !important;
          page-break-after: always !important; break-after: page !important;
          overflow: hidden !important;
        }
        .ql-editor .word-page-break *, .ql-editor .word-section-break * { display: none !important; }
      }
    `;
    document.head.appendChild(style);
  }
  function createController(ctx) {
    let totalPages = 1;
    let currentPage = 1;
    let rulerVisible = true;
    let pagedVisualEnabled = true;
    let lightweightMode = false;
    let userForcedFullMode = false;
    let pageStartOffsets = [0]; // Y offsets inside paper sheet for each page (1-based index - 1)
    let recomputeTimer = null;
    let rafId = 0;
    let scrollPillTimer = null;
    let viewportScrollHandler = null;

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
      return ctx.getLayoutState ? ctx.getLayoutState() : { size: 'a4', orient: 'portrait', margin: 'normal' };
    }

    function getHeaderFooter() {
      return ctx.getHeaderFooterState ? ctx.getHeaderFooterState() : {};
    }

    function clearPushedMargins(editorEl) {
      if (!editorEl) return;
      const pushed = editorEl.querySelectorAll('[data-micah-pg-push="1"]');
      for (let i = 0; i < pushed.length; i++) {
        pushed[i].style.marginTop = '';
        pushed[i].removeAttribute('data-micah-pg-push');
      }
    }

    function updateRuler() {
      const bar = $('word-ruler-bar');
      if (!bar) return;
      bar.classList.toggle('hidden', !rulerVisible);
      if (!rulerVisible) return;

      const layout = getLayout();
      const sheet = $('word-paper-sheet');
      const m = getPageMetrics(layout, sheet ? sheet.clientWidth : 0);

      const leftEl = $('word-ruler-m-left');
      const rightEl = $('word-ruler-m-right');
      const ticksEl = $('word-ruler-ticks');

      const marginPct = Math.max(4, Math.min(20, (m.padSide / Math.max(1, m.sheetW)) * 100));
      if (leftEl) leftEl.style.width = `${marginPct.toFixed(1)}%`;
      if (rightEl) rightEl.style.width = `${marginPct.toFixed(1)}%`;

      if (ticksEl) {
        const maxTick = Math.max(6, Math.round(m.inchesW));
        let html = '';
        for (let i = 0; i <= maxTick; i++) {
          html += `<span class="word-ruler-tick">${i}</span>`;
        }
        ticksEl.innerHTML = html;
      }
    }

    function recomputePagesNow() {
      const q = getQuill();
      const sheet = $('word-paper-sheet');
      const guides = $('word-page-guides');
      if (!q || !sheet || !guides) return;
      if (ctx.isExactDocxMode && ctx.isExactDocxMode()) {
        guides.innerHTML = '';
        return;
      }

      const editorEl = q.root;
      clearPushedMargins(editorEl);
      guides.innerHTML = '';

      if (!pagedVisualEnabled) {
        totalPages = Math.max(1, editorEl.querySelectorAll('.word-page-break, .word-section-break').length + 1);
        pageStartOffsets = [0];
        currentPage = 1;
        notifyStats();
        return;
      }

      const layout = getLayout();
      const metrics = getPageMetrics(layout, sheet.clientWidth);
      const editorOffsetInSheet = editorEl.offsetTop || 0;
      const estimatedPages = Math.max(1, Math.ceil(editorEl.scrollHeight / Math.max(200, metrics.usableH)));

      lightweightMode = !userForcedFullMode && estimatedPages > LIGHTWEIGHT_PAGE_THRESHOLD;

      if (lightweightMode) {
        totalPages = estimatedPages;
        pageStartOffsets = [];
        const frag = document.createDocumentFragment();
        const maxMarkers = Math.min(totalPages, 120);
        for (let p = 1; p < maxMarkers; p++) {
          const y = editorOffsetInSheet + p * metrics.usableH;
          pageStartOffsets.push(y);
          const line = document.createElement('div');
          line.className = 'word-page-lite-line';
          line.style.top = `${y}px`;
          line.innerHTML = `<span>Page ${p + 1}</span>`;
          frag.appendChild(line);
        }
        pageStartOffsets.unshift(0);
        guides.appendChild(frag);
        syncCurrentPageFromViewport();
        notifyStats();
        return;
      }

      // Full MS Word-style zero-overlap visual pagination
      const children = Array.from(editorEl.children);
      const hf = getHeaderFooter();
      const gapMarkers = [];
      pageStartOffsets = [0];

      let pageNum = 1;
      let pageContentStartY = children.length > 0 ? children[0].offsetTop : 0;
      let blocksOnCurrentPage = 0;

      for (let i = 0; i < children.length; i++) {
        const el = children[i];
        const isManualBreak = el.classList.contains('word-page-break') || el.classList.contains('word-section-break');

        if (isManualBreak) {
          pageNum += 1;
          pageContentStartY = el.offsetTop + el.offsetHeight;
          pageStartOffsets.push(editorOffsetInSheet + pageContentStartY);
          blocksOnCurrentPage = 0;
          continue;
        }

        const elTop = el.offsetTop;
        const elH = el.offsetHeight;
        const elBottom = elTop + elH;
        const pageLimitY = pageContentStartY + metrics.usableH;

        if (blocksOnCurrentPage > 0 && elBottom > pageLimitY && elH < metrics.usableH * 0.92) {
          const remainder = Math.max(0, pageLimitY - elTop);
          const pushPx = Math.round(remainder + PAGE_GAP_PX);
          el.style.marginTop = `${pushPx}px`;
          el.setAttribute('data-micah-pg-push', '1');

          const gapYInSheet = editorOffsetInSheet + pageLimitY;
          gapMarkers.push({
            y: gapYInSheet,
            prevPage: pageNum,
            nextPage: pageNum + 1
          });

          pageNum += 1;
          pageContentStartY = el.offsetTop;
          pageStartOffsets.push(editorOffsetInSheet + pageContentStartY);
          blocksOnCurrentPage = 1;
        } else {
          blocksOnCurrentPage += 1;
        }
      }

      totalPages = Math.max(1, pageNum);

      // Keep paper tall enough to show at least 1 complete page cleanly
      const minFullSheetH = Math.max(metrics.pageH, 520);
      sheet.style.minHeight = `${minFullSheetH}px`;

      const frag = document.createDocumentFragment();
      for (let g = 0; g < gapMarkers.length; g++) {
        const m = gapMarkers[g];
        const band = document.createElement('div');
        band.className = 'word-page-gap-band';
        band.style.top = `${m.y}px`;
        const footerPreview = hf.footerText ? ` • ${hf.footerText.slice(0, 20)}` : '';
        band.innerHTML = `
          <span class="word-page-gap-tag">Page ${m.prevPage}${footerPreview}</span>
          <span class="word-page-gap-tag next">Page ${m.nextPage} / ${totalPages}</span>
        `;
        frag.appendChild(band);
      }
      guides.appendChild(frag);

      updateRuler();
      syncCurrentPageFromViewport();
      notifyStats();
    }

    function scheduleRecompute(delayMs = 110) {
      if (recomputeTimer) clearTimeout(recomputeTimer);
      recomputeTimer = setTimeout(() => {
        recomputeTimer = null;
        if (rafId) global.cancelAnimationFrame(rafId);
        rafId = global.requestAnimationFrame(() => {
          rafId = 0;
          recomputePagesNow();
        });
      }, delayMs);
    }

    function syncCurrentPageFromViewport(showPill = false) {
      const vp = $('word-viewport');
      if (!vp || pageStartOffsets.length === 0) return;
      const scrollY = vp.scrollTop + 90;
      let pg = 1;
      for (let i = 0; i < pageStartOffsets.length; i++) {
        if (scrollY >= pageStartOffsets[i]) pg = i + 1;
        else break;
      }
      currentPage = Math.max(1, Math.min(totalPages, pg));
      notifyStats();

      if (showPill && totalPages > 1) {
        const pill = $('word-page-float-pill');
        if (pill) {
          pill.textContent = `Page ${currentPage} of ${totalPages}`;
          pill.classList.add('visible');
          if (scrollPillTimer) clearTimeout(scrollPillTimer);
          scrollPillTimer = setTimeout(() => pill.classList.remove('visible'), 1100);
        }
      }
    }

    function notifyStats() {
      if (typeof ctx.onPageStatsChanged === 'function') {
        ctx.onPageStatsChanged({
          currentPage,
          totalPages,
          lightweightMode,
          pagedVisualEnabled
        });
      }
    }

    function insertPageBreak() {
      const q = getQuill();
      if (!q) return;
      if (ctx.isExactDocxMode && ctx.isExactDocxMode()) {
        if (ctx.enterEditMode) ctx.enterEditMode();
        return;
      }
      const sel = ctx.getSafeSelection ? ctx.getSafeSelection() : { index: 0, length: 0 };
      q.focus();
      q.insertText(sel.index, '\n', 'user');
      q.insertEmbed(sel.index + 1, 'pageBreak', true, 'user');
      q.insertText(sel.index + 2, '\n', 'user');
      q.setSelection(sel.index + 3, 0, 'silent');
      scheduleRecompute(40);
      if (global.MicahApp) global.MicahApp.toast('Page Break inserted', 'success', 1500);
    }

    function insertSectionBreak(opts = {}) {
      const q = getQuill();
      if (!q) return;
      if (ctx.isExactDocxMode && ctx.isExactDocxMode()) {
        if (ctx.enterEditMode) ctx.enterEditMode();
        return;
      }
      const sel = ctx.getSafeSelection ? ctx.getSafeSelection() : { index: 0, length: 0 };
      const payload = {
        orient: opts.orient === 'landscape' ? 'landscape' : 'portrait',
        cols: Number(opts.cols) === 2 ? 2 : 1,
        header: String(opts.header || '').trim(),
        footer: String(opts.footer || '').trim()
      };
      q.focus();
      q.insertText(sel.index, '\n', 'user');
      q.insertEmbed(sel.index + 1, 'sectionBreak', payload, 'user');
      q.insertText(sel.index + 2, '\n', 'user');
      q.setSelection(sel.index + 3, 0, 'silent');
      scheduleRecompute(40);
      if (global.MicahApp) global.MicahApp.toast('Section Break inserted', 'success', 1600);
    }

    function openSectionModal() {
      const m = $('word-sec-modal');
      if (!m) return;
      if ($('word-sec-orient')) $('word-sec-orient').value = getLayout().orient || 'portrait';
      if ($('word-sec-cols')) $('word-sec-cols').value = '1';
      if ($('word-sec-header')) $('word-sec-header').value = '';
      if ($('word-sec-footer')) $('word-sec-footer').value = '';
      m.classList.remove('hidden');
    }

    function closeSectionModal() {
      const m = $('word-sec-modal');
      if (m) m.classList.add('hidden');
    }

    function toggleRuler() {
      rulerVisible = !rulerVisible;
      updateRuler();
      if ($('word-view-ruler')) $('word-view-ruler').classList.toggle('active', rulerVisible);
    }

    function togglePagedVisual() {
      pagedVisualEnabled = !pagedVisualEnabled;
      recomputePagesNow();
      if ($('word-view-paged')) $('word-view-paged').classList.toggle('active', pagedVisualEnabled);
    }
    function mountUI() {
      injectPaginationStylesOnce();

      const viewport = $('word-viewport');
      const sheet = $('word-paper-sheet');

      // 1. Insert Horizontal Word Ruler above document viewport
      if (viewport && viewport.parentElement && !$('word-ruler-bar')) {
        const ruler = document.createElement('div');
        ruler.id = 'word-ruler-bar';
        ruler.className = 'word-ruler-bar no-print';
        ruler.innerHTML = `
          <div class="word-ruler-track">
            <div id="word-ruler-m-left" class="word-ruler-margin left"></div>
            <div id="word-ruler-m-right" class="word-ruler-margin right"></div>
            <div id="word-ruler-ticks" class="word-ruler-ticks"></div>
          </div>
        `;
        viewport.parentElement.insertBefore(ruler, viewport);
      }

      // 2. Insert Page Guides overlay layer inside paper sheet
      if (sheet && !$('word-page-guides')) {
        const guides = document.createElement('div');
        guides.id = 'word-page-guides';
        guides.className = 'word-page-guides no-print';
        sheet.appendChild(guides);
      }

      // 3. Insert floating scroll page indicator pill
      if (ctx.rootEl && !$('word-page-float-pill')) {
        const pill = document.createElement('div');
        pill.id = 'word-page-float-pill';
        pill.className = 'word-page-float-pill no-print';
        ctx.rootEl.appendChild(pill);
      }

      // 4. Add Page Break & Section Break buttons into Insert & Layout ribbon rows
      const insertRow = $('word-panel-insert') ? $('word-panel-insert').querySelector('.ribbon-row') : null;
      if (insertRow && !$('word-ins-pagebreak')) {
        const pbBtn = document.createElement('button');
        pbBtn.id = 'word-ins-pagebreak';
        pbBtn.type = 'button';
        pbBtn.className = 'rib-btn rib-btn-accent';
        pbBtn.textContent = `⤓ ${t('word.insPageBreak', '+ Page Break')}`;

        const sbBtn = document.createElement('button');
        sbBtn.id = 'word-ins-secbreak';
        sbBtn.type = 'button';
        sbBtn.className = 'rib-btn';
        sbBtn.style.borderColor = 'rgba(150,255,0,0.5)';
        sbBtn.style.color = '#96FF00';
        sbBtn.textContent = `§ ${t('word.insSectionBreak', '+ Section')}`;

        insertRow.appendChild(pbBtn);
        insertRow.appendChild(sbBtn);
      }

      const viewRow = $('word-panel-view') ? $('word-panel-view').querySelector('.ribbon-row') : null;
      if (viewRow && !$('word-view-ruler')) {
        const rBtn = document.createElement('button');
        rBtn.id = 'word-view-ruler';
        rBtn.type = 'button';
        rBtn.className = 'rib-btn active';
        rBtn.textContent = `📏 ${t('word.toggleRuler', 'Ruler')}`;

        const pBtn = document.createElement('button');
        pBtn.id = 'word-view-paged';
        pBtn.type = 'button';
        pBtn.className = 'rib-btn active';
        pBtn.textContent = `📄 ${t('word.pageModeLabel', 'Paged View')}`;

        viewRow.appendChild(rBtn);
        viewRow.appendChild(pBtn);
      }

      // 5. Inject Section Break Config Modal
      if (ctx.rootEl && !$('word-sec-modal')) {
        const modal = document.createElement('div');
        modal.id = 'word-sec-modal';
        modal.className = 'word-sec-overlay hidden no-print';
        modal.innerHTML = `
          <div class="word-hf-card">
            <div class="word-hf-hdr">
              <span>§ ${t('word.secModalTitle', 'Insert Section Break (Next Page)')}</span>
              <button type="button" id="word-sec-close" style="background:none;border:none;color:#91A5BD;font-size:20px;cursor:pointer;">&times;</button>
            </div>
            <div class="word-hf-body">
              <div class="word-hf-row">
                <div class="word-hf-field" style="flex:1;">
                  <label for="word-sec-orient">${t('word.secOrient', 'Next Section Orientation')}</label>
                  <select id="word-sec-orient" class="word-hf-select">
                    <option value="portrait">Portrait</option>
                    <option value="landscape">Landscape</option>
                  </select>
                </div>
                <div class="word-hf-field" style="width:110px;">
                  <label for="word-sec-cols">${t('word.secCols', 'Columns')}</label>
                  <select id="word-sec-cols" class="word-hf-select">
                    <option value="1">1 Col</option>
                    <option value="2">2 Cols</option>
                  </select>
                </div>
              </div>
              <div class="word-hf-field">
                <label for="word-sec-header">${t('word.secHeader', 'Section Header (optional)')}</label>
                <input type="text" id="word-sec-header" class="word-hf-input" placeholder="Leave blank to inherit" />
              </div>
              <div class="word-hf-field">
                <label for="word-sec-footer">${t('word.secFooter', 'Section Footer (optional)')}</label>
                <input type="text" id="word-sec-footer" class="word-hf-input" placeholder="Leave blank to inherit" />
              </div>
            </div>
            <div class="word-hf-ftr">
              <button type="button" id="word-sec-cancel" class="word-hf-btn">Cancel</button>
              <button type="button" id="word-sec-confirm" class="word-hf-btn lime">${t('word.secInsertBtn', 'Insert Section Break')}</button>
            </div>
          </div>
        `;
        ctx.rootEl.appendChild(modal);
      }

      // Wire events (mousedown preventDefault keeps Quill selection intact)
      const wireBtn = (id, fn) => {
        const el = $(id);
        if (!el) return;
        el.addEventListener('mousedown', (e) => e.preventDefault());
        el.addEventListener('click', fn);
      };

      wireBtn('word-ins-pagebreak', insertPageBreak);
      wireBtn('word-ins-secbreak', openSectionModal);
      wireBtn('word-view-ruler', toggleRuler);
      wireBtn('word-view-paged', togglePagedVisual);
      wireBtn('word-sec-close', closeSectionModal);
      wireBtn('word-sec-cancel', closeSectionModal);
      wireBtn('word-sec-confirm', () => {
        const opts = {
          orient: $('word-sec-orient') ? $('word-sec-orient').value : 'portrait',
          cols: $('word-sec-cols') ? Number($('word-sec-cols').value) : 1,
          header: $('word-sec-header') ? $('word-sec-header').value : '',
          footer: $('word-sec-footer') ? $('word-sec-footer').value : ''
        };
        closeSectionModal();
        insertSectionBreak(opts);
      });

      if ($('word-sec-modal')) {
        $('word-sec-modal').addEventListener('click', (e) => {
          if (e.target === $('word-sec-modal')) closeSectionModal();
        });
      }

      if (viewport) {
        viewportScrollHandler = () => syncCurrentPageFromViewport(true);
        viewport.addEventListener('scroll', viewportScrollHandler, { passive: true });
      }

      updateRuler();
      scheduleRecompute(60);
    }

    function destroy() {
      closeSectionModal();
      if (recomputeTimer) { clearTimeout(recomputeTimer); recomputeTimer = null; }
      if (rafId) { global.cancelAnimationFrame(rafId); rafId = 0; }
      if (scrollPillTimer) { clearTimeout(scrollPillTimer); scrollPillTimer = null; }
      const vp = $('word-viewport');
      if (vp && viewportScrollHandler) {
        vp.removeEventListener('scroll', viewportScrollHandler);
        viewportScrollHandler = null;
      }
      const q = getQuill();
      if (q && q.root) clearPushedMargins(q.root);
    }

    return {
      mountUI,
      destroy,
      recomputePagesNow,
      scheduleRecompute,
      updateRuler,
      insertPageBreak,
      insertSectionBreak,
      openSectionModal,
      closeSectionModal,
      isSectionModalOpen: () => Boolean($('word-sec-modal') && !$('word-sec-modal').classList.contains('hidden')),
      toggleRuler,
      togglePagedVisual,
      getPageStats: () => ({ currentPage, totalPages, lightweightMode, pagedVisualEnabled })
    };
  }

  global.MicahWordModules = global.MicahWordModules || {};
  global.MicahWordModules.pagination = {
    PAGE_DIMENSIONS_PX,
    MARGIN_PX,
    LIGHTWEIGHT_PAGE_THRESHOLD,
    getPageMetrics,
    registerQuillBreakBlots,
    createController
  };
})(typeof window !== 'undefined' ? window : globalThis);

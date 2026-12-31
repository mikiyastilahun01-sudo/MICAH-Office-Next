/**
 * MICAH Office Next — Word Studio Font & Typography Module
 * Fixes Android WebView focus/selection loss on native <select> by providing
 * touch-safe custom Font & Size pickers, persistent active typing font/size
 * across IME & newlines, A+/A- quick resize, and Change Case (UPPER/lower/Title).
 */
(function (global) {
  'use strict';

  const OFFICE_FONTS = [
    { value: 'ethiopic', label: 'Noto Ethiopic (አማርኛ)', shortLabel: 'Ethiopic', docxName: 'Noto Sans Ethiopic', cssStack: "'NotoSansEthiopic', 'Noto Sans Ethiopic', sans-serif" },
    { value: 'times-new-roman', label: 'Times New Roman', shortLabel: 'Times NR', docxName: 'Times New Roman', cssStack: "'Times New Roman', 'Tinos', 'NotoSansEthiopic', 'Noto Sans Ethiopic', serif" },
    { value: 'calibri', label: 'Calibri', shortLabel: 'Calibri', docxName: 'Calibri', cssStack: "'Calibri', 'Carlito', 'NotoSansEthiopic', 'Noto Sans Ethiopic', sans-serif" },
    { value: 'arial', label: 'Arial', shortLabel: 'Arial', docxName: 'Arial', cssStack: "'Arial', 'Arimo', 'NotoSansEthiopic', 'Noto Sans Ethiopic', sans-serif" },
    { value: 'cambria', label: 'Cambria', shortLabel: 'Cambria', docxName: 'Cambria', cssStack: "'Cambria', 'Caladea', 'NotoSansEthiopic', 'Noto Sans Ethiopic', serif" },
    { value: 'georgia', label: 'Georgia', shortLabel: 'Georgia', docxName: 'Georgia', cssStack: "'Georgia', 'Gelasio', 'NotoSansEthiopic', 'Noto Sans Ethiopic', serif" },
    { value: 'courier-new', label: 'Courier New', shortLabel: 'Courier', docxName: 'Courier New', cssStack: "'Courier New', 'Courier Prime', 'NotoSansEthiopic', 'Noto Sans Ethiopic', monospace" },
    { value: 'sans-serif', label: 'Sans Serif', shortLabel: 'Sans', docxName: 'Calibri', cssStack: "'Calibri', 'Arial', 'NotoSansEthiopic', 'Noto Sans Ethiopic', sans-serif" },
    { value: 'serif', label: 'Serif', shortLabel: 'Serif', docxName: 'Georgia', cssStack: "'Times New Roman', 'Georgia', 'NotoSansEthiopic', 'Noto Sans Ethiopic', serif" },
    { value: 'monospace', label: 'Monospace', shortLabel: 'Mono', docxName: 'Courier New', cssStack: "'Courier New', 'NotoSansEthiopic', 'Noto Sans Ethiopic', monospace" }
  ];

  const FONT_SIZES = [
    '10px', '11px', '12px', '14px', '16px', '18px', '20px', '22px', '24px', '28px', '36px', '48px'
  ];

  const FONT_MAP = new Map(OFFICE_FONTS.map((f) => [f.value, f]));

  function getFontSpec(val) {
    return FONT_MAP.get(val) || OFFICE_FONTS[0];
  }

  function mapFontNameForDocx(el, text) {
    if (/[\u1200-\u137F\u1380-\u139F\u2D80-\u2DDF]/.test(text || '')) {
      return 'Noto Sans Ethiopic';
    }
    if (el && typeof el.closest === 'function') {
      for (let i = 0; i < OFFICE_FONTS.length; i++) {
        const opt = OFFICE_FONTS[i];
        if (el.closest(`.ql-font-${opt.value}`)) {
          return opt.docxName;
        }
      }
    }
    if (el && el.style && el.style.fontFamily) {
      const ff = el.style.fontFamily.toLowerCase();
      if (ff.includes('times') || ff.includes('tinos')) return 'Times New Roman';
      if (ff.includes('calibri') || ff.includes('carlito')) return 'Calibri';
      if (ff.includes('arial') || ff.includes('arimo')) return 'Arial';
      if (ff.includes('cambria') || ff.includes('caladea')) return 'Cambria';
      if (ff.includes('georgia') || ff.includes('gelasio')) return 'Georgia';
      if (ff.includes('courier')) return 'Courier New';
    }
    return 'Calibri';
  }

  function transformCase(str, mode) {
    const s = String(str || '');
    if (mode === 'upper') return s.toUpperCase();
    if (mode === 'lower') return s.toLowerCase();
    if (mode === 'title') {
      return s.replace(/\w\S*/g, (w) => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
    }
    if (mode === 'sentence') {
      return s.toLowerCase().replace(/(^\s*[a-z]|[.!?]\s+[a-z])/g, (m) => m.toUpperCase());
    }
    return s;
  }

  function registerQuillFontFormats(Quill) {
    if (!Quill) return;
    const Font = Quill.import('formats/font');
    Font.whitelist = OFFICE_FONTS.map((o) => o.value);
    Quill.register(Font, true);

    const Size = Quill.import('attributors/style/size');
    Size.whitelist = FONT_SIZES.slice();
    Quill.register(Size, true);
  }

  function injectFontPickerStylesOnce(resolveUrl) {
    if (typeof document === 'undefined' || document.getElementById('micah-word-fonts-mod-css')) return;
    const f = (file) => (typeof resolveUrl === 'function' ? resolveUrl(`fonts/${file}`) : `fonts/${file}`);
    const fontClasses = OFFICE_FONTS.map((opt) =>
      `.ql-editor .ql-font-${opt.value}, .ql-font-${opt.value} { font-family: ${opt.cssStack} !important; }`
    ).join('\n');

    const style = document.createElement('style');
    style.id = 'micah-word-fonts-mod-css';
    style.textContent = `
      @font-face { font-family: 'NotoSansEthiopic'; src: url('${f('NotoSansEthiopic-Regular.ttf')}') format('truetype'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'NotoSansEthiopic'; src: url('${f('NotoSansEthiopic-Bold.ttf')}') format('truetype'); font-weight: 700; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Noto Sans Ethiopic'; src: url('${f('NotoSansEthiopic-Regular.ttf')}') format('truetype'); font-weight: 400; font-style: normal; font-display: swap; }
      @font-face { font-family: 'Noto Sans Ethiopic'; src: url('${f('NotoSansEthiopic-Bold.ttf')}') format('truetype'); font-weight: 700; font-style: normal; font-display: swap; }
      ${fontClasses}

      .word-picker-trigger {
        height: 32px; padding: 0 9px; border-radius: 7px;
        border: 1px solid rgba(0, 200, 240, 0.38); background: #06142B; color: #F5FAFF;
        font-size: 12px; font-weight: 600; cursor: pointer; flex-shrink: 0;
        display: inline-flex; align-items: center; gap: 5px; white-space: nowrap;
      }
      .word-picker-trigger.open { border-color: #96FF00; color: #96FF00; }
      .word-picker-popover {
        position: fixed; z-index: 960; min-width: 210px; max-width: 270px; max-height: 300px;
        overflow-y: auto; background: #0C2144; border: 1px solid rgba(0, 200, 240, 0.45);
        border-radius: 12px; box-shadow: 0 12px 32px rgba(0, 0, 0, 0.6); padding: 6px;
        display: flex; flex-direction: column; gap: 3px;
      }
      .word-picker-popover.hidden { display: none !important; }
      .word-picker-item {
        width: 100%; text-align: left; border: 1px solid transparent; background: transparent;
        color: #F5FAFF; border-radius: 8px; padding: 8px 10px; font-size: 13px; cursor: pointer;
        display: flex; align-items: center; justify-content: space-between;
      }
      .word-picker-item:active { background: rgba(22, 139, 255, 0.25); }
      .word-picker-item.active {
        background: rgba(0, 200, 240, 0.18); border-color: #00C8F0; color: #96FF00; font-weight: 700;
      }
      .word-picker-grid {
        display: grid; grid-template-columns: repeat(3, 1fr); gap: 5px;
      }
      .word-picker-grid .word-picker-item {
        justify-content: center; text-align: center; padding: 8px 4px;
      }
    `;
    document.head.appendChild(style);
  }
  function createController(ctx) {
    let activeTypingFont = 'ethiopic';
    let activeTypingSize = '14px';
    let fontExplicitlyChosen = false;
    let sizeExplicitlyChosen = false;
    let lastManualPickTs = 0;
    let isApplyingTypingFmt = false;
    let openPopoverKind = null; // 'font' | 'size' | 'case' | null
    let savedRangeBeforeOpen = null;
    let popoverEl = null;
    let docOutsideHandler = null;

    const $ = (id) => (ctx.rootEl ? ctx.rootEl.querySelector(`#${id}`) : null);

    function getQuill() {
      return ctx.getQuill ? ctx.getQuill() : null;
    }

    function getReliableSelection() {
      const q = getQuill();
      if (!q) return { index: 0, length: 0 };
      const live = q.getSelection();
      const base = (savedRangeBeforeOpen && savedRangeBeforeOpen.length > 0 && (!live || live.length === 0))
        ? savedRangeBeforeOpen
        : (live || (ctx.getSafeSelection ? ctx.getSafeSelection() : { index: 0, length: 0 }));
      const maxIdx = Math.max(0, q.getLength() - 1);
      const idx = Math.max(0, Math.min(base.index || 0, maxIdx));
      const len = Math.max(0, Math.min(base.length || 0, maxIdx - idx));
      return { index: idx, length: len };
    }

    function updateTriggerLabels() {
      const fontSpec = getFontSpec(activeTypingFont);
      const fontBtn = $('word-font-picker-btn');
      if (fontBtn) {
        fontBtn.textContent = `${fontSpec.shortLabel} ▾`;
        fontBtn.style.fontFamily = fontSpec.cssStack;
      }
      const nativeFont = $('word-fmt-font');
      if (nativeFont) nativeFont.value = activeTypingFont;

      const sizeNum = String(activeTypingSize || '14px').replace(/px$/i, '');
      const sizeBtn = $('word-size-picker-btn');
      if (sizeBtn) sizeBtn.textContent = `${sizeNum} ▾`;
      const nativeSize = $('word-fmt-size');
      if (nativeSize) nativeSize.value = activeTypingSize;

      if (typeof ctx.onTypographyChanged === 'function') {
        ctx.onTypographyChanged({ font: activeTypingFont, size: activeTypingSize });
      }
    }

    function applyFont(fontVal, explicitRange) {
      const q = getQuill();
      if (!q) return;
      if (ctx.isExactDocxMode && ctx.isExactDocxMode()) {
        if (ctx.enterEditMode) ctx.enterEditMode();
        return;
      }

      const validFont = FONT_MAP.has(fontVal) ? fontVal : 'ethiopic';
      const range = explicitRange || getReliableSelection();

      activeTypingFont = validFont;
      fontExplicitlyChosen = true;
      lastManualPickTs = Date.now();
      updateTriggerLabels();

      isApplyingTypingFmt = true;
      try {
        if (range.length > 0) {
          q.formatText(range.index, range.length, 'font', validFont, 'user');
          q.setSelection(range.index, range.length, 'silent');
        } else {
          q.focus();
          q.setSelection(range.index, 0, 'silent');
          q.format('font', validFont, 'user');
        }
      } finally {
        isApplyingTypingFmt = false;
      }

      if (ctx.setLastSelection) ctx.setLastSelection(range);
      if (ctx.scheduleAutosave && range.length > 0) ctx.scheduleAutosave();
      if (ctx.syncToolbarState) ctx.syncToolbarState();
    }

    function applySize(sizeVal, explicitRange) {
      const q = getQuill();
      if (!q) return;
      if (ctx.isExactDocxMode && ctx.isExactDocxMode()) {
        if (ctx.enterEditMode) ctx.enterEditMode();
        return;
      }

      const validSize = FONT_SIZES.includes(sizeVal) ? sizeVal : '14px';
      const range = explicitRange || getReliableSelection();

      activeTypingSize = validSize;
      sizeExplicitlyChosen = true;
      lastManualPickTs = Date.now();
      updateTriggerLabels();

      isApplyingTypingFmt = true;
      try {
        if (range.length > 0) {
          q.formatText(range.index, range.length, 'size', validSize, 'user');
          q.setSelection(range.index, range.length, 'silent');
        } else {
          q.focus();
          q.setSelection(range.index, 0, 'silent');
          q.format('size', validSize, 'user');
        }
      } finally {
        isApplyingTypingFmt = false;
      }

      if (ctx.setLastSelection) ctx.setLastSelection(range);
      if (ctx.scheduleAutosave && range.length > 0) ctx.scheduleAutosave();
      if (ctx.syncToolbarState) ctx.syncToolbarState();
    }

    function stepSize(delta) {
      const curIdx = Math.max(0, FONT_SIZES.indexOf(activeTypingSize));
      const nextIdx = Math.max(0, Math.min(FONT_SIZES.length - 1, curIdx + delta));
      applySize(FONT_SIZES[nextIdx]);
    }

    function applyCaseToSelection(mode) {
      const q = getQuill();
      if (!q) return;
      const range = getReliableSelection();
      if (range.length <= 0) {
        if (global.MicahApp) global.MicahApp.toast('Select text first to change case.', 'info', 1600);
        return;
      }
      const raw = q.getText(range.index, range.length);
      const converted = transformCase(raw, mode);
      if (converted === raw) return;
      const fmt = q.getFormat(range.index, range.length);
      q.deleteText(range.index, range.length, 'user');
      q.insertText(range.index, converted, fmt, 'user');
      q.setSelection(range.index, converted.length, 'silent');
      if (ctx.setLastSelection) ctx.setLastSelection({ index: range.index, length: converted.length });
    }

    function handleTextChange(delta, source) {
      if (source !== 'user' || isApplyingTypingFmt) return;
      if (!fontExplicitlyChosen && !sizeExplicitlyChosen) return;
      const q = getQuill();
      if (!q || !delta || !Array.isArray(delta.ops)) return;

      const opsToFormat = [];
      let idx = 0;
      for (let i = 0; i < delta.ops.length; i++) {
        const op = delta.ops[i];
        if (typeof op.retain === 'number') {
          idx += op.retain;
        } else if (typeof op.insert === 'string') {
          const inserted = op.insert;
          const attrs = op.attributes || {};
          // Format non-newline characters so typing keeps chosen font/size across Android IME & Enter
          if (inserted.length > 0 && inserted !== '\n') {
            const needFont = fontExplicitlyChosen && attrs.font !== activeTypingFont;
            const needSize = sizeExplicitlyChosen && attrs.size !== activeTypingSize;
            if (needFont || needSize) {
              opsToFormat.push({ index: idx, text: inserted, needFont, needSize });
            }
          }
          idx += inserted.length;
        } else if (op.insert && typeof op.insert === 'object') {
          idx += 1;
        }
      }

      if (opsToFormat.length === 0) return;

      isApplyingTypingFmt = true;
      try {
        for (let k = 0; k < opsToFormat.length; k++) {
          const item = opsToFormat[k];
          // Split around newlines so inline formats apply only to text runs
          let localOffset = 0;
          const parts = item.text.split('\n');
          for (let p = 0; p < parts.length; p++) {
            const seg = parts[p];
            if (seg.length > 0) {
              const fmtObj = {};
              if (item.needFont) fmtObj.font = activeTypingFont;
              if (item.needSize) fmtObj.size = activeTypingSize;
              q.formatText(item.index + localOffset, seg.length, fmtObj, 'silent');
            }
            localOffset += seg.length + 1;
          }
        }
      } finally {
        isApplyingTypingFmt = false;
      }
    }

    function syncFromSelection(range) {
      const q = getQuill();
      if (!q || !range) return;
      // Avoid overwriting a brand-new font pick on Android keyboard refocus
      if (Date.now() - lastManualPickTs < 450 && range.length === 0) {
        if (fontExplicitlyChosen) q.format('font', activeTypingFont, 'silent');
        if (sizeExplicitlyChosen) q.format('size', activeTypingSize, 'silent');
        updateTriggerLabels();
        return;
      }

      const fmt = q.getFormat(range.index, range.length);
      if (fmt.font && FONT_MAP.has(fmt.font)) {
        activeTypingFont = fmt.font;
        fontExplicitlyChosen = true;
      } else if (range.length === 0 && fontExplicitlyChosen) {
        // Keep chosen typing font on blank line or newly created paragraph
        q.format('font', activeTypingFont, 'silent');
      } else if (range.length > 0 && !fmt.font) {
        activeTypingFont = 'ethiopic';
      }

      if (fmt.size && FONT_SIZES.includes(fmt.size)) {
        activeTypingSize = fmt.size;
        sizeExplicitlyChosen = true;
      } else if (range.length === 0 && sizeExplicitlyChosen) {
        q.format('size', activeTypingSize, 'silent');
      }

      updateTriggerLabels();
    }

    function closePopover() {
      openPopoverKind = null;
      savedRangeBeforeOpen = null;
      if (popoverEl) popoverEl.classList.add('hidden');
      if ($('word-font-picker-btn')) $('word-font-picker-btn').classList.remove('open');
      if ($('word-size-picker-btn')) $('word-size-picker-btn').classList.remove('open');
      if ($('word-case-picker-btn')) $('word-case-picker-btn').classList.remove('open');
    }

    function openPopover(kind, anchorEl) {
      if (!popoverEl || !anchorEl) return;
      if (openPopoverKind === kind) {
        closePopover();
        return;
      }

      const q = getQuill();
      const sel = q ? (q.getSelection() || (ctx.getSafeSelection ? ctx.getSafeSelection() : null)) : null;
      savedRangeBeforeOpen = sel ? { index: sel.index, length: sel.length } : { index: 0, length: 0 };
      openPopoverKind = kind;

      if (kind === 'font') {
        popoverEl.innerHTML = OFFICE_FONTS.slice(0, 7).map((opt) => `
          <button type="button" class="word-picker-item ${opt.value === activeTypingFont ? 'active' : ''}" data-pick-font="${opt.value}" style="font-family:${opt.cssStack};">
            <span>${opt.label}</span>
            ${opt.value === activeTypingFont ? '<span>✓</span>' : ''}
          </button>
        `).join('');
      } else if (kind === 'size') {
        popoverEl.innerHTML = `<div class="word-picker-grid">${FONT_SIZES.map((sz) => `
          <button type="button" class="word-picker-item ${sz === activeTypingSize ? 'active' : ''}" data-pick-size="${sz}">
            ${sz.replace('px', '')}
          </button>
        `).join('')}</div>`;
      } else if (kind === 'case') {
        popoverEl.innerHTML = `
          <button type="button" class="word-picker-item" data-pick-case="upper">UPPERCASE</button>
          <button type="button" class="word-picker-item" data-pick-case="lower">lowercase</button>
          <button type="button" class="word-picker-item" data-pick-case="title">Title Case</button>
          <button type="button" class="word-picker-item" data-pick-case="sentence">Sentence case</button>
        `;
      }

      const rect = anchorEl.getBoundingClientRect();
      const left = Math.max(8, Math.min(window.innerWidth - 236, rect.left));
      const top = Math.min(window.innerHeight - 220, rect.bottom + 6);
      popoverEl.style.left = `${left}px`;
      popoverEl.style.top = `${top}px`;
      popoverEl.classList.remove('hidden');

      if ($('word-font-picker-btn')) $('word-font-picker-btn').classList.toggle('open', kind === 'font');
      if ($('word-size-picker-btn')) $('word-size-picker-btn').classList.toggle('open', kind === 'size');
      if ($('word-case-picker-btn')) $('word-case-picker-btn').classList.toggle('open', kind === 'case');
    }

    function mountUI() {
      injectFontPickerStylesOnce(ctx.resolveAssetUrl);

      const nativeFont = $('word-fmt-font');
      if (nativeFont) {
        nativeFont.innerHTML = OFFICE_FONTS.map((o) => `<option value="${o.value}">${o.label}</option>`).join('');
        nativeFont.classList.add('hidden');
        if (!$('word-font-picker-btn')) {
          const btn = document.createElement('button');
          btn.id = 'word-font-picker-btn';
          btn.type = 'button';
          btn.className = 'word-picker-trigger';
          btn.title = 'Font Family';
          nativeFont.parentElement.insertBefore(btn, nativeFont);
        }
      }

      const nativeSize = $('word-fmt-size');
      if (nativeSize) {
        nativeSize.innerHTML = FONT_SIZES.map((s) => `<option value="${s}">${s.replace('px', '')}</option>`).join('');
        nativeSize.value = '14px';
        nativeSize.classList.add('hidden');
        if (!$('word-size-picker-btn')) {
          const btn = document.createElement('button');
          btn.id = 'word-size-picker-btn';
          btn.type = 'button';
          btn.className = 'word-picker-trigger';
          btn.title = 'Font Size';
          nativeSize.parentElement.insertBefore(btn, nativeSize);

          const growBtn = document.createElement('button');
          growBtn.id = 'word-size-grow';
          growBtn.type = 'button';
          growBtn.className = 'rib-btn';
          growBtn.title = 'Increase Font Size';
          growBtn.textContent = 'A+';
          nativeSize.parentElement.insertBefore(growBtn, nativeSize);

          const shrinkBtn = document.createElement('button');
          shrinkBtn.id = 'word-size-shrink';
          shrinkBtn.type = 'button';
          shrinkBtn.className = 'rib-btn';
          shrinkBtn.title = 'Decrease Font Size';
          shrinkBtn.textContent = 'A-';
          nativeSize.parentElement.insertBefore(shrinkBtn, nativeSize);

          const caseBtn = document.createElement('button');
          caseBtn.id = 'word-case-picker-btn';
          caseBtn.type = 'button';
          caseBtn.className = 'rib-btn';
          caseBtn.title = 'Change Case';
          caseBtn.textContent = 'Aa';
          nativeSize.parentElement.insertBefore(caseBtn, nativeSize);
        }
      }

      if (!$('word-font-popover') && ctx.rootEl) {
        popoverEl = document.createElement('div');
        popoverEl.id = 'word-font-popover';
        popoverEl.className = 'word-picker-popover hidden no-print';
        ctx.rootEl.appendChild(popoverEl);
      } else {
        popoverEl = $('word-font-popover');
      }

      // Prevent focus/selection loss on Android WebView across every trigger & option
      const noSteal = (el) => {
        if (!el) return;
        el.addEventListener('mousedown', (e) => e.preventDefault());
        el.addEventListener('pointerdown', (e) => e.preventDefault());
      };

      const fontBtn = $('word-font-picker-btn');
      const sizeBtn = $('word-size-picker-btn');
      const growBtn = $('word-size-grow');
      const shrinkBtn = $('word-size-shrink');
      const caseBtn = $('word-case-picker-btn');

      [fontBtn, sizeBtn, growBtn, shrinkBtn, caseBtn, popoverEl].forEach(noSteal);

      if (fontBtn) fontBtn.addEventListener('click', () => openPopover('font', fontBtn));
      if (sizeBtn) sizeBtn.addEventListener('click', () => openPopover('size', sizeBtn));
      if (growBtn) growBtn.addEventListener('click', () => stepSize(+1));
      if (shrinkBtn) shrinkBtn.addEventListener('click', () => stepSize(-1));
      if (caseBtn) caseBtn.addEventListener('click', () => openPopover('case', caseBtn));

      if (popoverEl) {
        popoverEl.addEventListener('click', (e) => {
          const fItem = e.target.closest('[data-pick-font]');
          if (fItem) {
            const picked = fItem.getAttribute('data-pick-font');
            const range = savedRangeBeforeOpen;
            closePopover();
            applyFont(picked, range);
            return;
          }
          const sItem = e.target.closest('[data-pick-size]');
          if (sItem) {
            const picked = sItem.getAttribute('data-pick-size');
            const range = savedRangeBeforeOpen;
            closePopover();
            applySize(picked, range);
            return;
          }
          const cItem = e.target.closest('[data-pick-case]');
          if (cItem) {
            const mode = cItem.getAttribute('data-pick-case');
            const range = savedRangeBeforeOpen;
            closePopover();
            savedRangeBeforeOpen = range;
            applyCaseToSelection(mode);
            savedRangeBeforeOpen = null;
          }
        });
      }

      docOutsideHandler = (e) => {
        if (!openPopoverKind || !popoverEl) return;
        if (popoverEl.contains(e.target)) return;
        if (e.target.closest('#word-font-picker-btn, #word-size-picker-btn, #word-case-picker-btn')) return;
        closePopover();
      };
      document.addEventListener('pointerdown', docOutsideHandler);

      updateTriggerLabels();
    }

    function destroy() {
      closePopover();
      if (docOutsideHandler) {
        document.removeEventListener('pointerdown', docOutsideHandler);
        docOutsideHandler = null;
      }
      popoverEl = null;
    }

    return {
      mountUI,
      destroy,
      applyFont,
      applySize,
      stepSize,
      applyCaseToSelection,
      handleTextChange,
      syncFromSelection,
      openPopover,
      closePopover,
      isPopoverOpen: () => Boolean(openPopoverKind),
      getState: () => ({ font: activeTypingFont, size: activeTypingSize })
    };
  }

  global.MicahWordModules = global.MicahWordModules || {};
  global.MicahWordModules.fonts = {
    OFFICE_FONTS,
    FONT_SIZES,
    getFontSpec,
    mapFontNameForDocx,
    transformCase,
    registerQuillFontFormats,
    createController
  };
})(typeof window !== 'undefined' ? window : globalThis);

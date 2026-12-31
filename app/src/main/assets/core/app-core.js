/**
 * MICAH Office Next — Core Shell Controller & Dynamic Studio Loader
 * Manages Home UI, Quick Create Bottom Sheet, unified SVG icons, templates,
 * recovered drafts, recent files, Open-With routing, and lazy studio loading.
 */
(function (global) {
  'use strict';

  if (global.MicahI18n && typeof global.MicahI18n.extendDictionary === 'function') {
    global.MicahI18n.extendDictionary(
      {
        'home.createTitle': 'Create New',
        'home.createWord': 'Word Doc',
        'home.createExcel': 'Excel Sheet',
        'home.createSlides': 'Slides Deck',
        'home.createScan': 'Scan & OCR',
        'home.createPdf': 'Open PDF & Pro Tools'
      },
      {
        'home.createTitle': 'አዲስ ፍጠር',
        'home.createWord': 'አዲስ Word ሰነድ',
        'home.createExcel': 'አዲስ Excel ሠንጠረዥ',
        'home.createSlides': 'አዲስ Slides ማቅረቢያ',
        'home.createScan': 'ካሜራ Scan እና OCR',
        'home.createPdf': 'PDF ክፈት እና Pro መሣሪያዎች'
      }
    );
  }

  const MODULE_SPECS = {
    word: {
      html: 'modules/word/word.html',
      css: ['vendor/quill/quill.snow.css', 'modules/word/word.css'],
      scripts: [
        'vendor/jszip/jszip.min.js',
        'vendor/quill/quill.min.js',
        'vendor/mammoth/mammoth.browser.min.js',
        'vendor/docx/docx.umd.js',
        'modules/word/word.js'
      ]
    },
    excel: {
      html: 'modules/excel/excel.html',
      css: ['modules/excel/excel.css'],
      scripts: [
        'vendor/sheetjs/xlsx.full.min.js',
        'vendor/hyperformula/hyperformula.full.min.js',
        'modules/excel/excel.js'
      ]
    },
    slides: {
      html: 'modules/slides/slides.html',
      css: ['modules/slides/slides.css'],
      scripts: [
        'vendor/jszip/jszip.min.js',
        'vendor/fabric/fabric.min.js',
        'vendor/pptxgenjs/pptxgen.bundle.js',
        'modules/slides/slides.js'
      ]
    },
    scan: {
      html: 'modules/scan/scan.html',
      css: ['modules/scan/scan.css'],
      scripts: ['modules/scan/scan.js']
    },
    pdf: {
      html: 'modules/pdf/pdf.html',
      css: ['modules/pdf/pdf.css'],
      scripts: ['modules/pdf/pdf.js']
    }
  };

  const QUICK_TEMPLATES = [
    { id: 'blank_doc', module: 'word', tag: 'DOCX', tagClass: 'tag-word', titleKey: 'tpl.blankDoc', descKey: 'tpl.blankDocDesc' },
    { id: 'resume_cv', module: 'word', tag: 'DOCX', tagClass: 'tag-word', titleKey: 'tpl.resume', descKey: 'tpl.resumeDesc' },
    { id: 'project_report', module: 'word', tag: 'DOCX', tagClass: 'tag-word', titleKey: 'tpl.report', descKey: 'tpl.reportDesc' },
    { id: 'monthly_budget', module: 'excel', tag: 'XLSX', tagClass: 'tag-excel', titleKey: 'tpl.budget', descKey: 'tpl.budgetDesc' },
    { id: 'grade_stats', module: 'excel', tag: 'XLSX', tagClass: 'tag-excel', titleKey: 'tpl.gradebook', descKey: 'tpl.gradebookDesc' },
    { id: 'pitch_deck', module: 'slides', tag: 'PPTX', tagClass: 'tag-slides', titleKey: 'tpl.pitchDeck', descKey: 'tpl.pitchDeckDesc' }
  ];

  const loadedStyles = new Set();
  const loadedScripts = new Set();
  const htmlCache = new Map();
  const registeredModules = new Map();

  let activeModuleName = null;
  let activeModuleApi = null;
  let recentFilesCache = [];
  let recentFilter = 'all';
  let recentQuery = '';
  let activeDialogResolver = null;

  function t(key, params) {
    return global.MicahI18n ? global.MicahI18n.t(key, params) : key;
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function formatBytes(bytes) {
    const n = Number(bytes || 0);
    if (n <= 0) return '0 B';
    const units = ['B', 'KB', 'MB', 'GB'];
    const i = Math.min(units.length - 1, Math.floor(Math.log(n) / Math.log(1024)));
    const val = n / Math.pow(1024, i);
    const rounded = (val >= 10 || i === 0) ? val.toFixed(0) : val.toFixed(1);
    return rounded + ' ' + units[i];
  }

  function formatRelativeDate(ts) {
    if (!ts) return '';
    const d = new Date(Number(ts));
    if (Number.isNaN(d.getTime())) return '';
    return d.toLocaleDateString(undefined, { month: 'short', day: 'numeric' }) +
      ' ' + d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
  }

  function buildStudioIconHtml(modName, size) {
    if (global.MicahIcons && typeof global.MicahIcons.studioBadge === 'function') {
      return global.MicahIcons.studioBadge(modName, size || 18);
    }
    const lbl = escapeHtml(String(modName || 'FILE').slice(0, 4).toUpperCase());
    return '<div class="file-ext-badge">' + lbl + '</div>';
  }

  function buildRemoveIconHtml() {
    if (global.MicahIcons && typeof global.MicahIcons.svg === 'function') {
      return global.MicahIcons.svg('x', { size: 15 });
    }
    return '&times;';
  }

  // =========================================================================
  // Shared UI: Toast, Progress Overlay & Custom Confirm / Prompt Dialogs
  // =========================================================================

  function toast(message, type = 'info', duration = 2800) {
    const container = document.getElementById('toast-container');
    if (!container) return;
    const el = document.createElement('div');
    el.className = 'toast ' + (type === 'error' ? 'toast-error' : (type === 'success' ? 'toast-success' : ''));
    el.textContent = String(message || '');
    container.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transition = 'opacity 0.25s ease';
      setTimeout(() => el.remove(), 260);
    }, duration);
  }

  function showLoading(title, sub = '', percent = null) {
    const overlay = document.getElementById('app-loading-overlay');
    const titleEl = document.getElementById('loading-title');
    const subEl = document.getElementById('loading-sub');
    const barWrap = document.getElementById('loading-bar-wrap');
    const barFill = document.getElementById('loading-bar-fill');
    if (!overlay) return;

    if (titleEl) titleEl.textContent = title || t('common.loading');
    if (subEl) subEl.textContent = sub || '';
    if (barWrap && barFill) {
      if (typeof percent === 'number' && Number.isFinite(percent)) {
        barWrap.classList.remove('hidden');
        barFill.style.width = Math.max(0, Math.min(100, percent)) + '%';
      } else {
        barWrap.classList.add('hidden');
        barFill.style.width = '0%';
      }
    }
    overlay.classList.remove('hidden');
  }

  function updateLoading(sub, percent) {
    const subEl = document.getElementById('loading-sub');
    const barWrap = document.getElementById('loading-bar-wrap');
    const barFill = document.getElementById('loading-bar-fill');
    if (subEl && sub !== undefined) subEl.textContent = sub;
    if (barWrap && barFill && typeof percent === 'number') {
      barWrap.classList.remove('hidden');
      barFill.style.width = Math.max(0, Math.min(100, percent)) + '%';
    }
  }

  function hideLoading() {
    const overlay = document.getElementById('app-loading-overlay');
    if (overlay) overlay.classList.add('hidden');
  }

  function openDialog({ title, message, isPrompt = false, defaultValue = '', placeholder = '', okText, cancelText }) {
    return new Promise((resolve) => {
      const modal = document.getElementById('app-dialog-modal');
      const titleEl = document.getElementById('dialog-title');
      const msgEl = document.getElementById('dialog-message');
      const inputEl = document.getElementById('dialog-input');
      const btnOk = document.getElementById('dialog-btn-ok');
      const btnCancel = document.getElementById('dialog-btn-cancel');

      if (!modal) {
        resolve(isPrompt ? null : false);
        return;
      }

      titleEl.textContent = title || '';
      msgEl.textContent = message || '';
      btnOk.textContent = okText || t('common.ok');
      btnCancel.textContent = cancelText || t('common.cancel');

      if (isPrompt) {
        inputEl.classList.remove('hidden');
        inputEl.value = defaultValue || '';
        inputEl.placeholder = placeholder || '';
      } else {
        inputEl.classList.add('hidden');
        inputEl.value = '';
      }

      function cleanup(result) {
        modal.classList.add('hidden');
        btnOk.onclick = null;
        btnCancel.onclick = null;
        inputEl.onkeydown = null;
        activeDialogResolver = null;
        resolve(result);
      }

      activeDialogResolver = () => cleanup(isPrompt ? null : false);

      btnOk.onclick = () => cleanup(isPrompt ? inputEl.value : true);
      btnCancel.onclick = () => cleanup(isPrompt ? null : false);
      inputEl.onkeydown = (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          cleanup(inputEl.value);
        } else if (e.key === 'Escape') {
          e.preventDefault();
          cleanup(null);
        }
      };

      modal.classList.remove('hidden');
      if (isPrompt) {
        setTimeout(() => {
          inputEl.focus();
          inputEl.select();
        }, 40);
      }
    });
  }

  function confirmDialog(opts) {
    return openDialog({ ...opts, isPrompt: false });
  }

  function promptDialog(opts) {
    return openDialog({ ...opts, isPrompt: true });
  }

  // =========================================================================
  // Lazy Offline Asset & Studio Module Loader
  // =========================================================================

  function loadStylesheet(href) {
    if (loadedStyles.has(href)) return Promise.resolve();
    return new Promise((resolve, reject) => {
      const link = document.createElement('link');
      link.rel = 'stylesheet';
      link.href = href;
      link.onload = () => {
        loadedStyles.add(href);
        resolve();
      };
      link.onerror = () => reject(new Error('Failed to load stylesheet: ' + href));
      document.head.appendChild(link);
    });
  }

  function loadScript(src) {
    if (loadedScripts.has(src)) return Promise.resolve();
    return new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = src;
      script.async = false;
      script.onload = () => {
        loadedScripts.add(src);
        resolve();
      };
      script.onerror = () => reject(new Error('Failed to load script: ' + src));
      document.body.appendChild(script);
    });
  }

  async function loadHtmlPartial(path) {
    if (htmlCache.has(path)) return htmlCache.get(path);
    const resp = await fetch(path);
    if (!resp.ok) {
      throw new Error('Module view missing (' + resp.status + '): ' + path);
    }
    const text = await resp.text();
    htmlCache.set(path, text);
    return text;
  }

  function registerModule(name, api) {
    registeredModules.set(name, api);
  }
  async function openModule(moduleName, launchOptions = {}) {
    const spec = MODULE_SPECS[moduleName];
    if (!spec) {
      toast('Unknown module: ' + moduleName, 'error');
      return;
    }

    closeCreateSheet();
    showLoading(t('common.loading'), moduleName.toUpperCase() + ' Studio');

    try {
      if (activeModuleApi && typeof activeModuleApi.unmount === 'function') {
        try {
          await activeModuleApi.unmount();
        } catch (err) {
          console.error('Error unmounting ' + activeModuleName + ':', err);
        }
      }

      for (const cssPath of spec.css) {
        await loadStylesheet(cssPath);
      }
      const html = await loadHtmlPartial(spec.html);
      for (const scriptPath of spec.scripts) {
        await loadScript(scriptPath);
      }

      const moduleApi = registeredModules.get(moduleName);
      if (!moduleApi || typeof moduleApi.mount !== 'function') {
        throw new Error(t('common.moduleNotReady', { name: moduleName }));
      }

      const homeView = document.getElementById('home-view');
      const workspaceView = document.getElementById('workspace-view');
      const mountEl = document.getElementById('module-mount');

      mountEl.innerHTML = html;
      homeView.classList.add('hidden');
      workspaceView.classList.remove('hidden');

      if (global.MicahI18n) global.MicahI18n.applyToDOM(mountEl);
      if (global.MicahIcons) global.MicahIcons.hydrate(mountEl);

      activeModuleName = moduleName;
      activeModuleApi = moduleApi;

      hideLoading();
      await moduleApi.mount(mountEl, launchOptions);
      if (global.MicahIcons) global.MicahIcons.hydrate(mountEl);
    } catch (err) {
      hideLoading();
      console.error('Failed to launch ' + moduleName + ' studio:', err);
      toast(err.message || t('common.moduleNotReady', { name: moduleName }), 'error', 4000);
      await closeActiveModule(true);
    }
  }

  async function closeActiveModule(skipConfirm = false) {
    if (!activeModuleName) return;

    if (!skipConfirm && activeModuleApi && typeof activeModuleApi.hasUnsavedChanges === 'function') {
      if (activeModuleApi.hasUnsavedChanges()) {
        const leave = await confirmDialog({
          title: t('common.unsavedTitle'),
          message: t('common.unsavedMessage')
        });
        if (!leave) return;
      }
    }

    if (activeModuleApi && typeof activeModuleApi.unmount === 'function') {
      try {
        await activeModuleApi.unmount();
      } catch (err) {
        console.error('Module unmount error:', err);
      }
    }

    activeModuleName = null;
    activeModuleApi = null;

    const mountEl = document.getElementById('module-mount');
    const workspaceView = document.getElementById('workspace-view');
    const homeView = document.getElementById('home-view');

    if (mountEl) mountEl.innerHTML = '';
    if (workspaceView) workspaceView.classList.add('hidden');
    if (homeView) homeView.classList.remove('hidden');

    refreshHomeLists();
  }

  // =========================================================================
  // Quick Create Bottom Sheet
  // =========================================================================

  function openCreateSheet() {
    const m = document.getElementById('home-create-modal');
    if (m) m.classList.remove('hidden');
  }

  function closeCreateSheet() {
    const m = document.getElementById('home-create-modal');
    if (m) m.classList.add('hidden');
  }

  function isCreateSheetOpen() {
    const m = document.getElementById('home-create-modal');
    return Boolean(m && !m.classList.contains('hidden'));
  }

  // =========================================================================
  // File Routing & Universal Open-File
  // =========================================================================

  function detectModuleForFile(fileMeta) {
    const ext = String(fileMeta.extension || '').toLowerCase();
    const mime = String(fileMeta.mimeType || '').toLowerCase();

    if (ext === 'pdf' || mime === 'application/pdf') return 'pdf';
    if (['docx', 'doc', 'rtf', 'txt'].includes(ext) || mime.includes('wordprocessingml') || mime === 'application/msword' || mime.includes('rtf') || mime === 'text/plain') return 'word';
    if (['xlsx', 'xls', 'csv'].includes(ext) || mime.includes('spreadsheetml') || mime.includes('csv')) return 'excel';
    if (['pptx', 'ppt'].includes(ext) || mime.includes('presentationml')) return 'slides';
    if (['jpg', 'jpeg', 'png', 'webp'].includes(ext) || mime.startsWith('image/')) return 'scan';
    return 'word';
  }

  async function openFileInStudio(fileMeta) {
    if (!fileMeta || !fileMeta.uri) return;
    const targetModule = detectModuleForFile(fileMeta);
    await openModule(targetModule, { openFile: fileMeta });
  }

  async function pickAndOpenAnyFile() {
    try {
      const result = await global.MicahBridge.file.openFilePicker([
        'application/pdf',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        'application/msword',
        'application/rtf',
        'text/rtf',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        'text/csv',
        'text/comma-separated-values',
        'text/plain',
        'image/*'
      ]);
      if (!result || result.cancelled) return;
      await openFileInStudio(result);
    } catch (err) {
      console.error('Open file failed:', err);
      toast(err.message || 'Unable to open file', 'error');
    }
  }

  // =========================================================================
  // Home Screen Rendering: Templates, Drafts & Recent Files
  // =========================================================================

  function renderTemplates() {
    const strip = document.getElementById('templates-strip');
    if (!strip) return;
    strip.innerHTML = QUICK_TEMPLATES.map((tpl) => {
      const icon = buildStudioIconHtml(tpl.module, 16);
      return (
        '<button class="template-card" data-tpl-id="' + tpl.id + '" data-tpl-module="' + tpl.module + '" type="button">' +
          '<div class="template-card-top">' + icon + '<span class="template-tag ' + tpl.tagClass + '">' + tpl.tag + '</span></div>' +
          '<strong>' + escapeHtml(t(tpl.titleKey)) + '</strong>' +
          '<span class="tpl-desc">' + escapeHtml(t(tpl.descKey)) + '</span>' +
        '</button>'
      );
    }).join('');
  }

  async function refreshDrafts() {
    const section = document.getElementById('drafts-section');
    const listEl = document.getElementById('drafts-list');
    if (!section || !listEl) return;

    try {
      const drafts = await global.MicahBridge.file.listDrafts('');
      if (!Array.isArray(drafts) || drafts.length === 0) {
        section.classList.add('hidden');
        listEl.innerHTML = '';
        return;
      }

      section.classList.remove('hidden');
      const removeIcon = buildRemoveIconHtml();
      listEl.innerHTML = drafts.map((d) => {
        const mod = escapeHtml(d.module || 'word');
        const id = escapeHtml(d.draftId || 'autosave');
        const badge = buildStudioIconHtml(d.module || 'word', 18);
        return (
          '<div class="file-row">' +
            '<div class="file-row-main" data-open-draft-module="' + mod + '" data-open-draft-id="' + id + '">' +
              badge +
              '<div class="file-row-info">' +
                '<div class="file-row-name">' + mod.toUpperCase() + ' &bull; ' + id + '</div>' +
                '<div class="file-row-meta">' + escapeHtml(t('home.draftResume')) + ' &bull; ' + formatBytes(d.size) + ' &bull; ' + formatRelativeDate(d.lastModified) + '</div>' +
              '</div>' +
            '</div>' +
            '<button class="row-action-btn" data-delete-draft-module="' + mod + '" data-delete-draft-id="' + id + '" type="button" title="Delete">' + removeIcon + '</button>' +
          '</div>'
        );
      }).join('');
    } catch (err) {
      console.warn('Could not load drafts:', err);
    }
  }

  async function refreshRecentFiles() {
    try {
      const list = await global.MicahBridge.file.getRecentFiles();
      recentFilesCache = Array.isArray(list) ? list : [];
      renderRecentFiles();
    } catch (err) {
      console.warn('Could not load recent files:', err);
    }
  }

  function renderRecentFiles() {
    const listEl = document.getElementById('recent-files-list');
    if (!listEl) return;

    const q = recentQuery.trim().toLowerCase();
    const filtered = recentFilesCache.filter((item) => {
      const mod = (item.module || detectModuleForFile(item)).toLowerCase();
      if (recentFilter !== 'all' && mod !== recentFilter) return false;
      if (q && !String(item.name || '').toLowerCase().includes(q)) return false;
      return true;
    });

    if (recentFilesCache.length === 0) {
      listEl.innerHTML = '<div class="empty-state">' + escapeHtml(t('home.noRecent')) + '</div>';
      return;
    }
    if (filtered.length === 0) {
      listEl.innerHTML = '<div class="empty-state">' + escapeHtml(t('home.noMatch')) + '</div>';
      return;
    }

    const removeIcon = buildRemoveIconHtml();
    listEl.innerHTML = filtered.map((item) => {
      const mod = (item.module || detectModuleForFile(item)).toLowerCase();
      const ext = String(item.extension || 'file').toUpperCase().slice(0, 5);
      const uriEnc = encodeURIComponent(item.uri || '');
      const badge = buildStudioIconHtml(mod, 18);
      return (
        '<div class="file-row">' +
          '<div class="file-row-main" data-recent-uri="' + uriEnc + '">' +
            badge +
            '<div class="file-row-info">' +
              '<div class="file-row-name">' + escapeHtml(item.name || 'Untitled') + '</div>' +
              '<div class="file-row-meta"><span class="file-ext-pill">' + escapeHtml(ext) + '</span> ' + formatBytes(item.size) + ' &bull; ' + formatRelativeDate(item.lastOpened) + '</div>' +
            '</div>' +
          '</div>' +
          '<button class="row-action-btn" data-remove-recent="' + uriEnc + '" type="button" title="Remove">' + removeIcon + '</button>' +
        '</div>'
      );
    }).join('');
  }

  function refreshHomeLists() {
    refreshDrafts();
    refreshRecentFiles();
  }

  // =========================================================================
  // Android Hardware Back Button Routing
  // =========================================================================

  global.__micahHandleBack = function () {
    if (activeDialogResolver) {
      activeDialogResolver();
      return 'handled';
    }
    if (isCreateSheetOpen()) {
      closeCreateSheet();
      return 'handled';
    }
    if (global.MicahDiag && global.MicahDiag.isOpen()) {
      global.MicahDiag.closeModal();
      return 'handled';
    }
    if (activeModuleName) {
      if (activeModuleApi && typeof activeModuleApi.onBack === 'function') {
        const consumed = activeModuleApi.onBack();
        if (consumed === true) return 'handled';
      }
      closeActiveModule(false);
      return 'handled';
    }
    return 'exit';
  };

  // =========================================================================
  // App Initialization & Home Event Wiring
  // =========================================================================

  document.addEventListener('DOMContentLoaded', () => {
    if (global.MicahIcons) global.MicahIcons.hydrate(document);
    if (global.MicahI18n) global.MicahI18n.applyToDOM(document);
    renderTemplates();
    refreshHomeLists();

    if (global.MicahI18n) {
      global.MicahI18n.onChange(() => {
        renderTemplates();
        refreshHomeLists();
      });
    }

    const btnOpenAny = document.getElementById('btn-open-any-file');
    if (btnOpenAny) btnOpenAny.addEventListener('click', pickAndOpenAnyFile);

    const btnQuickScan = document.getElementById('btn-quick-scan');
    if (btnQuickScan) {
      btnQuickScan.addEventListener('click', () => openModule('scan', { autoScan: true }));
    }

    // Quick Create FAB & Bottom Sheet
    const fabBtn = document.getElementById('btn-home-fab');
    if (fabBtn) fabBtn.addEventListener('click', openCreateSheet);

    const closeCreateBtn = document.getElementById('btn-close-create');
    if (closeCreateBtn) closeCreateBtn.addEventListener('click', closeCreateSheet);

    const createModal = document.getElementById('home-create-modal');
    if (createModal) {
      createModal.addEventListener('click', (e) => {
        if (e.target === createModal) {
          closeCreateSheet();
          return;
        }
        const actBtn = e.target.closest('[data-create-action]');
        if (!actBtn) return;
        const target = actBtn.getAttribute('data-create-action');
        closeCreateSheet();
        if (target === 'word') openModule('word', { templateId: 'blank_doc' });
        else if (target === 'excel') openModule('excel', { templateId: 'blank' });
        else if (target === 'slides') openModule('slides', { templateId: 'blank' });
        else if (target === 'scan') openModule('scan', { autoScan: true });
        else if (target === 'pdf') openModule('pdf', {});
      });
    }

    document.querySelectorAll('[data-launch-module]').forEach((card) => {
      card.addEventListener('click', () => {
        const mod = card.getAttribute('data-launch-module');
        if (mod) openModule(mod, {});
      });
    });

    const templatesStrip = document.getElementById('templates-strip');
    if (templatesStrip) {
      templatesStrip.addEventListener('click', (e) => {
        const btn = e.target.closest('.template-card[data-tpl-id]');
        if (!btn) return;
        const tplId = btn.getAttribute('data-tpl-id');
        const mod = btn.getAttribute('data-tpl-module');
        if (mod) openModule(mod, { templateId: tplId });
      });
    }

    const draftsList = document.getElementById('drafts-list');
    if (draftsList) {
      draftsList.addEventListener('click', async (e) => {
        const delBtn = e.target.closest('[data-delete-draft-id]');
        if (delBtn) {
          const mod = delBtn.getAttribute('data-delete-draft-module');
          const id = delBtn.getAttribute('data-delete-draft-id');
          const ok = await confirmDialog({
            title: t('common.delete'),
            message: t('home.confirmDeleteDraft')
          });
          if (ok) {
            await global.MicahBridge.file.deleteDraft(mod, id);
            refreshDrafts();
          }
          return;
        }
        const openRow = e.target.closest('[data-open-draft-id]');
        if (openRow) {
          const mod = openRow.getAttribute('data-open-draft-module');
          const id = openRow.getAttribute('data-open-draft-id');
          openModule(mod, { resumeDraftId: id });
        }
      });
    }

    const searchInput = document.getElementById('recent-search-input');
    if (searchInput) {
      searchInput.addEventListener('input', () => {
        recentQuery = searchInput.value || '';
        renderRecentFiles();
      });
    }

    const filterPills = document.getElementById('recent-filter-pills');
    if (filterPills) {
      filterPills.addEventListener('click', (e) => {
        const pill = e.target.closest('.pill[data-filter]');
        if (!pill) return;
        recentFilter = pill.getAttribute('data-filter') || 'all';
        filterPills.querySelectorAll('.pill').forEach((p) => p.classList.remove('active'));
        pill.classList.add('active');
        renderRecentFiles();
      });
    }

    const recentList = document.getElementById('recent-files-list');
    if (recentList) {
      recentList.addEventListener('click', async (e) => {
        const removeBtn = e.target.closest('[data-remove-recent]');
        if (removeBtn) {
          const uri = decodeURIComponent(removeBtn.getAttribute('data-remove-recent'));
          await global.MicahBridge.file.removeRecentFile(uri);
          refreshRecentFiles();
          return;
        }
        const row = e.target.closest('[data-recent-uri]');
        if (row) {
          const uri = decodeURIComponent(row.getAttribute('data-recent-uri'));
          const found = recentFilesCache.find((f) => f.uri === uri);
          if (found) openFileInStudio(found);
        }
      });
    }

    const btnClearRecent = document.getElementById('btn-clear-recent');
    if (btnClearRecent) {
      btnClearRecent.addEventListener('click', async () => {
        if (recentFilesCache.length === 0) return;
        const ok = await confirmDialog({
          title: t('home.clearHistory'),
          message: t('home.confirmClearRecent')
        });
        if (ok) {
          await global.MicahBridge.file.clearRecentFiles();
          refreshRecentFiles();
        }
      });
    }

    global.MicahBridge.on('openExternalFile', (fileMeta) => {
      if (fileMeta && fileMeta.uri) openFileInStudio(fileMeta);
    });

    global.MicahBridge.on('appPause', () => {
      if (activeModuleApi && typeof activeModuleApi.onAppPause === 'function') {
        try {
          activeModuleApi.onAppPause();
        } catch (err) {
          console.error('Module onAppPause error:', err);
        }
      }
    });

    global.MicahBridge.file.notifyWebShellReady();
  });

  global.MicahApp = {
    registerModule,
    openModule,
    closeActiveModule,
    openFileInStudio,
    pickAndOpenAnyFile,
    refreshHomeLists,
    toast,
    showLoading,
    updateLoading,
    hideLoading,
    confirm: confirmDialog,
    prompt: promptDialog,
    formatBytes,
    formatRelativeDate,
    escapeHtml
  };
})(window);

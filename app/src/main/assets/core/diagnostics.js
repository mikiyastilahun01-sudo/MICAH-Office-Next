/**
 * MICAH Office Next — In-App Error Logger & Diagnostics Console
 * Captures JS runtime errors, promise rejections, console warnings/errors,
 * and native Android bridge logs for instant on-device debugging.
 */
(function (global) {
  'use strict';

  const MAX_LOGS = 400;
  const logs = [];
  let activeLevelFilter = 'ALL';
  let errorCount = 0;

  function formatTime(date) {
    const d = date || new Date();
    const pad = (n, w = 2) => String(n).padStart(w, '0');
    return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}.${pad(d.getMilliseconds(), 3)}`;
  }

  function safeStringify(val) {
    if (val === null) return 'null';
    if (val === undefined) return 'undefined';
    if (typeof val === 'string') return val;
    if (val instanceof Error) {
      return `${val.name}: ${val.message}${val.stack ? '\n' + val.stack : ''}`;
    }
    try {
      return JSON.stringify(val);
    } catch (_) {
      return String(val);
    }
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function pushEntry(level, tag, message, timeOverride) {
    const lvl = (level || 'INFO').toUpperCase();
    const entry = {
      time: timeOverride || formatTime(),
      level: lvl,
      tag: tag || 'JS',
      message: safeStringify(message)
    };

    logs.push(entry);
    if (logs.length > MAX_LOGS) {
      logs.shift();
    }

    if (lvl === 'ERROR') {
      errorCount++;
      updateErrorBadge();
    }

    if (isModalOpen()) {
      renderLogList();
    }
  }

  function updateErrorBadge() {
    const badge = document.getElementById('diag-error-badge');
    if (!badge) return;
    if (errorCount > 0) {
      badge.textContent = errorCount > 99 ? '99+' : String(errorCount);
      badge.classList.remove('hidden');
    } else {
      badge.textContent = '0';
      badge.classList.add('hidden');
    }
  }

  function isModalOpen() {
    const modal = document.getElementById('diagnostics-modal');
    return Boolean(modal && !modal.classList.contains('hidden'));
  }

  function syncNativeLogs() {
    if (!global.MicahFileBridge || typeof global.MicahFileBridge.getNativeLogsJson !== 'function') {
      return;
    }
    try {
      const raw = global.MicahFileBridge.getNativeLogsJson();
      const nativeEntries = JSON.parse(raw || '[]');
      if (!Array.isArray(nativeEntries)) return;

      const existingKeys = new Set(logs.map((l) => `${l.time}|${l.tag}|${l.message}`));
      for (const item of nativeEntries) {
        const key = `${item.time}|${item.tag}|${item.message}`;
        if (!existingKeys.has(key)) {
          logs.push({
            time: item.time || formatTime(),
            level: (item.level || 'INFO').toUpperCase(),
            tag: item.tag || 'Native',
            message: String(item.message || '')
          });
          existingKeys.add(key);
        }
      }
      while (logs.length > MAX_LOGS) {
        logs.shift();
      }
      recalculateErrorCount();
    } catch (err) {
      pushEntry('WARN', 'Diagnostics', 'Failed to parse native logs: ' + err.message);
    }
  }

  function recalculateErrorCount() {
    errorCount = logs.reduce((acc, item) => acc + (item.level === 'ERROR' ? 1 : 0), 0);
    updateErrorBadge();
  }

  function updateSystemSummary() {
    const el = document.getElementById('diag-sys-summary');
    if (!el) return;
    if (global.MicahFileBridge && typeof global.MicahFileBridge.getAppInfoJson === 'function') {
      try {
        const info = JSON.parse(global.MicahFileBridge.getAppInfoJson());
        el.textContent = `${info.appName} v${info.versionName} | SDK ${info.sdkInt} | ${info.deviceModel} | Heap ${info.maxHeapMb}MB`;
        return;
      } catch (_) {
        // Fallback below
      }
    }
    el.textContent = `Web Preview Mode | ${navigator.userAgent.slice(0, 64)}`;
  }

  function renderLogList() {
    const listEl = document.getElementById('diag-log-list');
    if (!listEl) return;

    const filtered = activeLevelFilter === 'ALL'
      ? logs
      : logs.filter((item) => item.level === activeLevelFilter);

    if (filtered.length === 0) {
      listEl.innerHTML = `<div class="empty-state">No log entries for filter: ${escapeHtml(activeLevelFilter)}</div>`;
      return;
    }

    const html = filtered
      .slice()
      .reverse()
      .map((item) => `
        <div class="log-item lvl-${escapeHtml(item.level)}">
          <div class="log-head">
            <strong>[${escapeHtml(item.level)}]</strong>
            <span>${escapeHtml(item.time)}</span> &bull;
            <span>${escapeHtml(item.tag)}</span>
          </div>
          <div class="log-msg">${escapeHtml(item.message).replace(/\n/g, '<br>')}</div>
        </div>
      `)
      .join('');

    listEl.innerHTML = html;
  }

  function openModal() {
    const modal = document.getElementById('diagnostics-modal');
    if (!modal) return;
    syncNativeLogs();
    updateSystemSummary();
    modal.classList.remove('hidden');
    renderLogList();
  }

  function closeModal() {
    const modal = document.getElementById('diagnostics-modal');
    if (!modal) return;
    modal.classList.add('hidden');
  }

  function clearAll() {
    logs.length = 0;
    errorCount = 0;
    updateErrorBadge();
    if (global.MicahFileBridge && typeof global.MicahFileBridge.clearNativeLogs === 'function') {
      try {
        global.MicahFileBridge.clearNativeLogs();
      } catch (_) {
        // Ignore bridge error
      }
    }
    renderLogList();
  }

  async function copyLogsToClipboard() {
    const summaryEl = document.getElementById('diag-sys-summary');
    const header = summaryEl ? `=== ${summaryEl.textContent} ===\n` : '=== MICAH Office Next Logs ===\n';
    const body = logs.map((l) => `[${l.time}] [${l.level}] [${l.tag}] ${l.message}`).join('\n');
    const fullText = header + (body || '(empty)');

    try {
      if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
        await navigator.clipboard.writeText(fullText);
      } else {
        fallbackCopyText(fullText);
      }
      if (global.MicahApp && typeof global.MicahApp.toast === 'function') {
        global.MicahApp.toast(
          global.MicahI18n ? global.MicahI18n.t('diag.copied') : 'Logs copied to clipboard',
          'success'
        );
      }
    } catch (_) {
      fallbackCopyText(fullText);
    }
  }

  function fallbackCopyText(text) {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.setAttribute('readonly', '');
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    try {
      document.execCommand('copy');
    } catch (_) {
      // Ignore clipboard failure
    }
    document.body.removeChild(ta);
  }

  // Capture global JS errors & unhandled promise rejections immediately
  global.addEventListener('error', (event) => {
    const loc = event.filename ? ` (${event.filename.split('/').pop()}:${event.lineno}:${event.colno})` : '';
    pushEntry('ERROR', 'WindowError', `${event.message || 'Script error'}${loc}`);
  });

  global.addEventListener('unhandledrejection', (event) => {
    pushEntry('ERROR', 'UnhandledPromise', event.reason || 'Promise rejected');
  });

  // Mirror console.error & console.warn into the in-app diagnostics panel
  const origError = console.error.bind(console);
  const origWarn = console.warn.bind(console);

  console.error = function (...args) {
    pushEntry('ERROR', 'Console', args.map(safeStringify).join(' '));
    origError(...args);
  };

  console.warn = function (...args) {
    pushEntry('WARN', 'Console', args.map(safeStringify).join(' '));
    origWarn(...args);
  };

  // Wire Diagnostics UI controls after DOM loads
  document.addEventListener('DOMContentLoaded', () => {
    const btnOpen = document.getElementById('btn-open-diag');
    const btnClose = document.getElementById('btn-close-diag');
    const btnRefresh = document.getElementById('btn-diag-refresh');
    const btnCopy = document.getElementById('btn-diag-copy');
    const btnClear = document.getElementById('btn-diag-clear');
    const levelPills = document.getElementById('diag-level-pills');
    const backdrop = document.getElementById('diagnostics-modal');

    if (btnOpen) btnOpen.addEventListener('click', openModal);
    if (btnClose) btnClose.addEventListener('click', closeModal);
    if (btnRefresh) {
      btnRefresh.addEventListener('click', () => {
        syncNativeLogs();
        renderLogList();
      });
    }
    if (btnCopy) btnCopy.addEventListener('click', copyLogsToClipboard);
    if (btnClear) btnClear.addEventListener('click', clearAll);

    if (levelPills) {
      levelPills.addEventListener('click', (e) => {
        const pill = e.target.closest('.pill[data-level]');
        if (!pill) return;
        activeLevelFilter = pill.getAttribute('data-level') || 'ALL';
        levelPills.querySelectorAll('.pill').forEach((p) => p.classList.remove('active'));
        pill.classList.add('active');
        renderLogList();
      });
    }

    if (backdrop) {
      backdrop.addEventListener('click', (e) => {
        if (e.target === backdrop) closeModal();
      });
    }

    syncNativeLogs();
  });

  global.MicahDiag = {
    log: (level, tag, message) => pushEntry(level, tag, message),
    info: (tag, message) => pushEntry('INFO', tag, message),
    warn: (tag, message) => pushEntry('WARN', tag, message),
    error: (tag, message) => pushEntry('ERROR', tag, message),
    ingestNativeLog: (entry) => {
      if (!entry) return;
      pushEntry(entry.level || 'INFO', entry.tag || 'Native', entry.message || '', entry.time);
    },
    openModal,
    closeModal,
    isOpen: isModalOpen,
    refreshFromNative: () => {
      syncNativeLogs();
      if (isModalOpen()) renderLogList();
    },
    clearAll,
    copyLogs: copyLogsToClipboard
  };
})(window);

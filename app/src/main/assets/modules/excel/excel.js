/**
 * MICAH Office Next — Excel / XLSX Studio Module
 * Powered by HyperFormula (400+ real offline Excel formulas) and xlsx-js-style (.xlsx/.csv I/O).
 * Supports full cell style import/export, 60fps virtualized grid scrolling for large workbooks,
 * multi-sheet tabs, live formula bar, merge cells, sort/filter, freeze panes, undo/redo, and drafts.
 */
(function (global) {
  'use strict';

  // Register Excel Studio bilingual strings
  if (global.MicahI18n && typeof global.MicahI18n.extendDictionary === 'function') {
    global.MicahI18n.extendDictionary(
      {
        'xl.fileMenu': 'File',
        'xl.tabHome': 'Format',
        'xl.tabData': 'Data & Grid',
        'xl.clearFmt': 'Clear Fmt',
        'xl.merge': 'Merge',
        'xl.freezeRow': 'Freeze Row 1',
        'xl.freezeCol': 'Freeze Col A',
        'xl.filterPlaceholder': 'Filter col...',
        'xl.formulaPlaceholder': 'Value or =SUM(A1:A10)...',
        'xl.fxTitle': 'Offline Formula Library (400+)',
        'xl.fileActionsTitle': 'Workbook Actions',
        'xl.actNew': 'New Blank',
        'xl.actOpen': 'Open .XLSX / .CSV',
        'xl.actSaveAs': 'Save As .XLSX',
        'xl.actExportCsv': 'Export .CSV',
        'xl.actShare': 'Share as .XLSX'
      },
      {
        'xl.fileMenu': 'ፋይል',
        'xl.tabHome': 'ቅርጽ (Format)',
        'xl.tabData': 'ዳታ እና ሠንጠረዥ',
        'xl.clearFmt': 'ቅርጽ አጽዳ',
        'xl.merge': 'አዋህድ (Merge)',
        'xl.freezeRow': 'ረድፍ 1 አቁም',
        'xl.freezeCol': 'ዓምድ A አቁም',
        'xl.filterPlaceholder': 'ዓምድ አጣራ...',
        'xl.formulaPlaceholder': 'ዋጋ ወይም =SUM(A1:A10)...',
        'xl.fxTitle': 'የፎርሙላ ቤተ-መጻሕፍት (400+)',
        'xl.fileActionsTitle': 'የExcel ተግባራት',
        'xl.actNew': 'አዲስ ባዶ ሠንጠረዥ',
        'xl.actOpen': '.XLSX / .CSV ክፈት',
        'xl.actSaveAs': 'እንደ .XLSX አስቀምጥ',
        'xl.actExportCsv': 'እንደ .CSV ላክ',
        'xl.actShare': 'እንደ .XLSX አጋራ'
      }
    );
  }

  const DEFAULT_ROWS = 40;
  const DEFAULT_COLS = 14;
  const MAX_UNDO_STACK = 45;
  const VIRTUAL_THRESHOLD = 60;
  const VIRTUAL_OVERSCAN = 14;
  const MAX_HF_CELLS = 120000;
  const MAX_DRAFT_CHARS = 3500000;

  const FEATURED_FORMULAS = [
    { name: 'SUM', syntax: '=SUM(A1:A10)', desc: 'Adds all numeric values in a range' },
    { name: 'AVERAGE', syntax: '=AVERAGE(A1:A10)', desc: 'Calculates the arithmetic mean' },
    { name: 'IF', syntax: '=IF(A1>=50, "Pass", "Fail")', desc: 'Returns one value if true, another if false' },
    { name: 'VLOOKUP', syntax: '=VLOOKUP(A2, D2:F20, 2, FALSE)', desc: 'Looks up a value in the first column of a table' },
    { name: 'COUNTIF', syntax: '=COUNTIF(A1:A20, ">50")', desc: 'Counts cells that meet a condition' },
    { name: 'SUMIF', syntax: '=SUMIF(A1:A20, "Food", B1:B20)', desc: 'Sums cells matching criteria' },
    { name: 'MAX', syntax: '=MAX(A1:A10)', desc: 'Returns the largest number' },
    { name: 'MIN', syntax: '=MIN(A1:A10)', desc: 'Returns the smallest number' },
    { name: 'COUNT', syntax: '=COUNT(A1:A10)', desc: 'Counts numeric cells in a range' },
    { name: 'COUNTA', syntax: '=COUNTA(A1:A10)', desc: 'Counts non-empty cells' },
    { name: 'ROUND', syntax: '=ROUND(A1, 2)', desc: 'Rounds a number to specified digits' },
    { name: 'STDEV.S', syntax: '=STDEV.S(A1:A20)', desc: 'Sample standard deviation' },
    { name: 'MEDIAN', syntax: '=MEDIAN(A1:A20)', desc: 'Returns the median (middle) value' },
    { name: 'VAR.S', syntax: '=VAR.S(A1:A20)', desc: 'Sample variance' },
    { name: 'CORREL', syntax: '=CORREL(A1:A10, B1:B10)', desc: 'Correlation coefficient between two ranges' },
    { name: 'PMT', syntax: '=PMT(0.08/12, 60, -100000)', desc: 'Loan payment per period' },
    { name: 'CONCATENATE', syntax: '=CONCATENATE(A1, " ", B1)', desc: 'Joins multiple text strings' },
    { name: 'TODAY', syntax: '=TODAY()', desc: 'Returns current date serial' }
  ];

  let rootEl = null;
  let hfInstance = null;
  let hfDisabledForSize = false;

  // Workbook State
  let workbook = {
    sheets: [],
    activeSheetIndex: 0
  };

  let currentFileUri = '';
  let currentFileExt = 'xlsx';
  let currentCanWrite = false;
  let draftId = 'excel_active';
  let isDirty = false;
  let autosaveTimer = null;

  // Selection & Inline Edit State
  let selAnchor = { r: 0, c: 0 };
  let selFocus = { r: 0, c: 0 };
  let inlineEditing = false;
  let lastTapCell = { r: -1, c: -1, time: 0 };
  let longPressTimer = null;
  let longPressFired = false;

  // Undo / Redo Stack
  let undoStack = [];
  let redoStack = [];

  // Virtualization State
  let vScrollHost = null;
  let vScrollListener = null;
  let vScrollRaf = 0;
  let vRowHeight = 32;
  let vLastStart = -1;
  let vLastEnd = -1;
  let vLastTotal = -1;

  // Cached all HyperFormula function names
  let allFormulaNames = null;

  const $ = (id) => (rootEl ? rootEl.querySelector(`#${id}`) : null);

  function yieldFrame() {
    return new Promise((resolve) => setTimeout(resolve, 0));
  }

  // =========================================================================
  // Address & Grid Coordinate Utilities
  // =========================================================================

  function colToLetter(colIdx) {
    let n = colIdx + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function letterToCol(letters) {
    const s = String(letters || '').toUpperCase().trim();
    if (!/^[A-Z]+$/.test(s)) return -1;
    let col = 0;
    for (let i = 0; i < s.length; i++) {
      col = col * 26 + (s.charCodeAt(i) - 64);
    }
    return col - 1;
  }

  function cellAddress(r, c) {
    return `${colToLetter(c)}${r + 1}`;
  }

  function parseCellRef(refStr) {
    const m = String(refStr || '').trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
    if (!m) return null;
    const c = letterToCol(m[1]);
    const r = parseInt(m[2], 10) - 1;
    if (c < 0 || r < 0) return null;
    return { r, c };
  }

  function parseRangeRef(str) {
    const parts = String(str || '').trim().toUpperCase().split(':');
    if (parts.length === 1) {
      const p = parseCellRef(parts[0]);
      return p ? { r1: p.r, c1: p.c, r2: p.r, c2: p.c } : null;
    }
    if (parts.length === 2) {
      const a = parseCellRef(parts[0]);
      const b = parseCellRef(parts[1]);
      if (!a || !b) return null;
      return {
        r1: Math.min(a.r, b.r),
        c1: Math.min(a.c, b.c),
        r2: Math.max(a.r, b.r),
        c2: Math.max(a.c, b.c)
      };
    }
    return null;
  }

  function getSelectionBounds() {
    return {
      r1: Math.min(selAnchor.r, selFocus.r),
      c1: Math.min(selAnchor.c, selFocus.c),
      r2: Math.max(selAnchor.r, selFocus.r),
      c2: Math.max(selAnchor.c, selFocus.c)
    };
  }

  function styleKey(r, c) {
    return `${r},${c}`;
  }

  function activeSheet() {
    return workbook.sheets[workbook.activeSheetIndex] || workbook.sheets[0];
  }

  function createEmptyGrid(rows, cols) {
    const grid = new Array(rows);
    for (let r = 0; r < rows; r++) {
      grid[r] = new Array(cols).fill('');
    }
    return grid;
  }

  function createSheetModel(name, rows = DEFAULT_ROWS, cols = DEFAULT_COLS) {
    return {
      name: name || 'Sheet1',
      rows,
      cols,
      data: createEmptyGrid(rows, cols),
      styles: {},      // key "r,c" -> { bold, italic, color, bg, align, numFmt, border }
      merges: [],      // [{ r1, c1, r2, c2 }]
      colWidths: {},   // colIndex -> charWidth
      freezeRow1: false,
      freezeColA: false,
      filterCol: -1,
      filterQuery: ''
    };
  }

  function ensureSheetDimensions(sheet, minRows, minCols) {
    if (minCols > sheet.cols) {
      const addC = minCols - sheet.cols;
      for (let r = 0; r < sheet.data.length; r++) {
        for (let k = 0; k < addC; k++) sheet.data[r].push('');
      }
      sheet.cols = minCols;
    }
    if (minRows > sheet.rows) {
      while (sheet.data.length < minRows) {
        sheet.data.push(new Array(sheet.cols).fill(''));
      }
      sheet.rows = minRows;
    }
  }

  function sanitizeXlsxName(raw) {
    const base = String(raw || 'Untitled')
      .replace(/\.[^.]+$/, '')
      .replace(/[\\/:*?"<>|]/g, '_')
      .trim() || 'Untitled';
    return `${base}.xlsx`;
  }

  function parseRawCellInput(str) {
    if (str === null || str === undefined) return '';
    const raw = String(str);
    const trimmed = raw.trim();
    if (trimmed === '') return '';
    if (trimmed.startsWith('=')) return trimmed;
    if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
      const n = Number(trimmed);
      if (Number.isFinite(n)) return n;
    }
    if (trimmed.toUpperCase() === 'TRUE') return true;
    if (trimmed.toUpperCase() === 'FALSE') return false;
    return raw;
  }

  // =========================================================================
  // Built-In Pro Spreadsheet Templates
  // =========================================================================

  function applyTemplate(templateId) {
    const titleEl = $('xl-doc-title');

    if (templateId === 'monthly_budget') {
      if (titleEl) titleEl.value = 'Monthly_Budget.xlsx';
      const sh = createSheetModel('Budget', 35, 10);
      sh.freezeRow1 = true;

      const rows = [
        ['Category', 'Planned (ETB)', 'Actual (ETB)', 'Difference', 'Status'],
        ['Rent & Housing', 8500, 8500, '=B2-C2', '=IF(D2>=0,"On Budget","Over")'],
        ['Food & Groceries', 6000, 5650, '=B3-C3', '=IF(D3>=0,"On Budget","Over")'],
        ['Transport', 2200, 2450, '=B4-C4', '=IF(D4>=0,"On Budget","Over")'],
        ['Internet & Mobile', 1200, 1100, '=B5-C5', '=IF(D5>=0,"On Budget","Over")'],
        ['Books & Supplies', 1500, 1300, '=B6-C6', '=IF(D6>=0,"On Budget","Over")'],
        ['Savings', 4000, 4500, '=B7-C7', '=IF(D7>=0,"On Budget","Over")'],
        ['TOTAL', '=SUM(B2:B7)', '=SUM(C2:C7)', '=SUM(D2:D7)', '=IF(D8>=0,"Surplus","Deficit")'],
        ['AVERAGE', '=AVERAGE(B2:B7)', '=AVERAGE(C2:C7)', '=AVERAGE(D2:D7)', '=COUNTIF(E2:E7,"On Budget")']
      ];

      rows.forEach((row, r) => {
        row.forEach((val, c) => {
          sh.data[r][c] = val;
        });
      });

      for (let c = 0; c < 5; c++) {
        sh.styles[styleKey(0, c)] = { bold: true, bg: '#0C2144', color: '#F5FAFF', align: 'center', border: true };
        sh.styles[styleKey(7, c)] = { bold: true, bg: '#DCFCE7', color: '#064E3B', border: true, numFmt: c >= 1 && c <= 3 ? 'etb' : 'general' };
        sh.styles[styleKey(8, c)] = { italic: true, bg: '#E0F2FE', border: true, numFmt: c >= 1 && c <= 3 ? 'etb' : 'general' };
      }
      for (let r = 1; r <= 6; r++) {
        for (let c = 1; c <= 3; c++) {
          sh.styles[styleKey(r, c)] = { numFmt: 'etb', align: 'right' };
        }
        sh.styles[styleKey(r, 4)] = { align: 'center', bold: true };
      }

      workbook = { sheets: [sh], activeSheetIndex: 0 };
    } else if (templateId === 'grade_stats') {
      if (titleEl) titleEl.value = 'Grade_Stats_Sheet.xlsx';
      const sh = createSheetModel('Statistics', 35, 10);
      sh.freezeRow1 = true;

      const rows = [
        ['Course / Subject', 'Credit', 'Midterm (40)', 'Final (60)', 'Total (100)', 'Grade'],
        ['Applied Statistics', 4, 34, 52, '=C2+D2', '=IF(E2>=85,"A",IF(E2>=75,"B+",IF(E2>=65,"B","C")))'],
        ['Probability Theory', 4, 31, 49, '=C3+D3', '=IF(E3>=85,"A",IF(E3>=75,"B+",IF(E3>=65,"B","C")))'],
        ['Regression Analysis', 3, 36, 53, '=C4+D4', '=IF(E4>=85,"A",IF(E4>=75,"B+",IF(E4>=65,"B","C")))'],
        ['Sampling Methods', 3, 30, 48, '=C5+D5', '=IF(E5>=85,"A",IF(E5>=75,"B+",IF(E5>=65,"B","C")))'],
        ['Research Seminar', 3, 35, 55, '=C6+D6', '=IF(E6>=85,"A",IF(E6>=75,"B+",IF(E6>=65,"B","C")))'],
        ['', '', '', '', '', ''],
        ['Summary Metric', 'Value', '', '', '', ''],
        ['Mean Score', '=AVERAGE(E2:E6)', '', '', '', ''],
        ['Highest Score', '=MAX(E2:E6)', '', '', '', ''],
        ['Lowest Score', '=MIN(E2:E6)', '', '', '', ''],
        ['Std Deviation', '=STDEV.S(E2:E6)', '', '', '', ''],
        ['A Grades Count', '=COUNTIF(F2:F6,"A")', '', '', '', '']
      ];

      rows.forEach((row, r) => {
        row.forEach((val, c) => {
          sh.data[r][c] = val;
        });
      });

      for (let c = 0; c < 6; c++) {
        sh.styles[styleKey(0, c)] = { bold: true, bg: '#0C2144', color: '#F5FAFF', align: 'center', border: true };
      }
      for (let r = 1; r <= 5; r++) {
        sh.styles[styleKey(r, 4)] = { bold: true, align: 'right', numFmt: 'number' };
        sh.styles[styleKey(r, 5)] = { bold: true, align: 'center', bg: '#ECFCCB' };
      }
      sh.styles[styleKey(7, 0)] = { bold: true, bg: '#DBEAFE', border: true };
      sh.styles[styleKey(7, 1)] = { bold: true, bg: '#DBEAFE', border: true };
      for (let r = 8; r <= 12; r++) {
        sh.styles[styleKey(r, 0)] = { bold: true };
        sh.styles[styleKey(r, 1)] = { bold: true, numFmt: r === 12 ? 'integer' : 'number', align: 'right' };
      }

      workbook = { sheets: [sh], activeSheetIndex: 0 };
    } else {
      if (titleEl) titleEl.value = 'Untitled.xlsx';
      workbook = {
        sheets: [createSheetModel('Sheet1', DEFAULT_ROWS, DEFAULT_COLS)],
        activeSheetIndex: 0
      };
    }

    selAnchor = { r: 0, c: 0 };
    selFocus = { r: 0, c: 0 };
    undoStack = [];
    redoStack = [];
    isDirty = false;
    rebuildHyperFormula();
  }
  // =========================================================================
  // HyperFormula Engine Integration (400+ Real Offline Excel Formulas)
  // =========================================================================

  function destroyHyperFormula() {
    if (hfInstance && typeof hfInstance.destroy === 'function') {
      try {
        hfInstance.destroy();
      } catch (_) {
        // Ignore cleanup errors
      }
    }
    hfInstance = null;
  }

  function computeTrimmedBounds(sh) {
    let maxR = 0;
    let maxC = 0;
    let hasFormula = false;
    for (let r = 0; r < sh.rows; r++) {
      const row = sh.data[r];
      if (!row) continue;
      for (let c = 0; c < sh.cols; c++) {
        const v = row[c];
        if (v !== '' && v !== null && v !== undefined) {
          if (r > maxR) maxR = r;
          if (c > maxC) maxC = c;
          if (!hasFormula && typeof v === 'string' && v.trim().startsWith('=')) {
            hasFormula = true;
          }
        }
      }
    }
    return { rows: maxR + 1, cols: maxC + 1, hasFormula };
  }

  function rebuildHyperFormula() {
    destroyHyperFormula();
    hfDisabledForSize = false;

    if (!global.HyperFormula || typeof global.HyperFormula.buildFromSheets !== 'function') {
      console.warn('HyperFormula library not loaded; formulas will display raw.');
      return;
    }

    let totalTrimmedCells = 0;
    let anyFormula = false;
    const boundsList = [];

    for (const sh of workbook.sheets) {
      const b = computeTrimmedBounds(sh);
      boundsList.push(b);
      totalTrimmedCells += b.rows * b.cols;
      if (b.hasFormula) anyFormula = true;
    }

    // Protect mobile WebView RAM on massive plain-data spreadsheets (e.g. 50,000-row CSV)
    if (totalTrimmedCells > MAX_HF_CELLS && !anyFormula) {
      hfDisabledForSize = true;
      return;
    }

    const sheetsPayload = {};
    for (let i = 0; i < workbook.sheets.length; i++) {
      const sh = workbook.sheets[i];
      const b = boundsList[i];
      const rLimit = Math.min(sh.rows, Math.max(b.rows, DEFAULT_ROWS));
      const cLimit = Math.min(sh.cols, Math.max(b.cols, DEFAULT_COLS));
      const mat = new Array(rLimit);
      for (let r = 0; r < rLimit; r++) {
        const srcRow = sh.data[r];
        const outRow = new Array(cLimit);
        for (let c = 0; c < cLimit; c++) {
          const val = srcRow ? srcRow[c] : '';
          outRow[c] = (val === '' || val === undefined) ? null : val;
        }
        mat[r] = outRow;
      }
      sheetsPayload[sh.name] = mat;
    }

    try {
      hfInstance = global.HyperFormula.buildFromSheets(sheetsPayload, {
        licenseKey: 'gpl-v3'
      });
    } catch (err) {
      console.error('HyperFormula build failed:', err);
      hfInstance = null;
    }
  }

  function getEvaluatedValue(sheet, r, c) {
    const raw = (sheet.data[r] && sheet.data[r][c] !== undefined) ? sheet.data[r][c] : '';
    if (raw === '' || raw === null || raw === undefined) {
      return { value: '', isError: false, isFormula: false };
    }

    const isFormula = typeof raw === 'string' && raw.trim().startsWith('=');
    if (!hfInstance || (!isFormula && hfDisabledForSize)) {
      return { value: raw, isError: false, isFormula };
    }

    try {
      const sheetId = hfInstance.getSheetId(sheet.name);
      if (sheetId === undefined) {
        return { value: raw, isError: false, isFormula };
      }
      const val = hfInstance.getCellValue({ sheet: sheetId, row: r, col: c });
      if (val === null || val === undefined) {
        return { value: isFormula ? '' : raw, isError: false, isFormula };
      }
      if (typeof val === 'object' && val !== null && val.value !== undefined) {
        return { value: String(val.value), isError: true, isFormula };
      }
      return { value: val, isError: false, isFormula };
    } catch (_) {
      return { value: raw, isError: false, isFormula };
    }
  }

  function formatEvaluatedDisplay(evalObj, style) {
    if (evalObj.isError) return evalObj.value;
    const v = evalObj.value;
    if (v === '' || v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';

    if (typeof v === 'number' && Number.isFinite(v)) {
      const fmt = (style && style.numFmt) || 'general';
      if (fmt === 'number') {
        return v.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      }
      if (fmt === 'integer') {
        return Math.round(v).toLocaleString();
      }
      if (fmt === 'currency') {
        return '$' + v.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      }
      if (fmt === 'etb') {
        return 'ETB ' + v.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      }
      if (fmt === 'percent') {
        return (v * 100).toLocaleString(undefined, { minimumFractionDigits: 1, maximumFractionDigits: 2 }) + '%';
      }
      return Number(v.toPrecision(12)).toString();
    }

    return String(v);
  }

  function setCellRawValue(sheet, r, c, inputStr) {
    ensureSheetDimensions(sheet, r + 1, c + 1);
    const parsed = parseRawCellInput(inputStr);
    sheet.data[r][c] = parsed;

    const isFormula = typeof parsed === 'string' && parsed.startsWith('=');
    if (hfDisabledForSize && !isFormula) {
      return;
    }

    if (hfInstance) {
      try {
        const sheetId = hfInstance.getSheetId(sheet.name);
        if (sheetId !== undefined) {
          hfInstance.setCellContents(
            { sheet: sheetId, row: r, col: c },
            [[parsed === '' ? null : parsed]]
          );
          return;
        }
      } catch (_) {
        // Fallback to full rebuild if cell exceeded HF sheet dimensions
      }
    }
    rebuildHyperFormula();
  }

  // =========================================================================
  // Undo / Redo History & Auto-Save Drafts (Memory-Aware for Large Files)
  // =========================================================================

  function getWorkbookCellEstimate() {
    let total = 0;
    for (const sh of workbook.sheets) {
      total += sh.rows * sh.cols;
    }
    return total;
  }

  function getDynamicUndoLimit() {
    const est = getWorkbookCellEstimate();
    if (est > 200000) return 3;
    if (est > 50000) return 10;
    return MAX_UNDO_STACK;
  }

  function cloneWorkbookSnapshot() {
    return JSON.stringify({
      workbook,
      selAnchor,
      selFocus
    });
  }

  function pushUndoSnapshot() {
    const limit = getDynamicUndoLimit();
    try {
      undoStack.push(cloneWorkbookSnapshot());
      while (undoStack.length > limit) {
        undoStack.shift();
      }
      redoStack = [];
    } catch (_) {
      undoStack = [];
    }
    scheduleAutosave();
  }

  function performUndo() {
    if (undoStack.length === 0) {
      global.MicahApp.toast('Nothing to undo', 'info', 1400);
      return;
    }
    redoStack.push(cloneWorkbookSnapshot());
    const prev = JSON.parse(undoStack.pop());
    workbook = prev.workbook;
    selAnchor = prev.selAnchor || { r: 0, c: 0 };
    selFocus = prev.selFocus || { r: 0, c: 0 };
    rebuildHyperFormula();
    renderAll();
    scheduleAutosave();
  }

  function performRedo() {
    if (redoStack.length === 0) {
      global.MicahApp.toast('Nothing to redo', 'info', 1400);
      return;
    }
    undoStack.push(cloneWorkbookSnapshot());
    const next = JSON.parse(redoStack.pop());
    workbook = next.workbook;
    selAnchor = next.selAnchor || { r: 0, c: 0 };
    selFocus = next.selFocus || { r: 0, c: 0 };
    rebuildHyperFormula();
    renderAll();
    scheduleAutosave();
  }

  function setAutosaveBadge(text, color) {
    const el = $('xl-autosave-badge');
    if (!el) return;
    el.textContent = text;
    el.style.color = color || 'var(--neon-lime)';
  }

  function scheduleAutosave() {
    isDirty = true;
    setAutosaveBadge('Saving...', 'var(--electric-cyan)');
    if (autosaveTimer) clearTimeout(autosaveTimer);
    const delay = getWorkbookCellEstimate() > 50000 ? 2200 : 1000;
    autosaveTimer = setTimeout(() => {
      persistDraftNow();
    }, delay);
  }

  async function persistDraftNow() {
    if (getWorkbookCellEstimate() > 250000) {
      setAutosaveBadge('Large File — Use Save', 'var(--electric-cyan)');
      return;
    }
    const titleEl = $('xl-doc-title');
    const payload = {
      title: titleEl ? titleEl.value : 'Untitled.xlsx',
      currentFileUri,
      currentFileExt,
      workbook,
      savedAt: Date.now()
    };
    try {
      const serialized = JSON.stringify(payload);
      if (serialized.length > MAX_DRAFT_CHARS) {
        setAutosaveBadge('Large File — Use Save', 'var(--electric-cyan)');
        return;
      }
      await global.MicahBridge.file.saveDraft('excel', draftId, payload);
      setAutosaveBadge('Draft Saved', 'var(--neon-lime)');
    } catch (err) {
      console.warn('Excel draft autosave failed:', err);
      setAutosaveBadge('Draft Error', 'var(--danger-red)');
    }
  }
  // =========================================================================
  // 60fps Virtualized Spreadsheet Grid Rendering, Merges & Column Filtering
  // =========================================================================

  function buildMergeLookup(sheet) {
    const anchors = new Map(); // "r,c" -> { rowSpan, colSpan, merge }
    const covered = new Set(); // "r,c" hidden by a merge anchor

    for (const m of sheet.merges || []) {
      const r1 = Math.max(0, Math.min(m.r1, m.r2));
      const c1 = Math.max(0, Math.min(m.c1, m.c2));
      const r2 = Math.min(sheet.rows - 1, Math.max(m.r1, m.r2));
      const c2 = Math.min(sheet.cols - 1, Math.max(m.c1, m.c2));
      if (r1 === r2 && c1 === c2) continue;

      anchors.set(styleKey(r1, c1), {
        rowSpan: r2 - r1 + 1,
        colSpan: c2 - c1 + 1,
        merge: { r1, c1, r2, c2 }
      });

      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          if (r === r1 && c === c1) continue;
          covered.add(styleKey(r, c));
        }
      }
    }
    return { anchors, covered };
  }

  function rowPassesFilter(sheet, r) {
    if (sheet.filterCol < 0 || !sheet.filterQuery) return true;
    if (r === 0) return true;
    const evalObj = getEvaluatedValue(sheet, r, sheet.filterCol);
    const st = sheet.styles[styleKey(r, sheet.filterCol)];
    const txt = formatEvaluatedDisplay(evalObj, st).toLowerCase();
    return txt.includes(sheet.filterQuery.toLowerCase());
  }

  function getFilteredRowIndices(sheet) {
    const hasFilter = sheet.filterCol >= 0 && Boolean(sheet.filterQuery);
    const out = [];
    for (let r = 0; r < sheet.rows; r++) {
      if (!hasFilter || rowPassesFilter(sheet, r)) {
        out.push(r);
      }
    }
    return out;
  }

  function buildRowHtml(sh, r, bounds, anchors, covered) {
    const isRowSel = r >= bounds.r1 && r <= bounds.r2;
    const isRangeMulti = !(bounds.r1 === bounds.r2 && bounds.c1 === bounds.c2);
    let tr = `<tr data-row="${r}"><th class="xl-row-hdr ${isRowSel ? 'hdr-active' : ''}" data-row-hdr="${r}">${r + 1}</th>`;

    for (let c = 0; c < sh.cols; c++) {
      const key = styleKey(r, c);
      if (covered.has(key)) continue;

      const mergeMeta = anchors.get(key);
      const spanAttrs = mergeMeta
        ? ` rowspan="${mergeMeta.rowSpan}" colspan="${mergeMeta.colSpan}"`
        : '';

      const evalObj = getEvaluatedValue(sh, r, c);
      const st = sh.styles[key] || {};
      const display = formatEvaluatedDisplay(evalObj, st);

      const isActive = r === selAnchor.r && c === selAnchor.c;
      const inRange = r >= bounds.r1 && r <= bounds.r2 && c >= bounds.c1 && c <= bounds.c2;

      const cls = ['xl-cell'];
      if (c === 0) cls.push('xl-col-0');
      if (inRange && isRangeMulti) cls.push('xl-in-range');
      if (isActive) cls.push('xl-active');
      if (evalObj.isError) cls.push('xl-err');

      const cssRules = [];
      if (st.bold) cssRules.push('font-weight:700');
      if (st.italic) cssRules.push('font-style:italic');
      if (st.color) cssRules.push(`color:${st.color}`);
      if (st.bg) cssRules.push(`background-color:${st.bg}`);
      if (st.border) cssRules.push('box-shadow:inset 0 0 0 1px rgba(100,116,139,0.55)');
      if (st.align) {
        cssRules.push(`text-align:${st.align}`);
      } else if (typeof evalObj.value === 'number') {
        cssRules.push('text-align:right');
      }

      const styleAttr = cssRules.length ? ` style="${cssRules.join(';')}"` : '';
      tr += `<td class="${cls.join(' ')}" data-r="${r}" data-c="${c}"${spanAttrs}${styleAttr}>${global.MicahApp.escapeHtml(display)}</td>`;
    }

    tr += '</tr>';
    return tr;
  }

  function renderGridHeader() {
    const table = $('xl-grid-table');
    const thead = $('xl-grid-head');
    if (!table || !thead) return;

    const sh = activeSheet();
    const bounds = getSelectionBounds();

    table.classList.toggle('freeze-row1', Boolean(sh.freezeRow1));
    table.classList.toggle('freeze-colA', Boolean(sh.freezeColA));

    let headHtml = '<tr><th class="xl-corner" data-corner="1">&#9698;</th>';
    for (let c = 0; c < sh.cols; c++) {
      const isColSel = c >= bounds.c1 && c <= bounds.c2;
      const filterMark = (sh.filterCol === c && sh.filterQuery) ? ' &#9662;' : '';
      headHtml += `<th class="${isColSel ? 'hdr-active' : ''}" data-col-hdr="${c}">${colToLetter(c)}${filterMark}</th>`;
    }
    headHtml += '</tr>';
    thead.innerHTML = headHtml;
  }

  function expandWindowForVerticalMerges(sh, filtered, startIdx, endIdx, minStart) {
    if (!sh.merges || sh.merges.length === 0) {
      return { startIdx, endIdx };
    }
    const startRow = filtered[startIdx];
    const endRow = filtered[endIdx];
    let nextStartRow = startRow;
    let nextEndRow = endRow;

    for (const m of sh.merges) {
      const r1 = Math.min(m.r1, m.r2);
      const r2 = Math.max(m.r1, m.r2);
      if (r1 === r2) continue;
      if (r1 <= nextEndRow && r2 >= nextStartRow) {
        if (r1 < nextStartRow) nextStartRow = r1;
        if (r2 > nextEndRow) nextEndRow = r2;
      }
    }

    let s = startIdx;
    let e = endIdx;
    while (s > minStart && filtered[s] > nextStartRow) s--;
    while (e < filtered.length - 1 && filtered[e] < nextEndRow) e++;
    return { startIdx: s, endIdx: e };
  }

  function renderGridBody(force = true) {
    const tbody = $('xl-grid-body');
    if (!tbody) return;
    if (inlineEditing && !force) return;

    const sh = activeSheet();
    const filtered = getFilteredRowIndices(sh);
    const total = filtered.length;
    const bounds = getSelectionBounds();
    const { anchors, covered } = buildMergeLookup(sh);

    // Direct render for compact sheets (<= 60 visible rows)
    if (total <= VIRTUAL_THRESHOLD) {
      vLastStart = 0;
      vLastEnd = total - 1;
      vLastTotal = total;
      const rowsHtml = new Array(total);
      for (let i = 0; i < total; i++) {
        rowsHtml[i] = buildRowHtml(sh, filtered[i], bounds, anchors, covered);
      }
      tbody.innerHTML = rowsHtml.join('');
      if (force) inlineEditing = false;
      return;
    }

    // Virtualized 60fps window render for large spreadsheets
    const host = vScrollHost || (tbody.closest('table') ? tbody.closest('table').parentElement : null);
    const scrollTop = host ? host.scrollTop : 0;
    const viewH = (host && host.clientHeight > 0) ? host.clientHeight : 520;
    const rowH = Math.max(24, vRowHeight);

    const hasFrozenRow0 = Boolean(sh.freezeRow1) && total > 0 && filtered[0] === 0;
    const minStart = hasFrozenRow0 ? 1 : 0;

    const firstVis = Math.floor(scrollTop / rowH);
    const visCount = Math.ceil(viewH / rowH);

    let startIdx = Math.max(minStart, firstVis - VIRTUAL_OVERSCAN);
    let endIdx = Math.min(total - 1, firstVis + visCount + VIRTUAL_OVERSCAN);

    if (startIdx <= endIdx) {
      const expanded = expandWindowForVerticalMerges(sh, filtered, startIdx, endIdx, minStart);
      startIdx = expanded.startIdx;
      endIdx = expanded.endIdx;
    }

    if (!force && startIdx === vLastStart && endIdx === vLastEnd && total === vLastTotal) {
      return;
    }

    vLastStart = startIdx;
    vLastEnd = endIdx;
    vLastTotal = total;

    const parts = [];
    const spanCols = sh.cols + 1;

    // Keep row 0 as first <tr> so CSS .freeze-row1 sticky rule stays intact
    if (hasFrozenRow0) {
      parts.push(buildRowHtml(sh, 0, bounds, anchors, covered));
    }

    const topSpacerCount = Math.max(0, startIdx - minStart);
    if (topSpacerCount > 0) {
      const topH = Math.round(topSpacerCount * rowH);
      parts.push(`<tr class="xl-vspacer" aria-hidden="true"><td colspan="${spanCols}" style="height:${topH}px;padding:0;border:none;background:transparent;"></td></tr>`);
    }

    for (let i = startIdx; i <= endIdx; i++) {
      parts.push(buildRowHtml(sh, filtered[i], bounds, anchors, covered));
    }

    const bottomSpacerCount = Math.max(0, (total - 1) - endIdx);
    if (bottomSpacerCount > 0) {
      const botH = Math.round(bottomSpacerCount * rowH);
      parts.push(`<tr class="xl-vspacer" aria-hidden="true"><td colspan="${spanCols}" style="height:${botH}px;padding:0;border:none;background:transparent;"></td></tr>`);
    }

    tbody.innerHTML = parts.join('');
    if (force) inlineEditing = false;

    // Refine row height measurement from real rendered row once
    const sampleTr = tbody.querySelector('tr[data-row]');
    if (sampleTr) {
      const h = sampleTr.getBoundingClientRect().height;
      if (h >= 22 && h <= 80 && Math.abs(h - vRowHeight) > 1) {
        vRowHeight = h;
      }
    }
  }

  function renderGrid() {
    renderGridHeader();
    renderGridBody(true);
  }

  function attachVirtualScroll() {
    detachVirtualScroll();
    const table = $('xl-grid-table');
    if (!table || !table.parentElement) return;
    vScrollHost = table.parentElement;

    vScrollListener = () => {
      if (inlineEditing || vScrollRaf) return;
      vScrollRaf = global.requestAnimationFrame(() => {
        vScrollRaf = 0;
        renderGridBody(false);
      });
    };
    vScrollHost.addEventListener('scroll', vScrollListener, { passive: true });
  }

  function detachVirtualScroll() {
    if (vScrollRaf) {
      global.cancelAnimationFrame(vScrollRaf);
      vScrollRaf = 0;
    }
    if (vScrollHost && vScrollListener) {
      vScrollHost.removeEventListener('scroll', vScrollListener);
    }
    vScrollHost = null;
    vScrollListener = null;
  }

  function scrollToCell(r, c) {
    const sh = activeSheet();
    const host = vScrollHost || ($('xl-grid-table') ? $('xl-grid-table').parentElement : null);
    if (host && sh.rows > VIRTUAL_THRESHOLD) {
      const targetY = Math.max(0, (r * vRowHeight) - Math.round((host.clientHeight || 400) * 0.35));
      host.scrollTop = targetY;
      renderGridBody(true);
    }
    const activeTd = rootEl ? rootEl.querySelector(`td[data-r="${r}"][data-c="${c}"]`) : null;
    if (activeTd && typeof activeTd.scrollIntoView === 'function') {
      activeTd.scrollIntoView({ behavior: 'auto', block: 'nearest', inline: 'center' });
    }
  }

  function renderSheetTabs() {
    const list = $('xl-sheets-list');
    if (!list) return;
    list.innerHTML = workbook.sheets.map((sh, idx) => `
      <button class="xl-sheet-tab ${idx === workbook.activeSheetIndex ? 'active' : ''}" data-sheet-idx="${idx}" type="button">
        ${global.MicahApp.escapeHtml(sh.name)}
      </button>
    `).join('');
  }

  function syncToolbarAndFormulaBar() {
    const sh = activeSheet();
    const bounds = getSelectionBounds();

    const refInput = $('xl-cell-ref');
    if (refInput) {
      const isSingle = bounds.r1 === bounds.r2 && bounds.c1 === bounds.c2;
      refInput.value = isSingle
        ? cellAddress(selAnchor.r, selAnchor.c)
        : `${cellAddress(bounds.r1, bounds.c1)}:${cellAddress(bounds.r2, bounds.c2)}`;
    }

    const fInput = $('xl-formula-input');
    if (fInput) {
      const raw = (sh.data[selAnchor.r] && sh.data[selAnchor.r][selAnchor.c] !== undefined)
        ? sh.data[selAnchor.r][selAnchor.c] : '';
      fInput.value = raw === null || raw === undefined ? '' : String(raw);
    }

    const st = sh.styles[styleKey(selAnchor.r, selAnchor.c)] || {};
    if ($('xl-fmt-bold')) $('xl-fmt-bold').classList.toggle('active', Boolean(st.bold));
    if ($('xl-fmt-italic')) $('xl-fmt-italic').classList.toggle('active', Boolean(st.italic));
    if ($('xl-fmt-num')) $('xl-fmt-num').value = st.numFmt || 'general';
    rootEl.querySelectorAll('.xl-btn[data-xl-align]').forEach((b) => {
      b.classList.toggle('active', (st.align || '') === b.getAttribute('data-xl-align'));
    });

    if ($('xl-btn-freeze-row')) $('xl-btn-freeze-row').classList.toggle('active', Boolean(sh.freezeRow1));
    if ($('xl-btn-freeze-col')) $('xl-btn-freeze-col').classList.toggle('active', Boolean(sh.freezeColA));

    const filterInput = $('xl-filter-input');
    const filterX = $('xl-btn-filter-clear');
    if (filterInput && document.activeElement !== filterInput) {
      filterInput.value = sh.filterQuery || '';
    }
    if (filterX) {
      filterX.classList.toggle('hidden', !sh.filterQuery);
    }

    updateRangeStatsStrip();
  }

  function updateRangeStatsStrip() {
    const statsEl = $('xl-sel-stats');
    if (!statsEl) return;
    const sh = activeSheet();
    const b = getSelectionBounds();
    const selSize = (b.r2 - b.r1 + 1) * (b.c2 - b.c1 + 1);

    // Cap live stats scan on gigantic selections so clicking a 50,000-row header stays instant
    const MAX_SCAN = 4000;
    let scanned = 0;
    let count = 0;
    let numCount = 0;
    let sum = 0;

    outer: for (let r = b.r1; r <= b.r2; r++) {
      for (let c = b.c1; c <= b.c2; c++) {
        if (++scanned > MAX_SCAN) break outer;
        const ev = getEvaluatedValue(sh, r, c);
        if (ev.value !== '' && ev.value !== null && ev.value !== undefined) {
          count++;
        }
        if (typeof ev.value === 'number' && Number.isFinite(ev.value)) {
          numCount++;
          sum += ev.value;
        }
      }
    }

    if (selSize > MAX_SCAN) {
      statsEl.textContent = `${selSize.toLocaleString()} cells • ${sh.rows.toLocaleString()} × ${sh.cols}`;
    } else if (numCount >= 2) {
      const avg = sum / numCount;
      statsEl.textContent = `SUM: ${Number(sum.toPrecision(8))}  •  AVG: ${Number(avg.toPrecision(6))}  •  COUNT: ${count}`;
    } else if (count > 0) {
      statsEl.textContent = `COUNT: ${count}  •  ${sh.rows.toLocaleString()} × ${sh.cols}`;
    } else {
      statsEl.textContent = `${sh.rows.toLocaleString()} × ${sh.cols}`;
    }
  }

  function renderAll() {
    vLastStart = -1;
    vLastEnd = -1;
    vLastTotal = -1;
    renderGrid();
    renderSheetTabs();
    syncToolbarAndFormulaBar();
  }

  // =========================================================================
  // Selection, Inline Cell Editing & Formula Commit
  // =========================================================================

  function selectCell(r, c, extendRange = false) {
    const sh = activeSheet();
    const nr = Math.max(0, Math.min(sh.rows - 1, r));
    const nc = Math.max(0, Math.min(sh.cols - 1, c));

    if (extendRange) {
      selFocus = { r: nr, c: nc };
    } else {
      selAnchor = { r: nr, c: nc };
      selFocus = { r: nr, c: nc };
    }

    renderGrid();
    syncToolbarAndFormulaBar();
  }

  function commitFormulaInput(moveDown = false) {
    const fInput = $('xl-formula-input');
    if (!fInput) return;
    const sh = activeSheet();
    const newVal = fInput.value;
    const oldVal = (sh.data[selAnchor.r] && sh.data[selAnchor.r][selAnchor.c] !== undefined)
      ? String(sh.data[selAnchor.r][selAnchor.c]) : '';

    if (newVal !== oldVal) {
      pushUndoSnapshot();
      setCellRawValue(sh, selAnchor.r, selAnchor.c, newVal);
    }

    if (moveDown) {
      const nextR = selAnchor.r + 1;
      if (nextR >= sh.rows) {
        ensureSheetDimensions(sh, sh.rows + 15, sh.cols);
        rebuildHyperFormula();
      }
      selAnchor = { r: nextR, c: selAnchor.c };
      selFocus = { r: nextR, c: selAnchor.c };
    }

    renderGrid();
    syncToolbarAndFormulaBar();
    if (moveDown) scrollToCell(selAnchor.r, selAnchor.c);
  }

  function startInlineCellEdit(tdEl) {
    if (!tdEl || inlineEditing) return;
    const r = Number(tdEl.getAttribute('data-r'));
    const c = Number(tdEl.getAttribute('data-c'));
    const sh = activeSheet();
    const raw = (sh.data[r] && sh.data[r][c] !== undefined) ? String(sh.data[r][c]) : '';

    inlineEditing = true;
    tdEl.innerHTML = '';
    const inp = document.createElement('input');
    inp.type = 'text';
    inp.className = 'xl-inline-editor';
    inp.value = raw;
    inp.autocomplete = 'off';
    inp.spellcheck = false;
    tdEl.appendChild(inp);

    const fInput = $('xl-formula-input');
    inp.addEventListener('input', () => {
      if (fInput) fInput.value = inp.value;
    });

    let finalized = false;
    const finish = (save, moveDown) => {
      if (finalized) return;
      finalized = true;
      inlineEditing = false;
      if (save && inp.value !== raw) {
        pushUndoSnapshot();
        setCellRawValue(sh, r, c, inp.value);
      }
      if (moveDown) {
        const nextR = r + 1;
        if (nextR >= sh.rows) {
          ensureSheetDimensions(sh, sh.rows + 15, sh.cols);
          rebuildHyperFormula();
        }
        selAnchor = { r: nextR, c };
        selFocus = { r: nextR, c };
      }
      renderGrid();
      syncToolbarAndFormulaBar();
      if (moveDown) scrollToCell(selAnchor.r, selAnchor.c);
    };

    inp.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        finish(true, true);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        finish(false, false);
      } else if (e.key === 'Tab') {
        e.preventDefault();
        finish(true, false);
        selectCell(r, Math.min(sh.cols - 1, c + 1), false);
      }
    });

    inp.addEventListener('blur', () => finish(true, false));

    setTimeout(() => {
      inp.focus();
      inp.setSelectionRange(inp.value.length, inp.value.length);
    }, 10);
  }
  // =========================================================================
  // Cell Formatting Actions (Applied to Entire Selected Range)
  // =========================================================================

  function updateRangeStyles(mutator) {
    const sh = activeSheet();
    const b = getSelectionBounds();
    const count = (b.r2 - b.r1 + 1) * (b.c2 - b.c1 + 1);
    if (count > 25000) {
      global.MicahApp.toast('Select a smaller range (<= 25,000 cells) to format.', 'info', 2500);
      return;
    }

    pushUndoSnapshot();

    for (let r = b.r1; r <= b.r2; r++) {
      for (let c = b.c1; c <= b.c2; c++) {
        const key = styleKey(r, c);
        const cur = sh.styles[key] ? { ...sh.styles[key] } : {};
        mutator(cur, r, c);
        if (Object.keys(cur).length === 0) {
          delete sh.styles[key];
        } else {
          sh.styles[key] = cur;
        }
      }
    }

    renderGrid();
    syncToolbarAndFormulaBar();
  }

  // =========================================================================
  // Data & Grid Operations: Merge, Freeze, Sort, Filter, Insert/Delete Rows/Cols
  // =========================================================================

  function toggleMergeSelection() {
    const sh = activeSheet();
    const b = getSelectionBounds();

    const existingIdx = (sh.merges || []).findIndex(
      (m) => !(m.r2 < b.r1 || m.r1 > b.r2 || m.c2 < b.c1 || m.c1 > b.c2)
    );

    if (existingIdx >= 0) {
      pushUndoSnapshot();
      sh.merges = sh.merges.filter(
        (m) => (m.r2 < b.r1 || m.r1 > b.r2 || m.c2 < b.c1 || m.c1 > b.c2)
      );
      renderGrid();
      global.MicahApp.toast('Cells unmerged', 'info', 1500);
      return;
    }

    if (b.r1 === b.r2 && b.c1 === b.c2) {
      global.MicahApp.toast('Select 2+ cells first (long-press or type A1:C1 in box)', 'info', 2600);
      return;
    }

    pushUndoSnapshot();
    sh.merges = sh.merges || [];
    sh.merges.push({ r1: b.r1, c1: b.c1, r2: b.r2, c2: b.c2 });
    renderGrid();
    global.MicahApp.toast(`Merged ${cellAddress(b.r1, b.c1)}:${cellAddress(b.r2, b.c2)}`, 'success', 1600);
  }

  function sortActiveColumn(ascending) {
    const sh = activeSheet();
    const col = selAnchor.c;

    let lastDataRow = -1;
    for (let r = sh.rows - 1; r >= 0; r--) {
      if (sh.data[r].some((v) => v !== '' && v !== null && v !== undefined)) {
        lastDataRow = r;
        break;
      }
    }
    if (lastDataRow <= 1) {
      global.MicahApp.toast('Add at least 2 data rows to sort.', 'info');
      return;
    }

    pushUndoSnapshot();

    const startRow = 1;
    const rowBundle = [];
    for (let r = startRow; r <= lastDataRow; r++) {
      const ev = getEvaluatedValue(sh, r, col);
      const rowStyles = {};
      for (let c = 0; c < sh.cols; c++) {
        const k = styleKey(r, c);
        if (sh.styles[k]) rowStyles[c] = { ...sh.styles[k] };
      }
      rowBundle.push({
        data: sh.data[r].slice(),
        styles: rowStyles,
        sortVal: ev.value
      });
    }

    rowBundle.sort((a, b) => {
      const va = a.sortVal;
      const vb = b.sortVal;
      const emptyA = va === '' || va === null || va === undefined;
      const emptyB = vb === '' || vb === null || vb === undefined;
      if (emptyA && emptyB) return 0;
      if (emptyA) return 1;
      if (emptyB) return -1;

      const numA = typeof va === 'number' ? va : Number(va);
      const numB = typeof vb === 'number' ? vb : Number(vb);
      let cmp;
      if (Number.isFinite(numA) && Number.isFinite(numB) && va !== '' && vb !== '') {
        cmp = numA - numB;
      } else {
        cmp = String(va).localeCompare(String(vb), undefined, { numeric: true, sensitivity: 'base' });
      }
      return ascending ? cmp : -cmp;
    });

    for (let i = 0; i < rowBundle.length; i++) {
      const targetR = startRow + i;
      sh.data[targetR] = rowBundle[i].data;
      for (let c = 0; c < sh.cols; c++) {
        const k = styleKey(targetR, c);
        if (rowBundle[i].styles[c]) {
          sh.styles[k] = rowBundle[i].styles[c];
        } else {
          delete sh.styles[k];
        }
      }
    }

    rebuildHyperFormula();
    renderGrid();
    syncToolbarAndFormulaBar();
    global.MicahApp.toast(
      `Sorted Col ${colToLetter(col)} (${ascending ? 'A→Z' : 'Z→A'})`,
      'success',
      1800
    );
  }

  function shiftStylesAndMergesForRow(sh, atRow, delta) {
    const nextStyles = {};
    Object.keys(sh.styles).forEach((k) => {
      const [rStr, cStr] = k.split(',');
      const r = parseInt(rStr, 10);
      const c = parseInt(cStr, 10);
      if (delta < 0 && r === atRow) return;
      const nr = r >= atRow ? r + delta : r;
      if (nr >= 0) nextStyles[styleKey(nr, c)] = sh.styles[k];
    });
    sh.styles = nextStyles;

    sh.merges = (sh.merges || []).map((m) => ({
      r1: m.r1 >= atRow ? Math.max(0, m.r1 + delta) : m.r1,
      r2: m.r2 >= atRow ? Math.max(0, m.r2 + delta) : m.r2,
      c1: m.c1,
      c2: m.c2
    })).filter((m) => m.r2 >= m.r1 && (m.r2 > m.r1 || m.c2 > m.c1));
  }

  function shiftStylesAndMergesForCol(sh, atCol, delta) {
    const nextStyles = {};
    Object.keys(sh.styles).forEach((k) => {
      const [rStr, cStr] = k.split(',');
      const r = parseInt(rStr, 10);
      const c = parseInt(cStr, 10);
      if (delta < 0 && c === atCol) return;
      const nc = c >= atCol ? c + delta : c;
      if (nc >= 0) nextStyles[styleKey(r, nc)] = sh.styles[k];
    });
    sh.styles = nextStyles;

    sh.merges = (sh.merges || []).map((m) => ({
      r1: m.r1,
      r2: m.r2,
      c1: m.c1 >= atCol ? Math.max(0, m.c1 + delta) : m.c1,
      c2: m.c2 >= atCol ? Math.max(0, m.c2 + delta) : m.c2
    })).filter((m) => m.c2 >= m.c1 && (m.r2 > m.r1 || m.c2 > m.c1));
  }

  function insertRowAtActive() {
    const sh = activeSheet();
    const r = selAnchor.r;
    pushUndoSnapshot();
    sh.data.splice(r, 0, new Array(sh.cols).fill(''));
    sh.rows += 1;
    shiftStylesAndMergesForRow(sh, r, +1);
    rebuildHyperFormula();
    renderAll();
  }

  function deleteRowAtActive() {
    const sh = activeSheet();
    if (sh.rows <= 1) return;
    const r = selAnchor.r;
    pushUndoSnapshot();
    sh.data.splice(r, 1);
    sh.rows -= 1;
    shiftStylesAndMergesForRow(sh, r, -1);
    selAnchor.r = Math.min(selAnchor.r, sh.rows - 1);
    selFocus.r = Math.min(selFocus.r, sh.rows - 1);
    rebuildHyperFormula();
    renderAll();
  }

  function insertColAtActive() {
    const sh = activeSheet();
    const c = selAnchor.c;
    pushUndoSnapshot();
    for (let r = 0; r < sh.rows; r++) {
      sh.data[r].splice(c, 0, '');
    }
    sh.cols += 1;
    shiftStylesAndMergesForCol(sh, c, +1);
    rebuildHyperFormula();
    renderAll();
  }

  function deleteColAtActive() {
    const sh = activeSheet();
    if (sh.cols <= 1) return;
    const c = selAnchor.c;
    pushUndoSnapshot();
    for (let r = 0; r < sh.rows; r++) {
      sh.data[r].splice(c, 1);
    }
    sh.cols -= 1;
    shiftStylesAndMergesForCol(sh, c, -1);
    selAnchor.c = Math.min(selAnchor.c, sh.cols - 1);
    selFocus.c = Math.min(selFocus.c, sh.cols - 1);
    rebuildHyperFormula();
    renderAll();
  }

  // =========================================================================
  // Multi-Sheet Tab Management (Add / Switch / Rename / Delete)
  // =========================================================================

  function switchSheet(idx) {
    if (idx < 0 || idx >= workbook.sheets.length) return;
    workbook.activeSheetIndex = idx;
    selAnchor = { r: 0, c: 0 };
    selFocus = { r: 0, c: 0 };
    if (vScrollHost) vScrollHost.scrollTop = 0;
    renderAll();
  }

  function addNewSheet() {
    pushUndoSnapshot();
    let num = workbook.sheets.length + 1;
    let name = `Sheet${num}`;
    while (workbook.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase())) {
      num++;
      name = `Sheet${num}`;
    }
    workbook.sheets.push(createSheetModel(name, DEFAULT_ROWS, DEFAULT_COLS));
    workbook.activeSheetIndex = workbook.sheets.length - 1;
    selAnchor = { r: 0, c: 0 };
    selFocus = { r: 0, c: 0 };
    if (vScrollHost) vScrollHost.scrollTop = 0;
    rebuildHyperFormula();
    renderAll();
  }

  async function renameActiveSheet() {
    const sh = activeSheet();
    const next = await global.MicahApp.prompt({
      title: 'Rename Sheet',
      message: 'Enter new sheet name:',
      defaultValue: sh.name,
      placeholder: 'Sheet1'
    });
    if (!next) return;
    const clean = next.replace(/[\\/*?:[\]]/g, '').trim().slice(0, 31);
    if (!clean) return;
    if (workbook.sheets.some((s, i) => i !== workbook.activeSheetIndex && s.name.toLowerCase() === clean.toLowerCase())) {
      global.MicahApp.toast('A sheet with that name already exists.', 'error');
      return;
    }
    pushUndoSnapshot();
    sh.name = clean;
    rebuildHyperFormula();
    renderAll();
  }

  async function deleteActiveSheet() {
    if (workbook.sheets.length <= 1) {
      global.MicahApp.toast('Workbook must have at least one sheet.', 'info');
      return;
    }
    const sh = activeSheet();
    const ok = await global.MicahApp.confirm({
      title: 'Delete Sheet',
      message: `Delete "${sh.name}" and all its data?`
    });
    if (!ok) return;
    pushUndoSnapshot();
    workbook.sheets.splice(workbook.activeSheetIndex, 1);
    workbook.activeSheetIndex = Math.max(0, workbook.activeSheetIndex - 1);
    selAnchor = { r: 0, c: 0 };
    selFocus = { r: 0, c: 0 };
    if (vScrollHost) vScrollHost.scrollTop = 0;
    rebuildHyperFormula();
    renderAll();
  }

  // =========================================================================
  // Offline Formula Library Modal (400+ HyperFormula Functions)
  // =========================================================================

  function getAllFormulaNames() {
    if (allFormulaNames) return allFormulaNames;
    try {
      if (global.HyperFormula && typeof global.HyperFormula.getRegisteredFunctionNames === 'function') {
        allFormulaNames = global.HyperFormula.getRegisteredFunctionNames('enGB').slice().sort();
        return allFormulaNames;
      }
    } catch (_) {
      // Fallback below
    }
    allFormulaNames = FEATURED_FORMULAS.map((f) => f.name);
    return allFormulaNames;
  }

  function renderFormulaList(query) {
    const listEl = $('xl-fx-list');
    if (!listEl) return;

    const q = String(query || '').trim().toUpperCase();
    const featuredMap = new Map(FEATURED_FORMULAS.map((f) => [f.name, f]));
    let items = [];

    if (!q) {
      items = FEATURED_FORMULAS.slice();
    } else {
      const names = getAllFormulaNames().filter((n) => n.includes(q)).slice(0, 80);
      items = names.map((name) => featuredMap.get(name) || {
        name,
        syntax: `=${name}()`,
        desc: 'HyperFormula built-in Excel function'
      });
    }

    if (items.length === 0) {
      listEl.innerHTML = `<div class="empty-state">No formulas matching "${global.MicahApp.escapeHtml(q)}"</div>`;
      return;
    }

    listEl.innerHTML = items.map((item) => `
      <button class="xl-fx-item" data-fx-syntax="${global.MicahApp.escapeHtml(item.syntax)}" type="button">
        <strong>${global.MicahApp.escapeHtml(item.syntax)}</strong>
        <span>${global.MicahApp.escapeHtml(item.desc)}</span>
      </button>
    `).join('');
  }

  function openFxModal() {
    const m = $('xl-fx-modal');
    const search = $('xl-fx-search');
    if (!m) return;
    if (search) search.value = '';
    renderFormulaList('');
    m.classList.remove('hidden');
    if (search) setTimeout(() => search.focus(), 40);
  }

  function closeFxModal() {
    const m = $('xl-fx-modal');
    if (m) m.classList.add('hidden');
  }
  // =========================================================================
  // Full .XLSX Style Import / Export (xlsx-js-style) & Large File Reader
  // =========================================================================

  function toXlsxRgb(hex) {
    if (!hex || typeof hex !== 'string') return '';
    const s = hex.trim().replace(/^#/, '');
    if (/^[0-9a-fA-F]{6}$/.test(s)) return s.toUpperCase();
    if (/^[0-9a-fA-F]{3}$/.test(s)) {
      return s.split('').map((c) => c + c).join('').toUpperCase();
    }
    return '';
  }

  function fromXlsxColor(colorObj) {
    if (!colorObj || typeof colorObj !== 'object') return '';
    let rgb = colorObj.rgb;
    if (!rgb || typeof rgb !== 'string') return '';
    rgb = rgb.trim().replace(/^#/, '').toUpperCase();
    if (rgb === '00000000' || rgb === 'AUTO') return '';
    if (rgb.length === 8) rgb = rgb.slice(2);
    if (/^[0-9A-F]{6}$/.test(rgb)) return '#' + rgb;
    return '';
  }

  function numFmtToExcelCode(fmt) {
    switch (fmt) {
      case 'number': return '#,##0.00';
      case 'integer': return '#,##0';
      case 'currency': return '$#,##0.00';
      case 'etb': return '"ETB "#,##0.00';
      case 'percent': return '0.00%';
      default: return '';
    }
  }

  function excelCodeToNumFmt(code) {
    if (!code || typeof code !== 'string') return '';
    const c = code.trim();
    if (!c || c.toLowerCase() === 'general' || c === '@') return '';
    if (c.includes('%')) return 'percent';
    if (c.toUpperCase().includes('ETB')) return 'etb';
    if (c.includes('$')) return 'currency';
    if (c.includes('.0')) return 'number';
    if (c.includes('#,##0') || c === '0') return 'integer';
    return '';
  }

  function buildXlsxStyleObject(st, isNumeric) {
    if (!st || Object.keys(st).length === 0) return null;
    const s = {};

    const font = { name: 'Calibri', sz: 11 };
    let hasFont = false;
    if (st.bold) { font.bold = true; hasFont = true; }
    if (st.italic) { font.italic = true; hasFont = true; }
    const fgRgb = toXlsxRgb(st.color);
    if (fgRgb) { font.color = { rgb: fgRgb }; hasFont = true; }
    if (hasFont) s.font = font;

    const bgRgb = toXlsxRgb(st.bg);
    if (bgRgb) {
      s.fill = { patternType: 'solid', fgColor: { rgb: bgRgb } };
    }

    if (st.align || isNumeric) {
      s.alignment = {
        horizontal: st.align || (isNumeric ? 'right' : 'left'),
        vertical: 'center'
      };
    }

    if (st.border) {
      const thin = { style: 'thin', color: { rgb: '94A3B8' } };
      s.border = { top: thin, bottom: thin, left: thin, right: thin };
    }

    const fmtCode = numFmtToExcelCode(st.numFmt);
    if (fmtCode) {
      s.numFmt = fmtCode;
    }

    return Object.keys(s).length > 0 ? s : null;
  }

  function extractCellStyleFromXlsx(cell) {
    const st = {};
    const s = cell.s;

    if (s && typeof s === 'object') {
      if (s.font) {
        if (s.font.bold) st.bold = true;
        if (s.font.italic) st.italic = true;
        const txtClr = fromXlsxColor(s.font.color);
        if (txtClr) st.color = txtClr;
      }
      if (s.fill && s.fill.patternType && s.fill.patternType !== 'none') {
        const bgClr = fromXlsxColor(s.fill.fgColor) || fromXlsxColor(s.fill.bgColor);
        if (bgClr) st.bg = bgClr;
      }
      if (s.alignment && s.alignment.horizontal) {
        const h = String(s.alignment.horizontal).toLowerCase();
        if (h === 'left' || h === 'center' || h === 'right') {
          st.align = h;
        }
      }
      if (s.border && (s.border.top || s.border.bottom || s.border.left || s.border.right)) {
        st.border = true;
      }
      if (s.numFmt) {
        const mapped = excelCodeToNumFmt(s.numFmt);
        if (mapped) st.numFmt = mapped;
      }
    }

    if (!st.numFmt && cell.z) {
      const mapped = excelCodeToNumFmt(cell.z);
      if (mapped) st.numFmt = mapped;
    }

    return Object.keys(st).length > 0 ? st : null;
  }

  function sheetModelToSheetJS(sh) {
    const XLSX = global.XLSX;
    const ws = {};

    let maxR = 0;
    let maxC = 0;
    const colMaxLens = new Array(sh.cols).fill(10);

    for (let r = 0; r < sh.rows; r++) {
      const row = sh.data[r];
      for (let c = 0; c < sh.cols; c++) {
        const raw = row ? row[c] : '';
        const st = sh.styles[styleKey(r, c)];
        const hasVal = raw !== '' && raw !== null && raw !== undefined;
        const hasStyle = Boolean(st && Object.keys(st).length > 0);
        if (!hasVal && !hasStyle) continue;

        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;

        const addr = XLSX.utils.encode_cell({ r, c });
        let cellObj;
        let isNumeric = false;

        if (!hasVal) {
          cellObj = { t: 's', v: '' };
        } else if (typeof raw === 'string' && raw.trim().startsWith('=')) {
          const ev = getEvaluatedValue(sh, r, c);
          cellObj = { f: raw.trim().slice(1) };
          if (ev.isError) {
            cellObj.t = 'e';
            cellObj.w = ev.value;
          } else if (typeof ev.value === 'number' && Number.isFinite(ev.value)) {
            cellObj.t = 'n';
            cellObj.v = ev.value;
            isNumeric = true;
          } else if (typeof ev.value === 'boolean') {
            cellObj.t = 'b';
            cellObj.v = ev.value;
          } else {
            cellObj.t = 's';
            cellObj.v = String(ev.value || '');
          }
        } else if (typeof raw === 'number' && Number.isFinite(raw)) {
          cellObj = { t: 'n', v: raw };
          isNumeric = true;
        } else if (typeof raw === 'boolean') {
          cellObj = { t: 'b', v: raw };
        } else {
          cellObj = { t: 's', v: String(raw) };
        }

        if (hasStyle) {
          const fmtCode = numFmtToExcelCode(st.numFmt);
          if (fmtCode) cellObj.z = fmtCode;
          const sObj = buildXlsxStyleObject(st, isNumeric);
          if (sObj) cellObj.s = sObj;
        }

        if (r < 250 && cellObj.v !== undefined) {
          const len = String(cellObj.v).length + 3;
          if (len > colMaxLens[c]) colMaxLens[c] = Math.min(42, len);
        }

        ws[addr] = cellObj;
      }
    }

    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });

    const colsMeta = [];
    for (let c = 0; c <= maxC; c++) {
      const savedW = sh.colWidths && sh.colWidths[c];
      colsMeta.push({ wch: savedW || colMaxLens[c] || 12 });
    }
    if (colsMeta.length > 0) {
      ws['!cols'] = colsMeta;
    }

    if (sh.merges && sh.merges.length > 0) {
      ws['!merges'] = sh.merges.map((m) => ({
        s: { r: m.r1, c: m.c1 },
        e: { r: m.r2, c: m.c2 }
      }));
    }

    return ws;
  }

  function buildXlsxBytes() {
    const XLSX = global.XLSX;
    if (!XLSX) throw new Error('SheetJS engine is not loaded');

    const wb = XLSX.utils.book_new();
    for (const sh of workbook.sheets) {
      const ws = sheetModelToSheetJS(sh);
      XLSX.utils.book_append_sheet(wb, ws, sh.name.slice(0, 31));
    }

    const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array', cellStyles: true });
    return new Uint8Array(out);
  }

  async function openExternalSpreadsheet(fileMeta) {
    if (!fileMeta || !fileMeta.uri) return;
    if (!global.XLSX) {
      global.MicahApp.toast('SheetJS engine failed to load', 'error');
      return;
    }

    global.MicahApp.showLoading('Opening spreadsheet...', fileMeta.name || '', 12);
    try {
      const { meta, bytes } = await global.MicahBridge.file.readFileBytes(fileMeta.uri, (pct) => {
        global.MicahApp.updateLoading(`Reading ${fileMeta.name || 'file'}...`, Math.round(pct * 0.55));
      });

      global.MicahApp.updateLoading('Parsing sheets, styles & formulas...', 62);
      await yieldFrame();

      const wb = global.XLSX.read(bytes, {
        type: 'array',
        cellFormula: true,
        cellNF: true,
        cellStyles: true
      });
      const loadedSheets = [];
      const totalSheets = wb.SheetNames.length || 1;

      for (let sIdx = 0; sIdx < wb.SheetNames.length; sIdx++) {
        const sheetName = wb.SheetNames[sIdx];
        const ws = wb.Sheets[sheetName];
        const ref = ws['!ref'];
        let rows = DEFAULT_ROWS;
        let cols = DEFAULT_COLS;

        if (ref) {
          const decoded = global.XLSX.utils.decode_range(ref);
          rows = Math.max(DEFAULT_ROWS, decoded.e.r + 12);
          cols = Math.max(DEFAULT_COLS, decoded.e.c + 5);
        }

        const model = createSheetModel(sheetName, rows, cols);

        if (Array.isArray(ws['!cols'])) {
          ws['!cols'].forEach((colInfo, cIdx) => {
            if (colInfo && colInfo.wch) {
              model.colWidths[cIdx] = colInfo.wch;
            }
          });
        }

        if (ref) {
          const decoded = global.XLSX.utils.decode_range(ref);
          const totalRows = Math.max(1, decoded.e.r - decoded.s.r + 1);
          for (let r = decoded.s.r; r <= decoded.e.r; r++) {
            for (let c = decoded.s.c; c <= decoded.e.c; c++) {
              const addr = global.XLSX.utils.encode_cell({ r, c });
              const cell = ws[addr];
              if (!cell) continue;
              if (cell.f) {
                model.data[r][c] = '=' + cell.f;
              } else if (cell.v !== undefined && cell.v !== null) {
                model.data[r][c] = cell.v;
              }
              const parsedStyle = extractCellStyleFromXlsx(cell);
              if (parsedStyle) {
                model.styles[styleKey(r, c)] = parsedStyle;
              }
            }
            if ((r - decoded.s.r) > 0 && ((r - decoded.s.r) % 1500 === 0)) {
              const pct = 62 + Math.round((((sIdx + ((r - decoded.s.r) / totalRows)) / totalSheets) * 30));
              global.MicahApp.updateLoading(`Loading ${sheetName} (${r.toLocaleString()} rows)...`, pct);
              await yieldFrame();
            }
          }
        }

        if (Array.isArray(ws['!merges'])) {
          model.merges = ws['!merges'].map((m) => ({
            r1: m.s.r,
            c1: m.s.c,
            r2: m.e.r,
            c2: m.e.c
          }));
        }

        loadedSheets.push(model);
      }

      if (loadedSheets.length === 0) {
        loadedSheets.push(createSheetModel('Sheet1', DEFAULT_ROWS, DEFAULT_COLS));
      }

      workbook = { sheets: loadedSheets, activeSheetIndex: 0 };
      currentFileUri = meta.uri || fileMeta.uri;
      currentFileExt = String(meta.extension || fileMeta.extension || 'xlsx').toLowerCase();
      currentCanWrite = Boolean(meta.canWrite);

      const titleEl = $('xl-doc-title');
      if (titleEl) titleEl.value = meta.name || fileMeta.name || 'Workbook.xlsx';

      selAnchor = { r: 0, c: 0 };
      selFocus = { r: 0, c: 0 };
      undoStack = [];
      redoStack = [];
      isDirty = false;
      if (vScrollHost) vScrollHost.scrollTop = 0;

      global.MicahApp.updateLoading('Initializing formula engine...', 94);
      await yieldFrame();
      rebuildHyperFormula();
      renderAll();

      setAutosaveBadge('Opened', 'var(--neon-lime)');
      global.MicahApp.hideLoading();
      const firstRows = loadedSheets[0].rows.toLocaleString();
      global.MicahApp.toast(
        `Opened ${meta.name || fileMeta.name} (${loadedSheets.length} sheet(s), ${firstRows} rows)`,
        'success'
      );
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Spreadsheet open failed:', err);
      global.MicahApp.toast(err.message || 'Unable to open spreadsheet', 'error', 4000);
    }
  }

  async function pickAndOpenSpreadsheet() {
    closeFileModal();
    try {
      const picked = await global.MicahBridge.file.openFilePicker([
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'application/vnd.ms-excel',
        'text/csv',
        'text/comma-separated-values'
      ]);
      if (!picked || picked.cancelled) return;
      await openExternalSpreadsheet(picked);
    } catch (err) {
      global.MicahApp.toast(err.message || 'File picker failed', 'error');
    }
  }

  async function saveWorkbook(forceSaveAs = false) {
    closeFileModal();
    const titleEl = $('xl-doc-title');
    const desiredName = sanitizeXlsxName(titleEl ? titleEl.value : 'Untitled.xlsx');
    const mimeXlsx = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

    try {
      let targetUri = (!forceSaveAs && currentFileUri && currentCanWrite && currentFileExt === 'xlsx')
        ? currentFileUri : '';
      let finalName = desiredName;

      if (!targetUri) {
        const created = await global.MicahBridge.file.createDocumentPicker(desiredName, mimeXlsx);
        if (!created || created.cancelled) return;
        targetUri = created.uri;
        finalName = created.name || desiredName;
      }

      global.MicahApp.showLoading('Saving .XLSX with styles...', finalName, 30);
      await yieldFrame();
      const xlsxBytes = buildXlsxBytes();
      const saved = await global.MicahBridge.file.writeFileBytes(xlsxBytes, {
        targetUri,
        fileName: finalName,
        mimeType: mimeXlsx,
        addToRecent: true,
        onProgress: (p) => global.MicahApp.updateLoading('Writing file...', p)
      });

      currentFileUri = saved.uri;
      currentFileExt = 'xlsx';
      currentCanWrite = true;
      if (titleEl && saved.name) titleEl.value = saved.name;
      isDirty = false;
      setAutosaveBadge('Saved', 'var(--neon-lime)');
      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Saved ${saved.name || finalName}`, 'success');
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('XLSX save failed:', err);
      global.MicahApp.toast(err.message || 'Save failed', 'error', 4000);
    }
  }

  async function exportActiveSheetCsv() {
    closeFileModal();
    const sh = activeSheet();
    const base = String($('xl-doc-title') ? $('xl-doc-title').value : sh.name).replace(/\.[^.]+$/, '');
    const fileName = `${base}_${sh.name}.csv`.replace(/[\\/:*?"<>|]/g, '_');

    try {
      const created = await global.MicahBridge.file.createDocumentPicker(fileName, 'text/csv');
      if (!created || created.cancelled) return;

      global.MicahApp.showLoading('Exporting .CSV...');
      const ws = sheetModelToSheetJS(sh);
      const csvText = global.XLSX.utils.sheet_to_csv(ws);
      await global.MicahBridge.file.writeFileBytes(csvText, {
        targetUri: created.uri,
        fileName: created.name || fileName,
        mimeType: 'text/csv',
        addToRecent: true
      });
      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Exported ${created.name || fileName}`, 'success');
    } catch (err) {
      global.MicahApp.hideLoading();
      global.MicahApp.toast(err.message || 'CSV export failed', 'error');
    }
  }

  async function shareAsXlsx() {
    closeFileModal();
    const fileName = sanitizeXlsxName($('xl-doc-title') ? $('xl-doc-title').value : 'Untitled.xlsx');
    const mimeXlsx = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    try {
      global.MicahApp.showLoading('Building .XLSX for Share...', fileName);
      await yieldFrame();
      const bytes = buildXlsxBytes();
      await global.MicahBridge.file.shareBytes(bytes, { fileName, mimeType: mimeXlsx });
      global.MicahApp.hideLoading();
    } catch (err) {
      global.MicahApp.hideLoading();
      global.MicahApp.toast(err.message || 'Share failed', 'error');
    }
  }

  async function printSpreadsheetPdf() {
    closeFileModal();
    const jobName = sanitizeXlsxName($('xl-doc-title') ? $('xl-doc-title').value : 'Workbook').replace(/\.xlsx$/i, '');
    try {
      await global.MicahBridge.pdf.printCurrentWebView(jobName);
    } catch (err) {
      global.MicahApp.toast(err.message || 'Print unavailable', 'error');
    }
  }

  async function createNewBlankWorkbook() {
    closeFileModal();
    if (isDirty) {
      const ok = await global.MicahApp.confirm({
        title: 'New Workbook',
        message: 'Start a fresh blank workbook? Unsaved edits remain in your local draft until overwritten.'
      });
      if (!ok) return;
    }
    currentFileUri = '';
    currentFileExt = 'xlsx';
    currentCanWrite = false;
    if (vScrollHost) vScrollHost.scrollTop = 0;
    applyTemplate('blank');
    renderAll();
    setAutosaveBadge('New', 'var(--electric-cyan)');
  }

  function openFileModal() {
    const m = $('xl-file-modal');
    if (m) m.classList.remove('hidden');
  }

  function closeFileModal() {
    const m = $('xl-file-modal');
    if (m) m.classList.add('hidden');
  }

  async function restoreExcelDraft(id) {
    try {
      const res = await global.MicahBridge.file.loadDraft('excel', id);
      if (!res || !res.exists || !res.content) return false;
      const parsed = JSON.parse(res.content);
      if (parsed.title && $('xl-doc-title')) $('xl-doc-title').value = parsed.title;
      currentFileUri = parsed.currentFileUri || '';
      currentFileExt = parsed.currentFileExt || 'xlsx';
      if (parsed.workbook && Array.isArray(parsed.workbook.sheets) && parsed.workbook.sheets.length > 0) {
        workbook = parsed.workbook;
      }
      selAnchor = { r: 0, c: 0 };
      selFocus = { r: 0, c: 0 };
      undoStack = [];
      redoStack = [];
      isDirty = false;
      rebuildHyperFormula();
      renderAll();
      setAutosaveBadge('Restored', 'var(--neon-lime)');
      return true;
    } catch (err) {
      console.warn('Could not restore Excel draft:', err);
      return false;
    }
  }

  // =========================================================================
  // UI Event Wiring & Studio Lifecycle
  // =========================================================================

  function wireUIEvents() {
    $('xl-btn-back').addEventListener('click', () => global.MicahApp.closeActiveModule(false));
    $('xl-doc-title').addEventListener('change', scheduleAutosave);
    $('xl-btn-undo').addEventListener('click', performUndo);
    $('xl-btn-redo').addEventListener('click', performRedo);
    $('xl-btn-file-menu').addEventListener('click', openFileModal);

    // Ribbon Tabs
    rootEl.querySelector('.xl-ribbon-tabs').addEventListener('click', (e) => {
      const tab = e.target.closest('.xl-tab[data-xl-tab]');
      if (!tab) return;
      const target = tab.getAttribute('data-xl-tab');
      rootEl.querySelectorAll('.xl-tab').forEach((t) => t.classList.toggle('active', t === tab));
      $('xl-panel-home').classList.toggle('hidden', target !== 'home');
      $('xl-panel-data').classList.toggle('hidden', target !== 'data');
    });

    // Format Tab
    $('xl-fmt-bold').addEventListener('click', () => {
      const sh = activeSheet();
      const cur = sh.styles[styleKey(selAnchor.r, selAnchor.c)] || {};
      const next = !cur.bold;
      updateRangeStyles((st) => { st.bold = next; if (!next) delete st.bold; });
    });

    $('xl-fmt-italic').addEventListener('click', () => {
      const sh = activeSheet();
      const cur = sh.styles[styleKey(selAnchor.r, selAnchor.c)] || {};
      const next = !cur.italic;
      updateRangeStyles((st) => { st.italic = next; if (!next) delete st.italic; });
    });

    $('xl-fmt-color').addEventListener('change', (e) => {
      const color = e.target.value;
      updateRangeStyles((st) => { st.color = color; });
    });

    $('xl-fmt-bg').addEventListener('change', (e) => {
      const bg = e.target.value;
      updateRangeStyles((st) => { st.bg = bg; });
    });

    $('xl-btn-clear-bg').addEventListener('click', () => {
      updateRangeStyles((st) => { delete st.bg; });
    });

    rootEl.querySelectorAll('.xl-btn[data-xl-align]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const align = btn.getAttribute('data-xl-align');
        updateRangeStyles((st) => { st.align = align; });
      });
    });

    $('xl-fmt-num').addEventListener('change', (e) => {
      const numFmt = e.target.value;
      updateRangeStyles((st) => {
        if (numFmt === 'general') delete st.numFmt;
        else st.numFmt = numFmt;
      });
    });

    $('xl-btn-clear-fmt').addEventListener('click', () => {
      updateRangeStyles((st) => {
        Object.keys(st).forEach((k) => delete st[k]);
      });
    });

    // Data & Grid Tab
    $('xl-btn-merge').addEventListener('click', toggleMergeSelection);
    $('xl-btn-freeze-row').addEventListener('click', () => {
      const sh = activeSheet();
      pushUndoSnapshot();
      sh.freezeRow1 = !sh.freezeRow1;
      renderGrid();
      syncToolbarAndFormulaBar();
    });
    $('xl-btn-freeze-col').addEventListener('click', () => {
      const sh = activeSheet();
      pushUndoSnapshot();
      sh.freezeColA = !sh.freezeColA;
      renderGrid();
      syncToolbarAndFormulaBar();
    });
    $('xl-btn-sort-asc').addEventListener('click', () => sortActiveColumn(true));
    $('xl-btn-sort-desc').addEventListener('click', () => sortActiveColumn(false));

    $('xl-filter-input').addEventListener('input', (e) => {
      const sh = activeSheet();
      const q = e.target.value || '';
      sh.filterQuery = q;
      sh.filterCol = q ? selAnchor.c : -1;
      if (vScrollHost) vScrollHost.scrollTop = 0;
      renderGrid();
      syncToolbarAndFormulaBar();
    });
    $('xl-btn-filter-clear').addEventListener('click', () => {
      const sh = activeSheet();
      sh.filterQuery = '';
      sh.filterCol = -1;
      $('xl-filter-input').value = '';
      if (vScrollHost) vScrollHost.scrollTop = 0;
      renderGrid();
      syncToolbarAndFormulaBar();
    });

    $('xl-btn-ins-row').addEventListener('click', insertRowAtActive);
    $('xl-btn-del-row').addEventListener('click', deleteRowAtActive);
    $('xl-btn-ins-col').addEventListener('click', insertColAtActive);
    $('xl-btn-del-col').addEventListener('click', deleteColAtActive);
    $('xl-btn-more-rows').addEventListener('click', () => {
      const sh = activeSheet();
      ensureSheetDimensions(sh, sh.rows + 25, sh.cols);
      rebuildHyperFormula();
      renderAll();
      global.MicahApp.toast(`Expanded to ${sh.rows} rows`, 'success', 1400);
    });
    $('xl-btn-more-cols').addEventListener('click', () => {
      const sh = activeSheet();
      ensureSheetDimensions(sh, sh.rows, sh.cols + 5);
      rebuildHyperFormula();
      renderAll();
      global.MicahApp.toast(`Expanded to ${sh.cols} columns`, 'success', 1400);
    });

    // Formula Bar & Address/Range Jump
    $('xl-cell-ref').addEventListener('keydown', (e) => {
      if (e.key !== 'Enter') return;
      e.preventDefault();
      const range = parseRangeRef(e.target.value);
      if (!range) {
        global.MicahApp.toast('Invalid cell or range (use e.g. A1 or A1:C5)', 'error');
        syncToolbarAndFormulaBar();
        return;
      }
      const sh = activeSheet();
      if (range.r2 >= sh.rows || range.c2 >= sh.cols) {
        ensureSheetDimensions(sh, Math.max(sh.rows, range.r2 + 5), Math.max(sh.cols, range.c2 + 2));
        rebuildHyperFormula();
      }
      selAnchor = { r: range.r1, c: range.c1 };
      selFocus = { r: range.r2, c: range.c2 };
      renderGrid();
      syncToolbarAndFormulaBar();
      scrollToCell(range.r1, range.c1);
    });

    $('xl-formula-input').addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        commitFormulaInput(true);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        syncToolbarAndFormulaBar();
      }
    });
    $('xl-btn-commit').addEventListener('click', () => commitFormulaInput(false));
    $('xl-btn-cancel-edit').addEventListener('click', () => syncToolbarAndFormulaBar());

    // Formula Library Modal
    $('xl-btn-fx').addEventListener('click', openFxModal);
    $('xl-fx-close').addEventListener('click', closeFxModal);
    $('xl-fx-modal').addEventListener('click', (e) => {
      if (e.target === $('xl-fx-modal')) closeFxModal();
    });
    $('xl-fx-search').addEventListener('input', (e) => renderFormulaList(e.target.value));
    $('xl-fx-list').addEventListener('click', (e) => {
      const btn = e.target.closest('.xl-fx-item[data-fx-syntax]');
      if (!btn) return;
      const syntax = btn.getAttribute('data-fx-syntax');
      closeFxModal();
      const fInput = $('xl-formula-input');
      if (fInput) {
        fInput.value = syntax;
        fInput.focus();
      }
    });

    // Grid Table Interaction: Tap, Double-Tap Inline Edit, Long-Press Range Select, Header Click
    const table = $('xl-grid-table');

    table.addEventListener('pointerdown', (e) => {
      const td = e.target.closest('td.xl-cell');
      if (!td || inlineEditing) return;
      longPressFired = false;
      const r = Number(td.getAttribute('data-r'));
      const c = Number(td.getAttribute('data-c'));
      if (longPressTimer) clearTimeout(longPressTimer);
      longPressTimer = setTimeout(() => {
        longPressFired = true;
        selectCell(r, c, true);
        global.MicahApp.toast(
          `Range ${cellAddress(Math.min(selAnchor.r, r), Math.min(selAnchor.c, c))}:${cellAddress(Math.max(selAnchor.r, r), Math.max(selAnchor.c, c))}`,
          'info',
          1300
        );
      }, 420);
    });

    const clearLongPress = () => {
      if (longPressTimer) {
        clearTimeout(longPressTimer);
        longPressTimer = null;
      }
    };
    table.addEventListener('pointerup', clearLongPress);
    table.addEventListener('pointercancel', clearLongPress);
    table.addEventListener('pointermove', clearLongPress);

    table.addEventListener('click', (e) => {
      if (longPressFired) {
        longPressFired = false;
        return;
      }
      if (inlineEditing) return;

      const corner = e.target.closest('th[data-corner]');
      if (corner) {
        const sh = activeSheet();
        selAnchor = { r: 0, c: 0 };
        selFocus = { r: sh.rows - 1, c: sh.cols - 1 };
        renderGrid();
        syncToolbarAndFormulaBar();
        return;
      }
      const rowHdr = e.target.closest('th[data-row-hdr]');
      if (rowHdr) {
        const sh = activeSheet();
        const r = Number(rowHdr.getAttribute('data-row-hdr'));
        selAnchor = { r, c: 0 };
        selFocus = { r, c: sh.cols - 1 };
        renderGrid();
        syncToolbarAndFormulaBar();
        return;
      }

      const td = e.target.closest('td.xl-cell');
      if (!td) return;
      const r = Number(td.getAttribute('data-r'));
      const c = Number(td.getAttribute('data-c'));
      const now = Date.now();

      if (e.shiftKey) {
        selectCell(r, c, true);
        return;
      }

      if (lastTapCell.r === r && lastTapCell.c === c && (now - lastTapCell.time) < 420) {
        lastTapCell = { r: -1, c: -1, time: 0 };
        startInlineCellEdit(td);
        return;
      }

      lastTapCell = { r, c, time: now };
      selectCell(r, c, false);
    });

    // Multi-Sheet Tabs Bar
    $('xl-btn-add-sheet').addEventListener('click', addNewSheet);
    $('xl-btn-rename-sheet').addEventListener('click', renameActiveSheet);
    $('xl-btn-del-sheet').addEventListener('click', deleteActiveSheet);
    $('xl-sheets-list').addEventListener('click', (e) => {
      const btn = e.target.closest('.xl-sheet-tab[data-sheet-idx]');
      if (!btn) return;
      switchSheet(Number(btn.getAttribute('data-sheet-idx')));
    });

    // File Actions Modal
    $('xl-file-close').addEventListener('click', closeFileModal);
    $('xl-file-modal').addEventListener('click', (e) => {
      if (e.target === $('xl-file-modal')) closeFileModal();
    });
    $('xl-act-new').addEventListener('click', createNewBlankWorkbook);
    $('xl-act-open').addEventListener('click', pickAndOpenSpreadsheet);
    $('xl-act-save').addEventListener('click', () => saveWorkbook(false));
    $('xl-act-saveas').addEventListener('click', () => saveWorkbook(true));
    $('xl-act-export-csv').addEventListener('click', exportActiveSheetCsv);
    $('xl-act-print').addEventListener('click', printSpreadsheetPdf);
    $('xl-act-share').addEventListener('click', shareAsXlsx);
  }

  global.MicahApp.registerModule('excel', {
    async mount(containerEl, options = {}) {
      rootEl = containerEl;
      currentFileUri = '';
      currentFileExt = 'xlsx';
      currentCanWrite = false;
      draftId = options.resumeDraftId || 'excel_active';
      isDirty = false;
      inlineEditing = false;
      undoStack = [];
      redoStack = [];

      if (global.MicahI18n) {
        global.MicahI18n.applyToDOM(rootEl);
      }

      wireUIEvents();
      attachVirtualScroll();

      if (options.openFile) {
        applyTemplate('blank');
        renderAll();
        await openExternalSpreadsheet(options.openFile);
      } else if (options.resumeDraftId) {
        const ok = await restoreExcelDraft(options.resumeDraftId);
        if (!ok) {
          applyTemplate('blank');
          renderAll();
        }
      } else if (options.templateId) {
        applyTemplate(options.templateId);
        renderAll();
      } else {
        applyTemplate('blank');
        renderAll();
      }
    },
    async unmount() {
      detachVirtualScroll();
      if (autosaveTimer) {
        clearTimeout(autosaveTimer);
        autosaveTimer = null;
      }
      if (longPressTimer) {
        clearTimeout(longPressTimer);
        longPressTimer = null;
      }
      if (isDirty) {
        await persistDraftNow();
      }
      destroyHyperFormula();
      rootEl = null;
    },

    onAppPause() {
      if (isDirty) persistDraftNow();
    },

    hasUnsavedChanges() {
      return isDirty;
    },

    onBack() {
      const fxModal = $('xl-fx-modal');
      if (fxModal && !fxModal.classList.contains('hidden')) {
        closeFxModal();
        return true;
      }
      const fileModal = $('xl-file-modal');
      if (fileModal && !fileModal.classList.contains('hidden')) {
        closeFileModal();
        return true;
      }
      return false;
    }
  });
})(window);

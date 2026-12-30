/**
 * MICAH Office Next — Slides / PPTX Studio Module
 * Powered by Fabric.js (interactive 16:9 slide canvas), PptxGenJS (real .pptx export),
 * JSZip (.pptx XML/media import), bundled offline Office fonts (Times New Roman, Calibri,
 * Arial, Cambria, Georgia, Courier New + Noto Sans Ethiopic), Fullscreen Presenter Mode,
 * and high-res 16:9 PDF export.
 */
(function (global) {
  'use strict';

  // Register Slides Studio bilingual strings
  if (global.MicahI18n && typeof global.MicahI18n.extendDictionary === 'function') {
    global.MicahI18n.extendDictionary(
      {
        'sl.present': '▶ Present',
        'sl.fileMenu': 'File',
        'sl.tabInsert': 'Insert',
        'sl.tabStyle': 'Style & Layer',
        'sl.tabSlide': 'Slide & Theme',
        'sl.addText': '+ Text',
        'sl.addTitle': '+ Title',
        'sl.addImage': '+ Image',
        'sl.templates': 'Templates',
        'sl.newSlide': '+ Slide',
        'sl.dupSlide': 'Duplicate',
        'sl.delSlide': 'Del Slide',
        'sl.chooseTemplate': 'Presentation Templates',
        'sl.fileActionsTitle': 'Presentation Actions',
        'sl.actNew': 'New Blank',
        'sl.actOpen': 'Open .PPTX',
        'sl.actSaveAs': 'Save As .PPTX',
        'sl.actExportPdf': 'Export PDF',
        'sl.actSharePdf': 'Share PDF',
        'sl.actSharePptx': 'Share as .PPTX'
      },
      {
        'sl.present': '▶ አቅርብ',
        'sl.fileMenu': 'ፋይል',
        'sl.tabInsert': 'አስገባ',
        'sl.tabStyle': 'ቅርጽ እና ንብርብር',
        'sl.tabSlide': 'ስላይድ እና ቀለም',
        'sl.addText': '+ ጽሑፍ',
        'sl.addTitle': '+ ርዕስ',
        'sl.addImage': '+ ምስል',
        'sl.templates': 'ቅጾች (Templates)',
        'sl.newSlide': '+ ስላይድ',
        'sl.dupSlide': 'አባዛ',
        'sl.delSlide': 'ስላይድ ሰርዝ',
        'sl.chooseTemplate': 'የማቅረቢያ ቅጾች (Templates)',
        'sl.fileActionsTitle': 'የSlides ተግባራት',
        'sl.actNew': 'አዲስ ባዶ ስላይድ',
        'sl.actOpen': '.PPTX ክፈት',
        'sl.actSaveAs': 'እንደ .PPTX አስቀምጥ',
        'sl.actExportPdf': 'ወደ PDF ላክ',
        'sl.actSharePdf': 'PDF አጋራ',
        'sl.actSharePptx': 'እንደ .PPTX አጋራ'
      }
    );
  }

  const LOGICAL_W = 960;
  const LOGICAL_H = 540;
  const PX_PER_INCH = 96;
  const MAX_UNDO_STACK = 40;

  const SLIDE_FONT_OPTIONS = [
    { value: 'NotoSansEthiopic', label: 'Noto Ethiopic (አማርኛ)', pptxName: 'Noto Sans Ethiopic' },
    { value: 'Times New Roman', label: 'Times New Roman', pptxName: 'Times New Roman' },
    { value: 'Calibri', label: 'Calibri', pptxName: 'Calibri' },
    { value: 'Arial', label: 'Arial', pptxName: 'Arial' },
    { value: 'Cambria', label: 'Cambria', pptxName: 'Cambria' },
    { value: 'Georgia', label: 'Georgia', pptxName: 'Georgia' },
    { value: 'Courier New', label: 'Courier New', pptxName: 'Courier New' }
  ];

  let rootEl = null;
  let canvas = null;
  let currentScale = 1;

  // Deck state: slides = [{ id, bg, json, thumb }]
  let slides = [];
  let activeSlideIndex = 0;
  let isLoadingSlide = false;
  let isDirty = false;
  let currentFileUri = '';
  let currentCanWrite = false;
  let draftId = 'slides_active';
  let autosaveTimer = null;
  let thumbTimer = null;

  // Undo / Redo Stack
  let undoStack = [];
  let redoStack = [];

  // Presenter State
  let presenterOpen = false;
  let presenterIndex = 0;
  let presenterImages = [];
  let presTouchStartX = 0;

  let resizeHandler = null;

  const $ = (id) => (rootEl ? rootEl.querySelector(`#${id}`) : null);

  function resolveAssetUrl(relPath) {
    try {
      return new URL(relPath, global.location.href).href;
    } catch (_) {
      return relPath;
    }
  }

  // =========================================================================
  // Bundled Offline Office Fonts (@font-face with Ethiopic Unicode Fallback)
  // =========================================================================

  function injectSlideOfficeFontsOnce() {
    if (document.getElementById('micah-slides-office-fonts-css')) return;
    const f = (file) => resolveAssetUrl(`fonts/${file}`);
    const ethRange = 'U+1200-137F, U+1380-139F, U+2D80-2DDF, U+AB00-AB2F';
    const fontPairs = [
      { name: 'Times New Roman', reg: 'Tinos-Regular.woff2', bold: 'Tinos-Bold.woff2' },
      { name: 'Calibri', reg: 'Carlito-Regular.woff2', bold: 'Carlito-Bold.woff2' },
      { name: 'Arial', reg: 'Arimo-Regular.woff2', bold: 'Arimo-Bold.woff2' },
      { name: 'Cambria', reg: 'Caladea-Regular.woff2', bold: 'Caladea-Bold.woff2' },
      { name: 'Georgia', reg: 'Gelasio-Regular.woff2', bold: 'Gelasio-Bold.woff2' },
      { name: 'Courier New', reg: 'CourierPrime-Regular.woff2', bold: 'CourierPrime-Bold.woff2' }
    ];

    const rules = [
      `@font-face { font-family: 'NotoSansEthiopic'; src: url('${f('NotoSansEthiopic-Regular.ttf')}') format('truetype'); font-weight: 400; font-style: normal; font-display: swap; }`,
      `@font-face { font-family: 'NotoSansEthiopic'; src: url('${f('NotoSansEthiopic-Bold.ttf')}') format('truetype'); font-weight: 700; font-style: normal; font-display: swap; }`
    ];

    fontPairs.forEach((fp) => {
      rules.push(
        `@font-face { font-family: '${fp.name}'; src: url('${f(fp.reg)}') format('woff2'); font-weight: 400; font-style: normal; font-display: swap; }`,
        `@font-face { font-family: '${fp.name}'; src: url('${f(fp.bold)}') format('woff2'); font-weight: 700; font-style: normal; font-display: swap; }`,
        `@font-face { font-family: '${fp.name}'; src: url('${f('NotoSansEthiopic-Regular.ttf')}') format('truetype'); font-weight: 400; font-style: normal; unicode-range: ${ethRange}; font-display: swap; }`,
        `@font-face { font-family: '${fp.name}'; src: url('${f('NotoSansEthiopic-Bold.ttf')}') format('truetype'); font-weight: 700; font-style: normal; unicode-range: ${ethRange}; font-display: swap; }`
      );
    });

    const style = document.createElement('style');
    style.id = 'micah-slides-office-fonts-css';
    style.textContent = rules.join('\n');
    document.head.appendChild(style);
  }

  function populateSlideFontDropdown() {
    const sel = $('sl-prop-font');
    if (!sel) return;
    sel.innerHTML = SLIDE_FONT_OPTIONS.map((opt) =>
      `<option value="${opt.value}">${opt.label}</option>`
    ).join('');
  }

  function normalizeSlideFontName(rawFont) {
    const s = String(rawFont || '').trim().toLowerCase();
    if (!s || s.includes('ethiopic') || s.includes('abyssinica') || s.includes('nyala')) return 'NotoSansEthiopic';
    if (s.includes('times') || s.includes('tinos')) return 'Times New Roman';
    if (s.includes('calibri') || s.includes('carlito') || s === 'sans-serif') return 'Calibri';
    if (s.includes('arial') || s.includes('arimo') || s.includes('helvetica')) return 'Arial';
    if (s.includes('cambria') || s.includes('caladea')) return 'Cambria';
    if (s.includes('georgia') || s.includes('gelasio') || s === 'serif') return 'Georgia';
    if (s.includes('courier') || s.includes('mono') || s.includes('consolas')) return 'Courier New';
    return 'Calibri';
  }

  async function ensureCanvasFontLoaded(fontFamily) {
    if (!document.fonts || typeof document.fonts.load !== 'function') return;
    const fam = fontFamily || 'NotoSansEthiopic';
    try {
      await Promise.all([
        document.fonts.load(`400 24px "${fam}"`),
        document.fonts.load(`700 24px "${fam}"`)
      ]);
      if (global.fabric && global.fabric.util && typeof global.fabric.util.clearFabricFontCache === 'function') {
        global.fabric.util.clearFabricFontCache(fam);
      }
    } catch (_) {
      // Ignore if font loading API rejects on older WebViews
    }
  }

  function makeSlideId() {
    return `sl_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  }

  function sanitizePptxName(raw) {
    const base = String(raw || 'Untitled')
      .replace(/\.[^.]+$/, '')
      .replace(/[\\/:*?"<>|]/g, '_')
      .trim() || 'Untitled';
    return `${base}.pptx`;
  }

  function normalizeHexColor(val, fallback = '#F5FAFF') {
    if (!val || typeof val !== 'string') return fallback;
    const s = val.trim();
    if (/^#[0-9a-fA-F]{6}$/.test(s)) return s.toUpperCase();
    if (/^#[0-9a-fA-F]{3}$/.test(s)) {
      return '#' + s.slice(1).split('').map((c) => c + c).join('').toUpperCase();
    }
    const rgb = s.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
    if (rgb) {
      const hex = (n) => Math.max(0, Math.min(255, parseInt(n, 10))).toString(16).padStart(2, '0');
      return `#${hex(rgb[1])}${hex(rgb[2])}${hex(rgb[3])}`.toUpperCase();
    }
    return fallback;
  }

  function stripHash(hex, fallback = 'F5FAFF') {
    const norm = normalizeHexColor(hex, '#' + fallback);
    return norm.slice(1);
  }
  // =========================================================================
  // Fabric.js 5.3.0 Android WebView Compatibility Patches
  // =========================================================================

  function patchFabricCompatOnce() {
    if (!global.fabric) return;

    // 1. Prevent undefined styles crash in Fabric 5.3.0 (stylesFromArray + Text.prototype)
    if (global.fabric.util && typeof global.fabric.util.stylesFromArray === 'function' && !global.fabric.util.__micahStylesPatched) {
      const origStylesFromArray = global.fabric.util.stylesFromArray;
      global.fabric.util.stylesFromArray = function (styles, text) {
        if (!styles) return {};
        const out = origStylesFromArray.call(this, styles, text);
        return (out && typeof out === 'object') ? out : {};
      };
      global.fabric.util.__micahStylesPatched = true;
    }

    if (global.fabric.Text && global.fabric.Text.prototype && !global.fabric.Text.prototype.__micahGuard) {
      const origInitDim = global.fabric.Text.prototype.initDimensions;
      global.fabric.Text.prototype.initDimensions = function () {
        if (!this.styles || typeof this.styles !== 'object') {
          this.styles = {};
        }
        return origInitDim.apply(this, arguments);
      };
      const origSetOpts = global.fabric.Text.prototype.setOptions;
      if (typeof origSetOpts === 'function') {
        global.fabric.Text.prototype.setOptions = function (options) {
          const res = origSetOpts.call(this, options);
          if (!this.styles || typeof this.styles !== 'object') {
            this.styles = {};
          }
          return res;
        };
      }
      global.fabric.Text.prototype.__micahGuard = true;
    }

    // 2. Fix Fabric 5.3.0 typo ('alphabetical' -> 'alphabetic') spamming WebView console
    try {
      if (typeof CanvasRenderingContext2D !== 'undefined' && !CanvasRenderingContext2D.prototype.__micahBaselinePatched) {
        const desc = Object.getOwnPropertyDescriptor(CanvasRenderingContext2D.prototype, 'textBaseline');
        if (desc && desc.set) {
          Object.defineProperty(CanvasRenderingContext2D.prototype, 'textBaseline', {
            configurable: true,
            get: desc.get,
            set: function (val) {
              desc.set.call(this, val === 'alphabetical' ? 'alphabetic' : val);
            }
          });
        }
        CanvasRenderingContext2D.prototype.__micahBaselinePatched = true;
      }
    } catch (_) {
      // Ignore WebView descriptor restrictions
    }
  }

  function sanitizeSlideJson(rawJson) {
    if (!rawJson || typeof rawJson !== 'object') {
      return { version: '5.3.0', background: '#06142B', objects: [] };
    }
    const copy = JSON.parse(JSON.stringify(rawJson));
    if (Array.isArray(copy.objects)) {
      copy.objects.forEach((o) => {
        if (!o || typeof o !== 'object') return;
        if (o.type === 'textbox' || o.type === 'i-text' || o.type === 'text') {
          if (!o.styles || typeof o.styles !== 'object') {
            o.styles = {};
          }
        }
      });
    }
    return copy;
  }

  // =========================================================================
  // Slide JSON Builders & Pro Presentation Templates
  // =========================================================================

  function makeRectObj(opts) {
    return {
      type: 'rect',
      version: '5.3.0',
      left: opts.left || 0,
      top: opts.top || 0,
      width: opts.width || 200,
      height: opts.height || 100,
      fill: opts.fill || '#0C2144',
      stroke: opts.stroke || null,
      strokeWidth: opts.stroke ? (opts.strokeWidth || 2) : 0,
      rx: opts.rx || 0,
      ry: opts.ry || 0,
      angle: opts.angle || 0
    };
  }

  function makeTextObj(opts) {
    return {
      type: 'textbox',
      version: '5.3.0',
      left: opts.left || 60,
      top: opts.top || 60,
      width: opts.width || 720,
      text: opts.text || 'Text',
      fontFamily: opts.fontFamily || 'NotoSansEthiopic',
      fontSize: opts.fontSize || 24,
      fontWeight: opts.fontWeight || 'normal',
      fontStyle: opts.fontStyle || 'normal',
      underline: Boolean(opts.underline),
      fill: opts.fill || '#F5FAFF',
      textAlign: opts.textAlign || 'left',
      lineHeight: opts.lineHeight || 1.25,
      styles: {}
    };
  }

  function createSlideFromSpec(bg, objects) {
    return {
      id: makeSlideId(),
      bg: bg || '#06142B',
      json: {
        version: '5.3.0',
        background: bg || '#06142B',
        objects: objects || []
      },
      thumb: ''
    };
  }

  function buildTemplateDeck(templateId) {
    const titleEl = $('sl-doc-title');

    if (templateId === 'pitch_deck') {
      if (titleEl) titleEl.value = 'MICAH_Pitch_Deck.pptx';
      return [
        createSlideFromSpec('#06142B', [
          makeRectObj({ left: 0, top: 0, width: 18, height: 540, fill: '#96FF00' }),
          makeRectObj({ left: 68, top: 76, width: 168, height: 34, fill: '#0C2144', stroke: '#00C8F0', strokeWidth: 2, rx: 16, ry: 16 }),
          makeTextObj({ left: 82, top: 83, width: 145, text: 'PITCH DECK 2026', fontFamily: 'Calibri', fontSize: 14, fontWeight: 'bold', fill: '#00C8F0', textAlign: 'center' }),
          makeTextObj({ left: 68, top: 145, width: 820, text: 'Building Next-Gen Offline Solutions', fontFamily: 'Calibri', fontSize: 52, fontWeight: 'bold', fill: '#F5FAFF' }),
          makeTextObj({ left: 68, top: 295, width: 760, text: 'Fast, reliable, zero-limit productivity built for mobile and low-connectivity environments.', fontFamily: 'Calibri', fontSize: 22, fill: '#91A5BD' }),
          makeRectObj({ left: 68, top: 420, width: 220, height: 6, fill: '#168BFF', rx: 3, ry: 3 }),
          makeTextObj({ left: 68, top: 444, width: 520, text: 'Presented by MICAH Office Next', fontFamily: 'Calibri', fontSize: 16, fill: '#96FF00', fontWeight: 'bold' })
        ]),
        createSlideFromSpec('#06142B', [
          makeTextObj({ left: 60, top: 42, width: 640, text: '01  The Problem & Opportunity', fontFamily: 'Calibri', fontSize: 36, fontWeight: 'bold', fill: '#00C8F0' }),
          makeRectObj({ left: 60, top: 120, width: 400, height: 350, fill: '#0C2144', stroke: '#168BFF', strokeWidth: 2, rx: 14, ry: 14 }),
          makeTextObj({ left: 86, top: 144, width: 350, text: 'Current Friction', fontFamily: 'Calibri', fontSize: 24, fontWeight: 'bold', fill: '#96FF00' }),
          makeTextObj({ left: 86, top: 192, width: 350, text: '• Cloud-only apps stall without stable internet\n• Heavy documents crash mobile editors\n• Poor support for Ethiopic / Ge\'ez scripts', fontFamily: 'Calibri', fontSize: 19, fill: '#F5FAFF', lineHeight: 1.45 }),
          makeRectObj({ left: 500, top: 120, width: 400, height: 350, fill: '#0C2144', stroke: '#00C8F0', strokeWidth: 2, rx: 14, ry: 14 }),
          makeTextObj({ left: 526, top: 144, width: 350, text: 'Our Solution', fontFamily: 'Calibri', fontSize: 24, fontWeight: 'bold', fill: '#00C8F0' }),
          makeTextObj({ left: 526, top: 192, width: 350, text: '• 100% offline hybrid architecture\n• Real DOCX, XLSX, PPTX & ML Kit Scan\n• Native 1,000+ page PDF performance', fontFamily: 'Calibri', fontSize: 19, fill: '#F5FAFF', lineHeight: 1.45 })
        ]),
        createSlideFromSpec('#0C2144', [
          makeTextObj({ left: 60, top: 42, width: 700, text: '02  Key Metrics & Roadmap', fontFamily: 'Calibri', fontSize: 36, fontWeight: 'bold', fill: '#F5FAFF' }),
          makeRectObj({ left: 60, top: 135, width: 260, height: 185, fill: '#06142B', stroke: '#96FF00', strokeWidth: 2, rx: 14, ry: 14 }),
          makeTextObj({ left: 80, top: 165, width: 220, text: '100%', fontFamily: 'Calibri', fontSize: 48, fontWeight: 'bold', fill: '#96FF00', textAlign: 'center' }),
          makeTextObj({ left: 80, top: 238, width: 220, text: 'Offline Reliability', fontFamily: 'Calibri', fontSize: 18, fill: '#91A5BD', textAlign: 'center' }),
          makeRectObj({ left: 350, top: 135, width: 260, height: 185, fill: '#06142B', stroke: '#00C8F0', strokeWidth: 2, rx: 14, ry: 14 }),
          makeTextObj({ left: 370, top: 165, width: 220, text: '400+', fontFamily: 'Calibri', fontSize: 48, fontWeight: 'bold', fill: '#00C8F0', textAlign: 'center' }),
          makeTextObj({ left: 370, top: 238, width: 220, text: 'Live Excel Formulas', fontFamily: 'Calibri', fontSize: 18, fill: '#91A5BD', textAlign: 'center' }),
          makeRectObj({ left: 640, top: 135, width: 260, height: 185, fill: '#06142B', stroke: '#168BFF', strokeWidth: 2, rx: 14, ry: 14 }),
          makeTextObj({ left: 660, top: 165, width: 220, text: '5 in 1', fontFamily: 'Calibri', fontSize: 48, fontWeight: 'bold', fill: '#168BFF', textAlign: 'center' }),
          makeTextObj({ left: 660, top: 238, width: 220, text: 'Integrated Studios', fontFamily: 'Calibri', fontSize: 18, fill: '#91A5BD', textAlign: 'center' }),
          makeTextObj({ left: 60, top: 370, width: 840, text: 'Next Milestone: Expand bilingual templates, automated charts, and field-ready workflows.', fontFamily: 'Calibri', fontSize: 20, fill: '#F5FAFF' })
        ]),
        createSlideFromSpec('#06142B', [
          makeRectObj({ left: 0, top: 492, width: 960, height: 48, fill: '#168BFF' }),
          makeTextObj({ left: 80, top: 165, width: 800, text: 'Thank You & Questions', fontFamily: 'Calibri', fontSize: 54, fontWeight: 'bold', fill: '#F5FAFF', textAlign: 'center' }),
          makeTextObj({ left: 120, top: 260, width: 720, text: 'አመሰግናለሁ! ጥያቄ ወይም አስተያየት ካለዎት ይጠይቁ።', fontFamily: 'NotoSansEthiopic', fontSize: 26, fill: '#96FF00', textAlign: 'center' }),
          makeTextObj({ left: 120, top: 340, width: 720, text: 'Created 100% Offline in MICAH Office Next', fontFamily: 'Calibri', fontSize: 18, fill: '#91A5BD', textAlign: 'center' })
        ])
      ];
    }

    if (templateId === 'training_deck') {
      if (titleEl) titleEl.value = 'Training_Presentation.pptx';
      return [
        createSlideFromSpec('#06142B', [
          makeRectObj({ left: 0, top: 0, width: 960, height: 12, fill: '#00C8F0' }),
          makeTextObj({ left: 70, top: 120, width: 820, text: 'Training Workshop Title', fontFamily: 'Calibri', fontSize: 48, fontWeight: 'bold', fill: '#F5FAFF' }),
          makeTextObj({ left: 70, top: 210, width: 820, text: 'From Fundamentals to Practical Mastery', fontFamily: 'Calibri', fontSize: 26, fill: '#00C8F0' }),
          makeRectObj({ left: 70, top: 295, width: 820, height: 2, fill: '#168BFF' }),
          makeTextObj({ left: 70, top: 330, width: 820, text: 'Instructor: Your Name\nDepartment / Organization • 2026', fontFamily: 'Calibri', fontSize: 20, fill: '#91A5BD', lineHeight: 1.5 })
        ]),
        createSlideFromSpec('#F5FAFF', [
          makeRectObj({ left: 0, top: 0, width: 960, height: 84, fill: '#06142B' }),
          makeTextObj({ left: 48, top: 22, width: 800, text: 'Learning Objectives', fontFamily: 'Calibri', fontSize: 32, fontWeight: 'bold', fill: '#F5FAFF' }),
          makeTextObj({ left: 60, top: 125, width: 840, text: '1. Understand core concepts, architecture, and workflow design.\n\n2. Build structured dictionaries, templates, and validation rules.\n\n3. Apply hands-on exercises to real-world field datasets.\n\n4. Export clean deliverables and verify final output quality.', fontFamily: 'Calibri', fontSize: 22, fill: '#0C2144', lineHeight: 1.4 })
        ]),
        createSlideFromSpec('#F5FAFF', [
          makeRectObj({ left: 0, top: 0, width: 960, height: 84, fill: '#06142B' }),
          makeTextObj({ left: 48, top: 22, width: 800, text: 'Step-by-Step Practical Workflow', fontFamily: 'Calibri', fontSize: 32, fontWeight: 'bold', fill: '#F5FAFF' }),
          makeRectObj({ left: 50, top: 130, width: 265, height: 320, fill: '#E8F3FF', stroke: '#168BFF', strokeWidth: 2, rx: 12, ry: 12 }),
          makeTextObj({ left: 70, top: 155, width: 225, text: 'Step 1: Setup', fontFamily: 'Calibri', fontSize: 22, fontWeight: 'bold', fill: '#06142B' }),
          makeTextObj({ left: 70, top: 205, width: 225, text: 'Define variables, structure, and clear naming standards.', fontFamily: 'Calibri', fontSize: 18, fill: '#1E293B' }),
          makeRectObj({ left: 348, top: 130, width: 265, height: 320, fill: '#E8F3FF', stroke: '#00C8F0', strokeWidth: 2, rx: 12, ry: 12 }),
          makeTextObj({ left: 368, top: 155, width: 225, text: 'Step 2: Execute', fontFamily: 'Calibri', fontSize: 22, fontWeight: 'bold', fill: '#06142B' }),
          makeTextObj({ left: 368, top: 205, width: 225, text: 'Collect, clean, and test entries with logic checks.', fontFamily: 'Calibri', fontSize: 18, fill: '#1E293B' }),
          makeRectObj({ left: 645, top: 130, width: 265, height: 320, fill: '#ECFCCB', stroke: '#65A30D', strokeWidth: 2, rx: 12, ry: 12 }),
          makeTextObj({ left: 665, top: 155, width: 225, text: 'Step 3: Review', fontFamily: 'Calibri', fontSize: 22, fontWeight: 'bold', fill: '#06142B' }),
          makeTextObj({ left: 665, top: 205, width: 225, text: 'Analyze summary outputs and publish final report.', fontFamily: 'Calibri', fontSize: 18, fill: '#1E293B' })
        ]),
        createSlideFromSpec('#06142B', [
          makeTextObj({ left: 70, top: 150, width: 820, text: 'Summary & Key Takeaways', fontFamily: 'Calibri', fontSize: 42, fontWeight: 'bold', fill: '#96FF00', textAlign: 'center' }),
          makeTextObj({ left: 100, top: 240, width: 760, text: 'Practice consistently, validate every output, and keep your files organized.', fontFamily: 'Calibri', fontSize: 24, fill: '#F5FAFF', textAlign: 'center' })
        ])
      ];
    }

    if (templateId === 'minimal_light') {
      if (titleEl) titleEl.value = 'Executive_Deck.pptx';
      return [
        createSlideFromSpec('#FFFFFF', [
          makeRectObj({ left: 0, top: 0, width: 24, height: 540, fill: '#168BFF' }),
          makeTextObj({ left: 76, top: 155, width: 800, text: 'Executive Briefing', fontFamily: 'Cambria', fontSize: 52, fontWeight: 'bold', fill: '#06142B' }),
          makeTextObj({ left: 76, top: 245, width: 760, text: 'Quarterly Highlights, Strategic Priorities & Action Plan', fontFamily: 'Calibri', fontSize: 22, fill: '#475569' }),
          makeRectObj({ left: 76, top: 325, width: 140, height: 5, fill: '#00C8F0' })
        ]),
        createSlideFromSpec('#FFFFFF', [
          makeTextObj({ left: 60, top: 45, width: 840, text: 'Key Discussion Points', fontFamily: 'Cambria', fontSize: 36, fontWeight: 'bold', fill: '#06142B' }),
          makeRectObj({ left: 60, top: 104, width: 840, height: 2, fill: '#CBD5E1' }),
          makeTextObj({ left: 60, top: 135, width: 840, text: '• Major achievements delivered on schedule\n• Resource allocation and budget discipline\n• Immediate next actions for the upcoming quarter', fontFamily: 'Calibri', fontSize: 23, fill: '#1E293B', lineHeight: 1.6 })
        ]),
        createSlideFromSpec('#F5FAFF', [
          makeTextObj({ left: 80, top: 200, width: 800, text: 'Next Steps & Q&A', fontFamily: 'Cambria', fontSize: 46, fontWeight: 'bold', fill: '#168BFF', textAlign: 'center' }),
          makeTextObj({ left: 120, top: 280, width: 720, text: 'Contact & Follow-up Details', fontFamily: 'Calibri', fontSize: 20, fill: '#475569', textAlign: 'center' })
        ])
      ];
    }

    // Default Blank Slide
    if (titleEl) titleEl.value = 'Untitled.pptx';
    return [
      createSlideFromSpec('#06142B', [
        makeTextObj({ left: 80, top: 160, width: 800, text: 'Double-Tap to Edit Title', fontFamily: 'Calibri', fontSize: 44, fontWeight: 'bold', fill: '#F5FAFF', textAlign: 'center' }),
        makeTextObj({ left: 120, top: 250, width: 720, text: 'Subtitle or speaker name • English / አማርኛ', fontFamily: 'NotoSansEthiopic', fontSize: 22, fill: '#91A5BD', textAlign: 'center' })
      ])
    ];
  }
  // =========================================================================
  // Fabric.js Canvas Setup, Responsive Scaling & Slide Serialization
  // =========================================================================

  function initFabricCanvas() {
    if (!global.fabric) {
      throw new Error('Fabric.js engine is not loaded');
    }
    patchFabricCompatOnce();

    const el = $('sl-fabric-canvas');
    if (!el) throw new Error('Slide canvas element missing');

    // Configure crisp, touch-friendly selection handles matching MICAH palette
    global.fabric.Object.prototype.set({
      borderColor: '#00C8F0',
      cornerColor: '#96FF00',
      cornerStrokeColor: '#06142B',
      cornerSize: 13,
      touchCornerSize: 26,
      transparentCorners: false,
      cornerStyle: 'circle',
      padding: 6
    });

    canvas = new global.fabric.Canvas(el, {
      width: LOGICAL_W,
      height: LOGICAL_H,
      backgroundColor: '#06142B',
      preserveObjectStacking: true,
      selection: true
    });

    const onCanvasMutated = () => {
      if (isLoadingSlide) return;
      syncActiveSlideFromCanvas();
      pushUndoSnapshot();
      scheduleThumbUpdate();
      scheduleAutosave();
    };

    canvas.on('object:modified', onCanvasMutated);
    canvas.on('text:changed', () => {
      if (isLoadingSlide) return;
      syncActiveSlideFromCanvas();
      scheduleThumbUpdate();
      scheduleAutosave();
    });
    canvas.on('text:editing:exited', onCanvasMutated);

    canvas.on('selection:created', syncStyleBarFromSelection);
    canvas.on('selection:updated', syncStyleBarFromSelection);
    canvas.on('selection:cleared', syncStyleBarFromSelection);

    resizeCanvasToStage();
  }

  function resizeCanvasToStage() {
    if (!canvas || !rootEl) return;
    const stage = $('sl-stage-area');
    const shell = $('sl-canvas-shell');
    if (!stage || !shell) return;

    const availW = Math.max(240, stage.clientWidth - 24);
    const availH = Math.max(150, stage.clientHeight - 44);
    const scale = Math.min(availW / LOGICAL_W, availH / LOGICAL_H, 1.35);

    currentScale = Math.max(0.22, scale);
    const dispW = Math.round(LOGICAL_W * currentScale);
    const dispH = Math.round(LOGICAL_H * currentScale);

    canvas.setDimensions({ width: dispW, height: dispH });
    canvas.setZoom(currentScale);
    shell.style.width = `${dispW}px`;
    shell.style.height = `${dispH}px`;
    canvas.renderAll();
  }

  function captureCurrentCanvasThumb() {
    if (!canvas) return '';
    try {
      const mult = 240 / Math.max(1, canvas.getWidth());
      return canvas.toDataURL({
        format: 'jpeg',
        quality: 0.72,
        multiplier: mult
      });
    } catch (_) {
      return '';
    }
  }

  async function preloadFontsInSlideJson(slideJson) {
    if (!slideJson || !Array.isArray(slideJson.objects)) return;
    const used = new Set();
    slideJson.objects.forEach((o) => {
      if (o && o.fontFamily) used.add(o.fontFamily);
    });
    if (used.size > 0) {
      await Promise.all(Array.from(used).map((fam) => ensureCanvasFontLoaded(fam)));
    }
  }

  async function renderSlideJsonToDataUrl(slideObj, targetWidth = 1280) {
    if (!global.fabric) return '';
    patchFabricCompatOnce();
    const safeJson = sanitizeSlideJson(slideObj.json);
    await preloadFontsInSlideJson(safeJson);

    return new Promise((resolve) => {
      const tempEl = document.createElement('canvas');
      tempEl.width = LOGICAL_W;
      tempEl.height = LOGICAL_H;
      const staticCanvas = new global.fabric.StaticCanvas(tempEl, {
        width: LOGICAL_W,
        height: LOGICAL_H,
        backgroundColor: slideObj.bg || '#06142B'
      });

      staticCanvas.loadFromJSON(safeJson, () => {
        staticCanvas.setBackgroundColor(slideObj.bg || '#06142B', () => {
          staticCanvas.renderAll();
          let url = '';
          try {
            url = staticCanvas.toDataURL({
              format: 'jpeg',
              quality: targetWidth >= 1000 ? 0.92 : 0.72,
              multiplier: targetWidth / LOGICAL_W
            });
          } catch (err) {
            console.warn('Offscreen slide render failed:', err);
          }
          staticCanvas.dispose();
          resolve(url);
        });
      });
    });
  }

  function syncActiveSlideFromCanvas() {
    if (!canvas || !slides[activeSlideIndex]) return;
    const sl = slides[activeSlideIndex];
    sl.bg = normalizeHexColor(canvas.backgroundColor, sl.bg || '#06142B');
    sl.json = canvas.toJSON(['rx', 'ry']);
    sl.json.background = sl.bg;
  }

  async function loadSlideIntoCanvas(index) {
    if (!canvas || !slides[index]) return;
    activeSlideIndex = index;
    const sl = slides[index];
    isLoadingSlide = true;

    const safeJson = sanitizeSlideJson(sl.json);
    await preloadFontsInSlideJson(safeJson);

    return new Promise((resolve) => {
      canvas.discardActiveObject();
      canvas.loadFromJSON(safeJson, () => {
        canvas.setBackgroundColor(sl.bg || '#06142B', () => {
          canvas.setZoom(currentScale);
          canvas.renderAll();
          isLoadingSlide = false;

          sl.thumb = captureCurrentCanvasThumb();
          const bgInput = $('sl-bg-color');
          if (bgInput) bgInput.value = normalizeHexColor(sl.bg, '#06142B');

          syncStyleBarFromSelection();
          renderThumbsStrip();
          resolve();
        });
      });
    });
  }

  async function regenerateAllMissingThumbs() {
    for (let i = 0; i < slides.length; i++) {
      if (i === activeSlideIndex) {
        slides[i].thumb = captureCurrentCanvasThumb();
      } else if (!slides[i].thumb) {
        slides[i].thumb = await renderSlideJsonToDataUrl(slides[i], 240);
      }
    }
    renderThumbsStrip();
  }

  function scheduleThumbUpdate() {
    if (thumbTimer) clearTimeout(thumbTimer);
    thumbTimer = setTimeout(() => {
      if (slides[activeSlideIndex]) {
        slides[activeSlideIndex].thumb = captureCurrentCanvasThumb();
        renderThumbsStrip();
      }
    }, 220);
  }

  function renderThumbsStrip() {
    const strip = $('sl-thumbs-strip');
    const counter = $('sl-slide-counter');
    if (counter) {
      counter.textContent = `Slide ${activeSlideIndex + 1} / ${slides.length}`;
    }
    if (!strip) return;

    strip.innerHTML = slides.map((sl, idx) => `
      <button class="sl-thumb-card ${idx === activeSlideIndex ? 'active' : ''}" data-sl-idx="${idx}" type="button">
        ${sl.thumb ? `<img src="${sl.thumb}" alt="Slide ${idx + 1}" />` : `<div style="width:100%;height:100%;background:${sl.bg || '#06142B'}"></div>`}
        <span class="sl-thumb-badge">${idx + 1}</span>
      </button>
    `).join('');

    const activeCard = strip.querySelector('.sl-thumb-card.active');
    if (activeCard && typeof activeCard.scrollIntoView === 'function') {
      activeCard.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });
    }
  }

  // =========================================================================
  // Undo / Redo History & Auto-Save Drafts
  // =========================================================================

  function captureDeckSnapshot() {
    return JSON.stringify({
      activeSlideIndex,
      slides: slides.map((s) => ({ id: s.id, bg: s.bg, json: s.json }))
    });
  }

  function pushUndoSnapshot() {
    const snap = captureDeckSnapshot();
    if (undoStack.length > 0 && undoStack[undoStack.length - 1] === snap) {
      return;
    }
    undoStack.push(snap);
    if (undoStack.length > MAX_UNDO_STACK) {
      undoStack.shift();
    }
    redoStack = [];
  }

  async function performUndo() {
    if (undoStack.length <= 1) {
      global.MicahApp.toast('Nothing to undo', 'info', 1400);
      return;
    }
    const current = undoStack.pop();
    redoStack.push(current);
    const prev = JSON.parse(undoStack[undoStack.length - 1]);
    slides = prev.slides.map((s) => ({ ...s, thumb: '' }));
    activeSlideIndex = Math.min(prev.activeSlideIndex || 0, slides.length - 1);
    await loadSlideIntoCanvas(activeSlideIndex);
    regenerateAllMissingThumbs();
    scheduleAutosave();
  }

  async function performRedo() {
    if (redoStack.length === 0) {
      global.MicahApp.toast('Nothing to redo', 'info', 1400);
      return;
    }
    const nextStr = redoStack.pop();
    undoStack.push(nextStr);
    const next = JSON.parse(nextStr);
    slides = next.slides.map((s) => ({ ...s, thumb: '' }));
    activeSlideIndex = Math.min(next.activeSlideIndex || 0, slides.length - 1);
    await loadSlideIntoCanvas(activeSlideIndex);
    regenerateAllMissingThumbs();
    scheduleAutosave();
  }

  function setAutosaveBadge(label, color) {
    const el = $('sl-autosave-badge');
    if (!el) return;
    el.textContent = label;
    el.style.color = color || 'var(--neon-lime)';
  }

  function scheduleAutosave() {
    isDirty = true;
    setAutosaveBadge('Saving...', 'var(--electric-cyan)');
    if (autosaveTimer) clearTimeout(autosaveTimer);
    autosaveTimer = setTimeout(() => {
      persistDraftNow();
    }, 1100);
  }

  async function persistDraftNow() {
    if (!slides.length) return;
    syncActiveSlideFromCanvas();
    const titleEl = $('sl-doc-title');
    const payload = {
      title: titleEl ? titleEl.value : 'Untitled.pptx',
      currentFileUri,
      activeSlideIndex,
      slides: slides.map((s) => ({ id: s.id, bg: s.bg, json: s.json })),
      savedAt: Date.now()
    };
    try {
      await global.MicahBridge.file.saveDraft('slides', draftId, payload);
      setAutosaveBadge('Draft Saved', 'var(--neon-lime)');
    } catch (err) {
      console.warn('Slides draft autosave failed:', err);
      setAutosaveBadge('Draft Error', 'var(--danger-red)');
    }
  }
  // =========================================================================
  // Insert Objects (Text, Heading, Shapes, Gallery Images)
  // =========================================================================

  function commitAddedObject(obj, enterTextEdit = false) {
    canvas.add(obj);
    canvas.setActiveObject(obj);
    canvas.renderAll();
    if (enterTextEdit && typeof obj.enterEditing === 'function') {
      obj.enterEditing();
      obj.selectAll();
    }
    syncActiveSlideFromCanvas();
    pushUndoSnapshot();
    scheduleThumbUpdate();
    scheduleAutosave();
    syncStyleBarFromSelection();
  }

  function isLightBackground() {
    const bg = normalizeHexColor(canvas ? canvas.backgroundColor : '#06142B', '#06142B');
    const r = parseInt(bg.slice(1, 3), 16);
    const g = parseInt(bg.slice(3, 5), 16);
    const b = parseInt(bg.slice(5, 7), 16);
    const luma = 0.299 * r + 0.587 * g + 0.114 * b;
    return luma > 155;
  }

  function addTextBox(isTitle = false) {
    const textColor = isLightBackground() ? '#06142B' : '#F5FAFF';
    const fontSel = $('sl-prop-font');
    const chosenFont = (fontSel && fontSel.value) ? fontSel.value : 'NotoSansEthiopic';
    const tb = new global.fabric.Textbox(isTitle ? 'Slide Heading' : 'Tap to edit text', {
      left: 90,
      top: isTitle ? 70 : 180,
      width: isTitle ? 780 : 480,
      fontFamily: chosenFont,
      fontSize: isTitle ? 42 : 24,
      fontWeight: isTitle ? 'bold' : 'normal',
      fill: textColor,
      textAlign: 'left',
      lineHeight: 1.25,
      styles: {}
    });
    commitAddedObject(tb, true);
  }

  function addShape(kind) {
    let shape = null;
    if (kind === 'rect') {
      shape = new global.fabric.Rect({
        left: 260,
        top: 150,
        width: 240,
        height: 150,
        fill: '#168BFF',
        stroke: '#00C8F0',
        strokeWidth: 2
      });
    } else if (kind === 'roundrect') {
      shape = new global.fabric.Rect({
        left: 220,
        top: 140,
        width: 320,
        height: 190,
        fill: '#0C2144',
        stroke: '#00C8F0',
        strokeWidth: 3,
        rx: 18,
        ry: 18
      });
    } else if (kind === 'circle') {
      shape = new global.fabric.Circle({
        left: 360,
        top: 170,
        radius: 85,
        fill: '#00C8F0',
        stroke: '#F5FAFF',
        strokeWidth: 2
      });
    } else if (kind === 'triangle') {
      shape = new global.fabric.Triangle({
        left: 360,
        top: 155,
        width: 180,
        height: 160,
        fill: '#96FF00',
        stroke: '#06142B',
        strokeWidth: 2
      });
    } else if (kind === 'line') {
      shape = new global.fabric.Line([140, 270, 820, 270], {
        stroke: '#00C8F0',
        strokeWidth: 5,
        fill: '#00C8F0'
      });
    }
    if (shape) commitAddedObject(shape, false);
  }

  async function addGalleryImage() {
    try {
      const res = await global.MicahBridge.file.pickImageFromGallery(1400);
      if (!res || res.cancelled || !res.dataUrl) return;

      global.fabric.Image.fromURL(res.dataUrl, (img) => {
        if (!img) {
          global.MicahApp.toast('Could not decode selected image', 'error');
          return;
        }
        const maxW = 540;
        const maxH = 380;
        const scale = Math.min(1, maxW / (img.width || 1), maxH / (img.height || 1));
        img.set({
          left: Math.round((LOGICAL_W - (img.width || 300) * scale) / 2),
          top: Math.round((LOGICAL_H - (img.height || 200) * scale) / 2),
          scaleX: scale,
          scaleY: scale
        });
        commitAddedObject(img, false);
        global.MicahApp.toast('Image added to slide', 'success', 1500);
      });
    } catch (err) {
      console.error('Slides image insert error:', err);
      global.MicahApp.toast(err.message || 'Image insert failed', 'error');
    }
  }

  // =========================================================================
  // Style, Color, Layer Order & Object Manipulation
  // =========================================================================

  function isTextObject(obj) {
    return Boolean(obj && (obj.type === 'textbox' || obj.type === 'i-text' || obj.type === 'text'));
  }

  function syncStyleBarFromSelection() {
    if (!canvas || !rootEl) return;
    const obj = canvas.getActiveObject();

    const fontEl = $('sl-prop-font');
    const sizeEl = $('sl-prop-size');
    const boldBtn = $('sl-prop-bold');
    const italicBtn = $('sl-prop-italic');
    const underBtn = $('sl-prop-underline');
    const fillEl = $('sl-prop-fill');
    const strokeEl = $('sl-prop-stroke');

    if (!obj) {
      if (boldBtn) boldBtn.classList.remove('active');
      if (italicBtn) italicBtn.classList.remove('active');
      if (underBtn) underBtn.classList.remove('active');
      rootEl.querySelectorAll('.sl-btn[data-sl-align]').forEach((b) => b.classList.remove('active'));
      return;
    }

    if (fillEl && typeof obj.fill === 'string') {
      fillEl.value = normalizeHexColor(obj.fill, '#F5FAFF');
    }
    if (strokeEl && typeof obj.stroke === 'string') {
      strokeEl.value = normalizeHexColor(obj.stroke, '#00C8F0');
    }

    if (isTextObject(obj)) {
      if (fontEl) {
        fontEl.value = normalizeSlideFontName(obj.fontFamily);
      }
      if (sizeEl) {
        const sz = String(Math.round(obj.fontSize || 24));
        if (Array.from(sizeEl.options).some((o) => o.value === sz)) {
          sizeEl.value = sz;
        }
      }
      if (boldBtn) boldBtn.classList.toggle('active', obj.fontWeight === 'bold' || Number(obj.fontWeight) >= 700);
      if (italicBtn) italicBtn.classList.toggle('active', obj.fontStyle === 'italic');
      if (underBtn) underBtn.classList.toggle('active', Boolean(obj.underline));
      rootEl.querySelectorAll('.sl-btn[data-sl-align]').forEach((b) => {
        b.classList.toggle('active', (obj.textAlign || 'left') === b.getAttribute('data-sl-align'));
      });
    } else {
      if (boldBtn) boldBtn.classList.remove('active');
      if (italicBtn) italicBtn.classList.remove('active');
      if (underBtn) underBtn.classList.remove('active');
      rootEl.querySelectorAll('.sl-btn[data-sl-align]').forEach((b) => b.classList.remove('active'));
    }
  }

  function mutateSelectedObject(mutator, requireText = false) {
    if (!canvas) return;
    const obj = canvas.getActiveObject();
    if (!obj) {
      global.MicahApp.toast('Select an object on the slide first.', 'info', 1600);
      return;
    }
    if (requireText && !isTextObject(obj)) {
      global.MicahApp.toast('Select a text box for typography styling.', 'info', 1600);
      return;
    }
    mutator(obj);
    obj.setCoords();
    canvas.renderAll();
    syncActiveSlideFromCanvas();
    pushUndoSnapshot();
    scheduleThumbUpdate();
    scheduleAutosave();
    syncStyleBarFromSelection();
  }

  async function applyFontToSelectedObject(nextFont) {
    if (!canvas) return;
    const obj = canvas.getActiveObject();
    if (!obj || !isTextObject(obj)) {
      global.MicahApp.toast('Select a text box for typography styling.', 'info', 1600);
      return;
    }
    await ensureCanvasFontLoaded(nextFont);
    mutateSelectedObject((o) => {
      o.set('fontFamily', nextFont);
      if (typeof o.initDimensions === 'function') o.initDimensions();
    }, true);
  }

  function duplicateSelectedObject() {
    if (!canvas) return;
    const obj = canvas.getActiveObject();
    if (!obj) {
      global.MicahApp.toast('Select an object to duplicate.', 'info', 1500);
      return;
    }
    obj.clone((cloned) => {
      canvas.discardActiveObject();
      cloned.set({
        left: (obj.left || 0) + 26,
        top: (obj.top || 0) + 26
      });
      commitAddedObject(cloned, false);
    });
  }

  function deleteSelectedObject() {
    if (!canvas) return;
    const active = canvas.getActiveObjects();
    if (!active || active.length === 0) {
      global.MicahApp.toast('Select an object to delete.', 'info', 1500);
      return;
    }
    active.forEach((o) => canvas.remove(o));
    canvas.discardActiveObject();
    canvas.renderAll();
    syncActiveSlideFromCanvas();
    pushUndoSnapshot();
    scheduleThumbUpdate();
    scheduleAutosave();
    syncStyleBarFromSelection();
  }

  // =========================================================================
  // Multi-Slide Management (Background, Add, Duplicate, Reorder, Delete)
  // =========================================================================

  function setSlideBackground(hexColor) {
    if (!canvas || !slides[activeSlideIndex]) return;
    const clean = normalizeHexColor(hexColor, '#06142B');
    const bgInput = $('sl-bg-color');
    if (bgInput) bgInput.value = clean;

    canvas.setBackgroundColor(clean, () => {
      canvas.renderAll();
      syncActiveSlideFromCanvas();
      pushUndoSnapshot();
      scheduleThumbUpdate();
      scheduleAutosave();
    });
  }

  async function switchToSlide(idx) {
    if (idx < 0 || idx >= slides.length || idx === activeSlideIndex) return;
    syncActiveSlideFromCanvas();
    slides[activeSlideIndex].thumb = captureCurrentCanvasThumb();
    await loadSlideIntoCanvas(idx);
  }

  async function addNewSlide() {
    syncActiveSlideFromCanvas();
    slides[activeSlideIndex].thumb = captureCurrentCanvasThumb();
    const curBg = slides[activeSlideIndex] ? slides[activeSlideIndex].bg : '#06142B';
    const txtColor = isLightBackground() ? '#06142B' : '#F5FAFF';
    const fresh = createSlideFromSpec(curBg, [
      makeTextObj({ left: 70, top: 56, width: 820, text: 'Slide Title', fontFamily: 'Calibri', fontSize: 38, fontWeight: 'bold', fill: txtColor }),
      makeTextObj({ left: 70, top: 145, width: 820, text: '• Key point one\n• Key point two\n• Key point three', fontFamily: 'Calibri', fontSize: 22, fill: txtColor, lineHeight: 1.5 })
    ]);
    const insertAt = activeSlideIndex + 1;
    slides.splice(insertAt, 0, fresh);
    await loadSlideIntoCanvas(insertAt);
    pushUndoSnapshot();
    scheduleAutosave();
  }

  async function duplicateCurrentSlide() {
    syncActiveSlideFromCanvas();
    const cur = slides[activeSlideIndex];
    const copy = {
      id: makeSlideId(),
      bg: cur.bg,
      json: JSON.parse(JSON.stringify(cur.json)),
      thumb: cur.thumb
    };
    const insertAt = activeSlideIndex + 1;
    slides.splice(insertAt, 0, copy);
    await loadSlideIntoCanvas(insertAt);
    pushUndoSnapshot();
    scheduleAutosave();
    global.MicahApp.toast('Slide duplicated', 'success', 1400);
  }

  async function moveCurrentSlide(delta) {
    const target = activeSlideIndex + delta;
    if (target < 0 || target >= slides.length) return;
    syncActiveSlideFromCanvas();
    const [moved] = slides.splice(activeSlideIndex, 1);
    slides.splice(target, 0, moved);
    activeSlideIndex = target;
    renderThumbsStrip();
    pushUndoSnapshot();
    scheduleAutosave();
  }

  async function deleteCurrentSlide() {
    if (slides.length <= 1) {
      global.MicahApp.toast('Presentation must have at least 1 slide.', 'info');
      return;
    }
    const ok = await global.MicahApp.confirm({
      title: 'Delete Slide',
      message: `Delete Slide ${activeSlideIndex + 1}?`
    });
    if (!ok) return;
    slides.splice(activeSlideIndex, 1);
    const nextIdx = Math.min(activeSlideIndex, slides.length - 1);
    await loadSlideIntoCanvas(nextIdx);
    pushUndoSnapshot();
    scheduleAutosave();
  }
  // =========================================================================
  // Fullscreen Presenter Mode (Touch Swipe + Prev/Next Controls)
  // =========================================================================

  async function openPresenterMode() {
    if (!slides.length) return;
    syncActiveSlideFromCanvas();
    global.MicahApp.showLoading('Preparing Presenter Mode...', `0 / ${slides.length}`, 5);

    try {
      presenterImages = [];
      for (let i = 0; i < slides.length; i++) {
        global.MicahApp.updateLoading(
          `Rendering slide ${i + 1} / ${slides.length}`,
          Math.round(((i + 1) / slides.length) * 100)
        );
        const url = await renderSlideJsonToDataUrl(slides[i], 1440);
        presenterImages.push(url);
      }

      presenterIndex = activeSlideIndex;
      presenterOpen = true;
      updatePresenterView();

      const overlay = $('sl-presenter-overlay');
      if (overlay) overlay.classList.remove('hidden');
      global.MicahApp.hideLoading();
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Presenter mode failed:', err);
      global.MicahApp.toast('Unable to start presentation', 'error');
    }
  }

  function updatePresenterView() {
    const img = $('sl-pres-img');
    const counter = $('sl-pres-counter');
    if (img && presenterImages[presenterIndex]) {
      img.src = presenterImages[presenterIndex];
    }
    if (counter) {
      counter.textContent = `${presenterIndex + 1} / ${presenterImages.length}`;
    }
  }

  function stepPresenter(delta) {
    if (!presenterOpen || !presenterImages.length) return;
    const next = presenterIndex + delta;
    if (next < 0 || next >= presenterImages.length) return;
    presenterIndex = next;
    updatePresenterView();
  }

  function closePresenterMode() {
    presenterOpen = false;
    presenterImages = [];
    const overlay = $('sl-presenter-overlay');
    if (overlay) overlay.classList.add('hidden');
  }

  // =========================================================================
  // Real .PPTX Export (PptxGenJS with Office Font Mapping)
  // =========================================================================

  function mapPptxFont(fabricFont, text) {
    if (/[\u1200-\u137F\u1380-\u139F\u2D80-\u2DDF]/.test(text || '')) {
      return 'Noto Sans Ethiopic';
    }
    const norm = normalizeSlideFontName(fabricFont);
    const match = SLIDE_FONT_OPTIONS.find((opt) => opt.value === norm);
    return match ? match.pptxName : 'Calibri';
  }

  async function buildRealPptxBytes() {
    const PptxGenJS = global.PptxGenJS;
    if (!PptxGenJS) {
      throw new Error('PptxGenJS engine is not loaded');
    }

    syncActiveSlideFromCanvas();
    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_16x9'; // 10.0 x 5.625 in (= 960 x 540 at 96 dpi)
    pptx.author = 'MICAH Office Next';
    pptx.title = sanitizePptxName($('sl-doc-title') ? $('sl-doc-title').value : 'Presentation').replace(/\.pptx$/i, '');

    for (const sl of slides) {
      const pSlide = pptx.addSlide();
      pSlide.background = { color: stripHash(sl.bg, '06142B') };

      const objs = (sl.json && Array.isArray(sl.json.objects)) ? sl.json.objects : [];
      for (const o of objs) {
        const sx = o.scaleX || 1;
        const sy = o.scaleY || 1;
        const x = Number(((o.left || 0) / PX_PER_INCH).toFixed(3));
        const y = Number(((o.top || 0) / PX_PER_INCH).toFixed(3));
        const w = Math.max(0.1, Number((((o.width || 100) * sx) / PX_PER_INCH).toFixed(3)));
        const h = Math.max(0.1, Number((((o.height || 50) * sy) / PX_PER_INCH).toFixed(3)));
        const rotate = Math.round(o.angle || 0);

        if (o.type === 'textbox' || o.type === 'i-text' || o.type === 'text') {
          const textStr = String(o.text || '');
          const fontPt = Math.max(8, Math.round((o.fontSize || 24) * Math.max(sx, sy) * 0.75));
          pSlide.addText(textStr, {
            x,
            y,
            w,
            h: Math.max(h, 0.4),
            fontFace: mapPptxFont(o.fontFamily, textStr),
            fontSize: fontPt,
            color: stripHash(o.fill, 'F5FAFF'),
            bold: o.fontWeight === 'bold' || Number(o.fontWeight) >= 700,
            italic: o.fontStyle === 'italic',
            underline: Boolean(o.underline),
            align: o.textAlign || 'left',
            valign: 'top',
            margin: 2,
            rotate
          });
        } else if (o.type === 'image' && o.src && String(o.src).startsWith('data:image')) {
          pSlide.addImage({
            data: o.src,
            x,
            y,
            w,
            h,
            rotate
          });
        } else if (o.type === 'rect') {
          const isRounded = (o.rx && o.rx > 2) || (o.ry && o.ry > 2);
          const shapeType = isRounded ? pptx.ShapeType.roundRect : pptx.ShapeType.rect;
          const opts = {
            x,
            y,
            w,
            h,
            rotate,
            fill: { color: stripHash(o.fill, '168BFF') }
          };
          if (o.stroke && o.strokeWidth > 0) {
            opts.line = { color: stripHash(o.stroke, '00C8F0'), width: Math.max(1, o.strokeWidth * 0.75) };
          } else {
            opts.line = { type: 'none' };
          }
          if (isRounded) {
            opts.rectRadius = 0.14;
          }
          pSlide.addShape(shapeType, opts);
        } else if (o.type === 'circle' || o.type === 'ellipse') {
          const radX = (o.radius || (o.width || 100) / 2) * sx;
          const radY = (o.radius || (o.height || 100) / 2) * sy;
          const opts = {
            x,
            y,
            w: Math.max(0.1, Number(((radX * 2) / PX_PER_INCH).toFixed(3))),
            h: Math.max(0.1, Number(((radY * 2) / PX_PER_INCH).toFixed(3))),
            rotate,
            fill: { color: stripHash(o.fill, '00C8F0') }
          };
          if (o.stroke && o.strokeWidth > 0) {
            opts.line = { color: stripHash(o.stroke, 'F5FAFF'), width: Math.max(1, o.strokeWidth * 0.75) };
          } else {
            opts.line = { type: 'none' };
          }
          pSlide.addShape(pptx.ShapeType.ellipse, opts);
        } else if (o.type === 'triangle') {
          const opts = {
            x,
            y,
            w,
            h,
            rotate,
            fill: { color: stripHash(o.fill, '96FF00') }
          };
          if (o.stroke && o.strokeWidth > 0) {
            opts.line = { color: stripHash(o.stroke, '06142B'), width: Math.max(1, o.strokeWidth * 0.75) };
          } else {
            opts.line = { type: 'none' };
          }
          pSlide.addShape(pptx.ShapeType.triangle, opts);
        } else if (o.type === 'line') {
          pSlide.addShape(pptx.ShapeType.line, {
            x,
            y,
            w: Math.max(0.2, w),
            h: Math.max(0.01, h === 0.1 ? 0 : h),
            rotate,
            line: {
              color: stripHash(o.stroke || o.fill, '00C8F0'),
              width: Math.max(1, (o.strokeWidth || 3) * 0.75)
            }
          });
        }
      }
    }

    const out = await pptx.write({ outputType: 'uint8array' });
    if (out instanceof Uint8Array) return out;
    if (out instanceof ArrayBuffer) return new Uint8Array(out);
    if (typeof out === 'string') return global.MicahBridge.utils.base64ToUint8Array(out);
    return new Uint8Array(await out.arrayBuffer());
  }

  // =========================================================================
  // Real .PPTX Import via JSZip (Slides, Fonts, Shapes, Colors & Images)
  // =========================================================================

  async function importPptxBytes(bytes) {
    if (!global.JSZip) {
      throw new Error('JSZip engine is not loaded');
    }
    const zip = await global.JSZip.loadAsync(bytes);
    const parser = new DOMParser();

    let slideEmuW = 9144000;
    let slideEmuH = 5143500;
    const presEntry = zip.file('ppt/presentation.xml');
    if (presEntry) {
      const presXml = parser.parseFromString(await presEntry.async('string'), 'application/xml');
      const sldSz = presXml.getElementsByTagNameNS('*', 'sldSz')[0];
      if (sldSz) {
        const cx = parseInt(sldSz.getAttribute('cx') || '0', 10);
        const cy = parseInt(sldSz.getAttribute('cy') || '0', 10);
        if (cx > 0 && cy > 0) {
          slideEmuW = cx;
          slideEmuH = cy;
        }
      }
    }

    const scaleX = LOGICAL_W / slideEmuW;
    const scaleY = LOGICAL_H / slideEmuH;

    const slidePaths = Object.keys(zip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => {
        const na = parseInt(a.match(/slide(\d+)\.xml/i)[1], 10);
        const nb = parseInt(b.match(/slide(\d+)\.xml/i)[1], 10);
        return na - nb;
      });

    if (slidePaths.length === 0) {
      throw new Error('No readable slides found inside this .pptx archive');
    }

    const importedSlides = [];

    for (const slidePath of slidePaths) {
      const xmlStr = await zip.file(slidePath).async('string');
      const doc = parser.parseFromString(xmlStr, 'application/xml');

      const relMap = {};
      const fileName = slidePath.split('/').pop();
      const relEntry = zip.file(`ppt/slides/_rels/${fileName}.rels`);
      if (relEntry) {
        const relDoc = parser.parseFromString(await relEntry.async('string'), 'application/xml');
        Array.from(relDoc.getElementsByTagName('Relationship')).forEach((r) => {
          const id = r.getAttribute('Id');
          const target = r.getAttribute('Target');
          if (id && target) relMap[id] = target;
        });
      }

      let bg = '#FFFFFF';
      const bgNode = doc.getElementsByTagNameNS('*', 'bg')[0];
      if (bgNode) {
        const srgb = bgNode.getElementsByTagNameNS('*', 'srgbClr')[0];
        if (srgb && srgb.getAttribute('val')) {
          bg = '#' + srgb.getAttribute('val').toUpperCase();
        }
      }

      const objects = [];

      // 1. Extract Images (p:pic)
      const picNodes = Array.from(doc.getElementsByTagNameNS('*', 'pic'));
      for (const pic of picNodes) {
        const blip = pic.getElementsByTagNameNS('*', 'blip')[0];
        const rId = blip ? (blip.getAttribute('r:embed') || blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed')) : null;
        if (!rId || !relMap[rId]) continue;

        let mediaTarget = relMap[rId].replace(/^\.\.\//, 'ppt/');
        if (!mediaTarget.startsWith('ppt/')) mediaTarget = `ppt/slides/${mediaTarget}`;
        const mediaFile = zip.file(mediaTarget);
        if (!mediaFile) continue;

        const ext = mediaTarget.split('.').pop().toLowerCase();
        const mime = ext === 'png' ? 'image/png' : (ext === 'webp' ? 'image/webp' : 'image/jpeg');
        const b64 = await mediaFile.async('base64');
        const dataUrl = `data:${mime};base64,${b64}`;

        const xfrm = pic.getElementsByTagNameNS('*', 'xfrm')[0];
        const off = xfrm ? xfrm.getElementsByTagNameNS('*', 'off')[0] : null;
        const extNode = xfrm ? xfrm.getElementsByTagNameNS('*', 'ext')[0] : null;
        const x = off ? parseInt(off.getAttribute('x') || '0', 10) * scaleX : 80;
        const y = off ? parseInt(off.getAttribute('y') || '0', 10) * scaleY : 80;
        const w = extNode ? Math.max(40, parseInt(extNode.getAttribute('cx') || '0', 10) * scaleX) : 320;
        const h = extNode ? Math.max(40, parseInt(extNode.getAttribute('cy') || '0', 10) * scaleY) : 220;

        objects.push({
          type: 'image',
          version: '5.3.0',
          left: Math.round(x),
          top: Math.round(y),
          width: Math.round(w),
          height: Math.round(h),
          scaleX: 1,
          scaleY: 1,
          src: dataUrl
        });
      }

      // 2. Extract Shapes & Text Boxes (p:sp)
      const spNodes = Array.from(doc.getElementsByTagNameNS('*', 'sp'));
      for (const sp of spNodes) {
        const xfrm = sp.getElementsByTagNameNS('*', 'xfrm')[0];
        const off = xfrm ? xfrm.getElementsByTagNameNS('*', 'off')[0] : null;
        const extNode = xfrm ? xfrm.getElementsByTagNameNS('*', 'ext')[0] : null;

        const left = off ? Math.round(parseInt(off.getAttribute('x') || '0', 10) * scaleX) : 60;
        const top = off ? Math.round(parseInt(off.getAttribute('y') || '0', 10) * scaleY) : 60;
        const width = extNode ? Math.max(80, Math.round(parseInt(extNode.getAttribute('cx') || '0', 10) * scaleX)) : 780;
        const height = extNode ? Math.max(30, Math.round(parseInt(extNode.getAttribute('cy') || '0', 10) * scaleY)) : 80;
        const rotAttr = xfrm ? parseInt(xfrm.getAttribute('rot') || '0', 10) : 0;
        const angle = rotAttr ? Math.round(rotAttr / 60000) : 0;

        const spPr = sp.getElementsByTagNameNS('*', 'spPr')[0];
        if (spPr) {
          const solidFill = spPr.getElementsByTagNameNS('*', 'solidFill')[0];
          const fillClr = solidFill ? solidFill.getElementsByTagNameNS('*', 'srgbClr')[0] : null;
          const lnNode = spPr.getElementsByTagNameNS('*', 'ln')[0];
          const lnClr = lnNode ? lnNode.getElementsByTagNameNS('*', 'srgbClr')[0] : null;
          const prstGeom = spPr.getElementsByTagNameNS('*', 'prstGeom')[0];
          const prst = prstGeom ? String(prstGeom.getAttribute('prst') || 'rect') : 'rect';

          const fillHex = (fillClr && fillClr.getAttribute('val')) ? '#' + fillClr.getAttribute('val').toUpperCase() : null;
          const strokeHex = (lnClr && lnClr.getAttribute('val')) ? '#' + lnClr.getAttribute('val').toUpperCase() : null;
          const strokeW = strokeHex ? Math.max(1, Math.round((parseInt((lnNode && lnNode.getAttribute('w')) || '19050', 10)) / 9525)) : 0;

          if (fillHex || strokeHex) {
            if (prst === 'ellipse') {
              objects.push({
                type: 'ellipse',
                version: '5.3.0',
                left,
                top,
                rx: Math.max(10, Math.round(width / 2)),
                ry: Math.max(10, Math.round(height / 2)),
                fill: fillHex || 'transparent',
                stroke: strokeHex,
                strokeWidth: strokeW,
                angle
              });
            } else if (prst === 'triangle') {
              objects.push({
                type: 'triangle',
                version: '5.3.0',
                left,
                top,
                width,
                height,
                fill: fillHex || 'transparent',
                stroke: strokeHex,
                strokeWidth: strokeW,
                angle
              });
            } else {
              const isRound = prst === 'roundRect';
              objects.push(makeRectObj({
                left,
                top,
                width,
                height,
                fill: fillHex || 'transparent',
                stroke: strokeHex,
                strokeWidth: strokeW,
                rx: isRound ? 16 : 0,
                ry: isRound ? 16 : 0,
                angle
              }));
            }
          }
        }

        const txBody = sp.getElementsByTagNameNS('*', 'txBody')[0];
        if (!txBody) continue;
        const pNodes = Array.from(txBody.getElementsByTagNameNS('*', 'p'));
        const lines = [];
        let detectedSize = 22;
        let detectedBold = false;
        let detectedItalic = false;
        let detectedUnderline = false;
        let detectedFont = 'Calibri';
        let detectedColor = (bg === '#06142B' || bg === '#0C2144' || bg === '#000000') ? '#F5FAFF' : '#06142B';
        let detectedAlign = 'left';

        for (const p of pNodes) {
          const pPr = p.getElementsByTagNameNS('*', 'pPr')[0];
          if (pPr && pPr.getAttribute('algn')) {
            const algn = pPr.getAttribute('algn');
            if (algn === 'ctr') detectedAlign = 'center';
            else if (algn === 'r') detectedAlign = 'right';
          }
          const tNodes = Array.from(p.getElementsByTagNameNS('*', 't'));
          const lineStr = tNodes.map((t) => t.textContent || '').join('');
          lines.push(lineStr);

          const rPr = p.getElementsByTagNameNS('*', 'rPr')[0];
          if (rPr) {
            const sz = parseInt(rPr.getAttribute('sz') || '0', 10);
            if (sz > 0) detectedSize = Math.max(12, Math.min(72, Math.round((sz / 100) * 1.33)));
            if (rPr.getAttribute('b') === '1') detectedBold = true;
            if (rPr.getAttribute('i') === '1') detectedItalic = true;
            const uAttr = rPr.getAttribute('u');
            if (uAttr && uAttr !== 'none') detectedUnderline = true;

            const latin = rPr.getElementsByTagNameNS('*', 'latin')[0];
            if (latin && latin.getAttribute('typeface')) {
              detectedFont = normalizeSlideFontName(latin.getAttribute('typeface'));
            }
            const clr = rPr.getElementsByTagNameNS('*', 'srgbClr')[0];
            if (clr && clr.getAttribute('val')) {
              detectedColor = '#' + clr.getAttribute('val').toUpperCase();
            }
          }
        }

        const fullText = lines.join('\n').trim();
        if (fullText) {
          objects.push(makeTextObj({
            left,
            top,
            width,
            text: fullText,
            fontFamily: detectedFont,
            fontSize: detectedSize,
            fontWeight: detectedBold ? 'bold' : 'normal',
            fontStyle: detectedItalic ? 'italic' : 'normal',
            underline: detectedUnderline,
            fill: detectedColor,
            textAlign: detectedAlign
          }));
        }
      }

      importedSlides.push(createSlideFromSpec(bg, objects));
    }

    return importedSlides;
  }
  // =========================================================================
  // File Operations (Open .PPTX, Save / Save As .PPTX, Export / Share PDF)
  // =========================================================================

  async function openExternalPptx(fileMeta) {
    if (!fileMeta || !fileMeta.uri) return;
    global.MicahApp.showLoading('Opening .PPTX...', fileMeta.name || '', 15);
    try {
      const { meta, bytes } = await global.MicahBridge.file.readFileBytes(fileMeta.uri, (pct) => {
        global.MicahApp.updateLoading(`Reading ${fileMeta.name || 'presentation'}...`, pct);
      });

      global.MicahApp.updateLoading('Parsing slides & media...', 85);
      const parsedSlides = await importPptxBytes(bytes);

      slides = parsedSlides;
      activeSlideIndex = 0;
      currentFileUri = meta.uri || fileMeta.uri;
      currentCanWrite = Boolean(meta.canWrite);

      const titleEl = $('sl-doc-title');
      if (titleEl) titleEl.value = meta.name || fileMeta.name || 'Presentation.pptx';

      undoStack = [];
      redoStack = [];
      isDirty = false;

      await loadSlideIntoCanvas(0);
      pushUndoSnapshot();
      await regenerateAllMissingThumbs();
      setAutosaveBadge('Opened', 'var(--neon-lime)');
      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Opened ${meta.name || fileMeta.name} (${slides.length} slide(s))`, 'success');
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('PPTX open failed:', err);
      global.MicahApp.toast(err.message || 'Unable to open .pptx file', 'error', 4000);
    }
  }

  async function pickAndOpenPptx() {
    closeFileModal();
    try {
      const picked = await global.MicahBridge.file.openFilePicker([
        'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      ]);
      if (!picked || picked.cancelled) return;
      await openExternalPptx(picked);
    } catch (err) {
      global.MicahApp.toast(err.message || 'File picker failed', 'error');
    }
  }

  async function savePresentation(forceSaveAs = false) {
    closeFileModal();
    const titleEl = $('sl-doc-title');
    const desiredName = sanitizePptxName(titleEl ? titleEl.value : 'Untitled.pptx');
    const mimePptx = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

    try {
      let targetUri = (!forceSaveAs && currentFileUri && currentCanWrite) ? currentFileUri : '';
      let finalName = desiredName;

      if (!targetUri) {
        const created = await global.MicahBridge.file.createDocumentPicker(desiredName, mimePptx);
        if (!created || created.cancelled) return;
        targetUri = created.uri;
        finalName = created.name || desiredName;
      }

      global.MicahApp.showLoading('Generating .PPTX...', finalName, 25);
      const pptxBytes = await buildRealPptxBytes();
      global.MicahApp.updateLoading('Writing file...', 65);

      const saved = await global.MicahBridge.file.writeFileBytes(pptxBytes, {
        targetUri,
        fileName: finalName,
        mimeType: mimePptx,
        addToRecent: true,
        onProgress: (p) => global.MicahApp.updateLoading('Writing file...', p)
      });

      currentFileUri = saved.uri;
      currentCanWrite = true;
      if (titleEl && saved.name) titleEl.value = saved.name;
      isDirty = false;
      setAutosaveBadge('Saved', 'var(--neon-lime)');
      global.MicahApp.hideLoading();
      global.MicahApp.toast(`Saved ${saved.name || finalName}`, 'success');
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('PPTX save failed:', err);
      global.MicahApp.toast(err.message || 'Save failed', 'error', 4000);
    }
  }

  async function shareAsPptx() {
    closeFileModal();
    const fileName = sanitizePptxName($('sl-doc-title') ? $('sl-doc-title').value : 'Untitled.pptx');
    const mimePptx = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    try {
      global.MicahApp.showLoading('Building .PPTX for Share...', fileName);
      const bytes = await buildRealPptxBytes();
      await global.MicahBridge.file.shareBytes(bytes, { fileName, mimeType: mimePptx });
      global.MicahApp.hideLoading();
    } catch (err) {
      global.MicahApp.hideLoading();
      global.MicahApp.toast(err.message || 'Share failed', 'error');
    }
  }

  async function exportSlidesAsPdf(shareAfter = false) {
    closeFileModal();
    if (!slides.length) return;
    syncActiveSlideFromCanvas();

    const baseName = sanitizePptxName($('sl-doc-title') ? $('sl-doc-title').value : 'Presentation').replace(/\.pptx$/i, '');
    const pdfName = `${baseName}.pdf`;

    try {
      let targetUri = '';
      if (!shareAfter) {
        const created = await global.MicahBridge.file.createDocumentPicker(pdfName, 'application/pdf');
        if (!created || created.cancelled) return;
        targetUri = created.uri;
      }

      global.MicahApp.showLoading('Rendering Slides to PDF...', `0 / ${slides.length}`, 5);
      const slideImages = [];
      for (let i = 0; i < slides.length; i++) {
        global.MicahApp.updateLoading(
          `Rendering slide ${i + 1} / ${slides.length}`,
          Math.round(((i + 1) / slides.length) * 80)
        );
        slideImages.push(await renderSlideJsonToDataUrl(slides[i], 1440));
      }

      global.MicahApp.updateLoading('Assembling Multi-Page PDF...', 90);
      const res = await global.MicahBridge.pdf.createPdfFromImages(slideImages, targetUri, pdfName, 'FIT');
      global.MicahApp.hideLoading();

      global.MicahBridge.file.addRecentFile(res.uri, res.name, 'application/pdf', res.size || 0, 'pdf');

      if (shareAfter) {
        await global.MicahBridge.file.shareFile(res.uri, res.name, 'application/pdf');
      } else {
        global.MicahApp.toast(`Exported ${res.name} (${res.pageCount} slides)`, 'success');
      }
    } catch (err) {
      global.MicahApp.hideLoading();
      console.error('Slides PDF export failed:', err);
      global.MicahApp.toast(err.message || 'PDF export failed', 'error', 4000);
    }
  }

  async function loadTemplateDeckInteractive(templateId, askConfirm = true) {
    closeTemplatesModal();
    closeFileModal();
    if (askConfirm && isDirty) {
      const ok = await global.MicahApp.confirm({
        title: 'Load Template',
        message: 'Replace current presentation with this template?'
      });
      if (!ok) return;
    }

    currentFileUri = '';
    currentCanWrite = false;
    slides = buildTemplateDeck(templateId);
    activeSlideIndex = 0;
    undoStack = [];
    redoStack = [];
    isDirty = false;

    await loadSlideIntoCanvas(0);
    pushUndoSnapshot();
    await regenerateAllMissingThumbs();
    setAutosaveBadge('Ready', 'var(--neon-lime)');
  }

  async function restoreSlidesDraft(id) {
    try {
      const res = await global.MicahBridge.file.loadDraft('slides', id);
      if (!res || !res.exists || !res.content) return false;
      const parsed = JSON.parse(res.content);
      if (parsed.title && $('sl-doc-title')) $('sl-doc-title').value = parsed.title;
      currentFileUri = parsed.currentFileUri || '';
      if (Array.isArray(parsed.slides) && parsed.slides.length > 0) {
        slides = parsed.slides.map((s) => ({ ...s, thumb: '' }));
        activeSlideIndex = Math.min(parsed.activeSlideIndex || 0, slides.length - 1);
        await loadSlideIntoCanvas(activeSlideIndex);
        pushUndoSnapshot();
        await regenerateAllMissingThumbs();
        isDirty = false;
        setAutosaveBadge('Restored', 'var(--neon-lime)');
        return true;
      }
      return false;
    } catch (err) {
      console.warn('Could not restore Slides draft:', err);
      return false;
    }
  }

  function openTemplatesModal() {
    const m = $('sl-tpl-modal');
    if (m) m.classList.remove('hidden');
  }

  function closeTemplatesModal() {
    const m = $('sl-tpl-modal');
    if (m) m.classList.add('hidden');
  }

  function openFileModal() {
    const m = $('sl-file-modal');
    if (m) m.classList.remove('hidden');
  }

  function closeFileModal() {
    const m = $('sl-file-modal');
    if (m) m.classList.add('hidden');
  }

  // =========================================================================
  // UI Event Wiring & Studio Lifecycle
  // =========================================================================

  function wireUIEvents() {
    $('sl-btn-back').addEventListener('click', () => global.MicahApp.closeActiveModule(false));
    $('sl-doc-title').addEventListener('change', scheduleAutosave);
    $('sl-btn-undo').addEventListener('click', performUndo);
    $('sl-btn-redo').addEventListener('click', performRedo);
    $('sl-btn-present').addEventListener('click', openPresenterMode);
    $('sl-btn-file-menu').addEventListener('click', openFileModal);

    // Ribbon Tabs
    rootEl.querySelector('.sl-ribbon-tabs').addEventListener('click', (e) => {
      const tab = e.target.closest('.sl-tab[data-sl-tab]');
      if (!tab) return;
      const target = tab.getAttribute('data-sl-tab');
      rootEl.querySelectorAll('.sl-tab').forEach((t) => t.classList.toggle('active', t === tab));
      ['insert', 'style', 'slide'].forEach((name) => {
        const panel = $(`sl-panel-${name}`);
        if (panel) panel.classList.toggle('hidden', name !== target);
      });
    });

    // Tab 1: Insert
    $('sl-add-text').addEventListener('click', () => addTextBox(false));
    $('sl-add-heading').addEventListener('click', () => addTextBox(true));
    $('sl-add-image').addEventListener('click', addGalleryImage);
    $('sl-add-rect').addEventListener('click', () => addShape('rect'));
    $('sl-add-roundrect').addEventListener('click', () => addShape('roundrect'));
    $('sl-add-circle').addEventListener('click', () => addShape('circle'));
    $('sl-add-triangle').addEventListener('click', () => addShape('triangle'));
    $('sl-add-line').addEventListener('click', () => addShape('line'));
    $('sl-btn-templates').addEventListener('click', openTemplatesModal);

    // Tab 2: Style & Layer
    $('sl-prop-font').addEventListener('change', (e) => {
      applyFontToSelectedObject(e.target.value);
    });
    $('sl-prop-size').addEventListener('change', (e) => {
      mutateSelectedObject((o) => o.set('fontSize', parseInt(e.target.value, 10)), true);
    });
    $('sl-prop-bold').addEventListener('click', () => {
      mutateSelectedObject((o) => {
        const isBold = o.fontWeight === 'bold' || Number(o.fontWeight) >= 700;
        o.set('fontWeight', isBold ? 'normal' : 'bold');
      }, true);
    });
    $('sl-prop-italic').addEventListener('click', () => {
      mutateSelectedObject((o) => {
        o.set('fontStyle', o.fontStyle === 'italic' ? 'normal' : 'italic');
      }, true);
    });
    $('sl-prop-underline').addEventListener('click', () => {
      mutateSelectedObject((o) => o.set('underline', !o.underline), true);
    });
    $('sl-prop-fill').addEventListener('input', (e) => {
      const color = e.target.value;
      mutateSelectedObject((o) => {
        if (o.type === 'line') o.set('stroke', color);
        o.set('fill', color);
      }, false);
    });
    $('sl-prop-stroke').addEventListener('input', (e) => {
      const color = e.target.value;
      mutateSelectedObject((o) => {
        o.set('stroke', color);
        if (!o.strokeWidth) o.set('strokeWidth', 3);
      }, false);
    });
    $('sl-prop-nostroke').addEventListener('click', () => {
      mutateSelectedObject((o) => {
        o.set('stroke', null);
        o.set('strokeWidth', 0);
      }, false);
    });

    rootEl.querySelectorAll('.sl-btn[data-sl-align]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const align = btn.getAttribute('data-sl-align');
        mutateSelectedObject((o) => o.set('textAlign', align), true);
      });
    });

    $('sl-layer-front').addEventListener('click', () => {
      mutateSelectedObject((o) => canvas.bringForward(o), false);
    });
    $('sl-layer-back').addEventListener('click', () => {
      mutateSelectedObject((o) => canvas.sendBackwards(o), false);
    });
    $('sl-obj-dup').addEventListener('click', duplicateSelectedObject);
    $('sl-obj-del').addEventListener('click', deleteSelectedObject);

    // Tab 3: Slide & Theme
    $('sl-bg-color').addEventListener('input', (e) => setSlideBackground(e.target.value));
    rootEl.querySelectorAll('.sl-swatch[data-bg-preset]').forEach((btn) => {
      btn.addEventListener('click', () => setSlideBackground(btn.getAttribute('data-bg-preset')));
    });
    $('sl-slide-add').addEventListener('click', addNewSlide);
    $('sl-strip-add').addEventListener('click', addNewSlide);
    $('sl-slide-dup').addEventListener('click', duplicateCurrentSlide);
    $('sl-slide-prev').addEventListener('click', () => moveCurrentSlide(-1));
    $('sl-slide-next').addEventListener('click', () => moveCurrentSlide(1));
    $('sl-slide-del').addEventListener('click', deleteCurrentSlide);

    // Filmstrip click
    $('sl-thumbs-strip').addEventListener('click', (e) => {
      const card = e.target.closest('.sl-thumb-card[data-sl-idx]');
      if (!card) return;
      switchToSlide(Number(card.getAttribute('data-sl-idx')));
    });

    // Presenter Overlay Controls & Touch Swipe
    $('sl-pres-prev').addEventListener('click', () => stepPresenter(-1));
    $('sl-pres-next').addEventListener('click', () => stepPresenter(1));
    $('sl-pres-exit').addEventListener('click', closePresenterMode);

    const presStage = $('sl-pres-stage');
    presStage.addEventListener('touchstart', (e) => {
      if (e.touches && e.touches.length > 0) presTouchStartX = e.touches[0].clientX;
    }, { passive: true });
    presStage.addEventListener('touchend', (e) => {
      if (!e.changedTouches || e.changedTouches.length === 0) return;
      const dx = e.changedTouches[0].clientX - presTouchStartX;
      if (Math.abs(dx) > 45) {
        stepPresenter(dx < 0 ? 1 : -1);
      }
    }, { passive: true });
    presStage.addEventListener('click', (e) => {
      const rect = presStage.getBoundingClientRect();
      const relX = (e.clientX - rect.left) / Math.max(1, rect.width);
      stepPresenter(relX < 0.35 ? -1 : 1);
    });

    // Templates Modal
    $('sl-tpl-close').addEventListener('click', closeTemplatesModal);
    $('sl-tpl-modal').addEventListener('click', (e) => {
      if (e.target === $('sl-tpl-modal')) closeTemplatesModal();
    });
    rootEl.querySelectorAll('.sl-tpl-item[data-sl-tpl]').forEach((btn) => {
      btn.addEventListener('click', () => {
        loadTemplateDeckInteractive(btn.getAttribute('data-sl-tpl'), true);
      });
    });

    // File Actions Modal
    $('sl-file-close').addEventListener('click', closeFileModal);
    $('sl-file-modal').addEventListener('click', (e) => {
      if (e.target === $('sl-file-modal')) closeFileModal();
    });
    $('sl-act-new').addEventListener('click', () => loadTemplateDeckInteractive('blank', true));
    $('sl-act-open').addEventListener('click', pickAndOpenPptx);
    $('sl-act-save').addEventListener('click', () => savePresentation(false));
    $('sl-act-saveas').addEventListener('click', () => savePresentation(true));
    $('sl-act-export-pdf').addEventListener('click', () => exportSlidesAsPdf(false));
    $('sl-act-share-pdf').addEventListener('click', () => exportSlidesAsPdf(true));
    $('sl-act-share-pptx').addEventListener('click', shareAsPptx);
  }

  global.MicahApp.registerModule('slides', {
    async mount(containerEl, options = {}) {
      rootEl = containerEl;
      slides = [];
      activeSlideIndex = 0;
      currentFileUri = '';
      currentCanWrite = false;
      draftId = options.resumeDraftId || 'slides_active';
      isDirty = false;
      undoStack = [];
      redoStack = [];
      presenterOpen = false;

      injectSlideOfficeFontsOnce();
      populateSlideFontDropdown();

      if (global.MicahI18n) {
        global.MicahI18n.applyToDOM(rootEl);
      }

      initFabricCanvas();
      wireUIEvents();

      resizeHandler = () => resizeCanvasToStage();
      global.addEventListener('resize', resizeHandler);

      if (options.openFile) {
        await loadTemplateDeckInteractive('blank', false);
        await openExternalPptx(options.openFile);
      } else if (options.resumeDraftId) {
        const ok = await restoreSlidesDraft(options.resumeDraftId);
        if (!ok) await loadTemplateDeckInteractive('blank', false);
      } else if (options.templateId) {
        await loadTemplateDeckInteractive(options.templateId, false);
      } else {
        await loadTemplateDeckInteractive('blank', false);
      }
    },

    async unmount() {
      if (autosaveTimer) {
        clearTimeout(autosaveTimer);
        autosaveTimer = null;
      }
      if (thumbTimer) {
        clearTimeout(thumbTimer);
        thumbTimer = null;
      }
      if (resizeHandler) {
        global.removeEventListener('resize', resizeHandler);
        resizeHandler = null;
      }
      if (isDirty) {
        await persistDraftNow();
      }
      if (canvas) {
        canvas.dispose();
        canvas = null;
      }
      rootEl = null;
    },

    onAppPause() {
      if (isDirty) persistDraftNow();
    },

    hasUnsavedChanges() {
      return isDirty;
    },

    onBack() {
      if (presenterOpen) {
        closePresenterMode();
        return true;
      }
      const tplModal = $('sl-tpl-modal');
      if (tplModal && !tplModal.classList.contains('hidden')) {
        closeTemplatesModal();
        return true;
      }
      const fileModal = $('sl-file-modal');
      if (fileModal && !fileModal.classList.contains('hidden')) {
        closeFileModal();
        return true;
      }
      return false;
    }
  });
})(window);

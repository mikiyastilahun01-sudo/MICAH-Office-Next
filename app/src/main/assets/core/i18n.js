/**
 * MICAH Office Next — Bilingual i18n Engine (English Primary / Amharic Secondary)
 * Persists language selection via Native SharedPreferences with localStorage fallback.
 */
(function (global) {
  'use strict';

  const DICT = {
    en: {
      'app.offlineBadge': '100% Offline Suite',
      'home.heroTitle': 'Create, Edit & Scan Anywhere',
      'home.heroDesc': 'Zero-limit offline Word, Excel, Slides, ML Kit Scanner & 1,000+ page PDF Reader.',
      'home.openFile': 'Open File',
      'home.quickScan': 'Quick Scan',
      'home.studios': 'Office Studios',
      'home.templates': 'Quick Templates',
      'home.drafts': 'Recovered Auto-Drafts',
      'home.recent': 'Recent Files',
      'home.clearHistory': 'Clear',
      'home.searchPlaceholder': 'Search recent files...',
      'home.noRecent': 'No recent files yet. Open a document or launch a studio above.',
      'home.noMatch': 'No files match your search.',
      'home.confirmClearRecent': 'Clear all recent file history?',
      'home.draftResume': 'Tap to resume auto-saved draft',
      'home.confirmDeleteDraft': 'Delete this auto-saved draft?',
      'studio.word.title': 'Word Studio',
      'studio.word.sub': 'DOCX Editor & Export',
      'studio.excel.title': 'Excel Studio',
      'studio.excel.sub': '400+ Formulas & XLSX',
      'studio.slides.title': 'Slides Studio',
      'studio.slides.sub': 'PPTX Canvas & Present',
      'studio.scan.title': 'Scan Studio',
      'studio.scan.sub': 'ML Kit Scan & OCR',
      'studio.pdf.title': 'Universal PDF Reader & Tools',
      'studio.pdf.sub': 'Fast 1,000+ page / 100MB+ Native Renderer, Print & PDF-to-Word OCR',
      'filter.all': 'All',
      'diag.title': 'Diagnostics & Error Logger',
      'diag.refresh': 'Refresh',
      'diag.copy': 'Copy',
      'diag.clear': 'Clear',
      'diag.copied': 'Diagnostic logs copied to clipboard',
      'common.ok': 'OK',
      'common.cancel': 'Cancel',
      'common.save': 'Save',
      'common.saveAs': 'Save As',
      'common.open': 'Open',
      'common.share': 'Share',
      'common.export': 'Export',
      'common.print': 'Print / PDF',
      'common.close': 'Close',
      'common.delete': 'Delete',
      'common.rename': 'Rename',
      'common.loading': 'Loading...',
      'common.saved': 'Saved successfully',
      'common.unsavedTitle': 'Unsaved Changes',
      'common.unsavedMessage': 'Leave this studio? Your latest work is auto-saved as a local draft.',
      'common.moduleNotReady': 'Studio module "{name}" is not installed yet.',
      'tpl.blankDoc': 'Blank Document',
      'tpl.blankDocDesc': 'Clean DOCX page',
      'tpl.resume': 'Pro Resume / CV',
      'tpl.resumeDesc': 'Modern job layout',
      'tpl.report': 'Project Report',
      'tpl.reportDesc': 'Title, sections & table',
      'tpl.budget': 'Monthly Budget',
      'tpl.budgetDesc': 'Live SUM & IF formulas',
      'tpl.gradebook': 'Grade & Stats Sheet',
      'tpl.gradebookDesc': 'AVERAGE, MAX, MIN',
      'tpl.pitchDeck': 'Pitch Deck',
      'tpl.pitchDeckDesc': '4 pro navy/cyan slides'
    },
    am: {
      'app.offlineBadge': '100% ያለ ኢንተርኔት የሚሠራ',
      'home.heroTitle': 'በየትኛውም ቦታ ይፍጠሩ፣ ያርሙ እና ስካን ያድርጉ',
      'home.heroDesc': 'ያለ ገደብ የሚሠራ Word፣ Excel፣ Slides፣ ML Kit ስካነር እና 1,000+ ገጽ PDF አንባቢ።',
      'home.openFile': 'ፋይል ክፈት',
      'home.quickScan': 'ፈጣን ስካን',
      'home.studios': 'የኦፊስ ስቱዲዮዎች',
      'home.templates': 'ፈጣን ቅጾች (Templates)',
      'home.drafts': 'በራሱ የተቀመጡ ረቂቆች',
      'home.recent': 'በቅርቡ የተከፈቱ ፋይሎች',
      'home.clearHistory': 'አጽዳ',
      'home.searchPlaceholder': 'ፋይሎችን ይፈልጉ...',
      'home.noRecent': 'እስካሁን የተከፈተ ፋይል የለም። ፋይል ይክፈቱ ወይም ከላይ ካሉት ስቱዲዮዎች አንዱን ይጀምሩ።',
      'home.noMatch': 'ከፍለጋዎ ጋር የሚዛመድ ፋይል አልተገኘም።',
      'home.confirmClearRecent': 'የቅርብ ጊዜ ፋይሎች ዝርዝር በሙሉ ይጽዳ?',
      'home.draftResume': 'ረቂቁን ለመቀጠል ይንኩ',
      'home.confirmDeleteDraft': 'ይህን የተቀመጠ ረቂቅ መሰረዝ ይፈልጋሉ?',
      'studio.word.title': 'Word ስቱዲዮ',
      'studio.word.sub': 'DOCX አርታዒ እና መላኪያ',
      'studio.excel.title': 'Excel ስቱዲዮ',
      'studio.excel.sub': '400+ ፎርሙላዎች እና XLSX',
      'studio.slides.title': 'Slides ስቱዲዮ',
      'studio.slides.sub': 'PPTX ዲዛይን እና ማቅረቢያ',
      'studio.scan.title': 'Scan ስቱዲዮ',
      'studio.scan.sub': 'ML Kit ስካን እና OCR',
      'studio.pdf.title': 'ሁለገብ PDF አንባቢ እና መሣሪያዎች',
      'studio.pdf.sub': 'ፈጣን 1,000+ ገጽ / 100MB+ አንባቢ፣ ፕሪንት እና PDF-ወደ-Word OCR',
      'filter.all': 'ሁሉም',
      'diag.title': 'የስህተት መመርመሪያ (Diagnostics)',
      'diag.refresh': 'አድስ',
      'diag.copy': 'ቅዳ',
      'diag.clear': 'አጽዳ',
      'diag.copied': 'የስህተት ዝርዝር ወደ Clipboard ተቀድቷል',
      'common.ok': 'እሺ',
      'common.cancel': 'ተው',
      'common.save': 'አስቀምጥ',
      'common.saveAs': 'በአዲስ ስም አስቀምጥ',
      'common.open': 'ክፈት',
      'common.share': 'አጋራ',
      'common.export': 'ላክ (Export)',
      'common.print': 'ፕሪንት / PDF',
      'common.close': 'ዝጋ',
      'common.delete': 'ሰርዝ',
      'common.rename': 'ስም ቀይር',
      'common.loading': 'በመጫን ላይ...',
      'common.saved': 'በተሳካ ሁኔታ ተቀምጧል',
      'common.unsavedTitle': 'ያልተቀመጠ ለውጥ',
      'common.unsavedMessage': 'ከዚህ ስቱዲዮ መውጣት ይፈልጋሉ? የመጨረሻ ሥራዎ በራሱ እንደ ረቂቅ ተቀምጧል።',
      'common.moduleNotReady': 'የ"{name}" ስቱዲዮ ገና አልተጫነም።',
      'tpl.blankDoc': 'ባዶ ሰነድ',
      'tpl.blankDocDesc': 'ንጹህ የDOCX ገጽ',
      'tpl.resume': 'ፕሮፌሽናል CV',
      'tpl.resumeDesc': 'ዘመናዊ የሥራ ማመልከቻ',
      'tpl.report': 'የፕሮጀክት ሪፖርት',
      'tpl.reportDesc': 'ርዕስ፣ ክፍሎች እና ሠንጠረዥ',
      'tpl.budget': 'ወርሃዊ በጀት',
      'tpl.budgetDesc': 'ቀጥታ SUM እና IF ፎርሙላ',
      'tpl.gradebook': 'የውጤት እና ስታቲስቲክስ ሠንጠረዥ',
      'tpl.gradebookDesc': 'AVERAGE, MAX, MIN',
      'tpl.pitchDeck': 'የማቅረቢያ ስላይድ',
      'tpl.pitchDeckDesc': '4 ዝግጁ ስላይዶች'
    }
  };

  let currentLang = 'en';
  const listeners = new Set();

  function loadSavedLang() {
    try {
      if (global.MicahFileBridge && typeof global.MicahFileBridge.getPreference === 'function') {
        const pref = global.MicahFileBridge.getPreference('lang', 'en');
        if (pref === 'am' || pref === 'en') {
          currentLang = pref;
          return;
        }
      }
      const ls = global.localStorage ? global.localStorage.getItem('micah_lang') : null;
      if (ls === 'am' || ls === 'en') {
        currentLang = ls;
      }
    } catch (_) {
      currentLang = 'en';
    }
  }

  function saveLang(lang) {
    try {
      if (global.MicahFileBridge && typeof global.MicahFileBridge.setPreference === 'function') {
        global.MicahFileBridge.setPreference('lang', lang);
      }
      if (global.localStorage) {
        global.localStorage.setItem('micah_lang', lang);
      }
    } catch (_) {
      // Ignore storage errors
    }
  }

  function t(key, params) {
    const langPack = DICT[currentLang] || DICT.en;
    let text = langPack[key] !== undefined ? langPack[key] : (DICT.en[key] !== undefined ? DICT.en[key] : key);
    if (params && typeof params === 'object') {
      Object.keys(params).forEach((k) => {
        text = text.replace(new RegExp(`\\{${k}\\}`, 'g'), String(params[k]));
      });
    }
    return text;
  }

  function applyToDOM(root) {
    const scope = root || document;
    scope.querySelectorAll('[data-i18n]').forEach((el) => {
      const key = el.getAttribute('data-i18n');
      if (key) el.textContent = t(key);
    });
    scope.querySelectorAll('[data-i18n-placeholder]').forEach((el) => {
      const key = el.getAttribute('data-i18n-placeholder');
      if (key) el.setAttribute('placeholder', t(key));
    });
    scope.querySelectorAll('[data-i18n-title]').forEach((el) => {
      const key = el.getAttribute('data-i18n-title');
      if (key) el.setAttribute('title', t(key));
    });

    const langLabel = document.getElementById('lang-label');
    if (langLabel) {
      langLabel.textContent = currentLang === 'en' ? 'አማርኛ' : 'English';
    }
    document.documentElement.lang = currentLang;
  }

  function setLang(lang) {
    const next = lang === 'am' ? 'am' : 'en';
    currentLang = next;
    saveLang(next);
    applyToDOM(document);
    listeners.forEach((fn) => {
      try {
        fn(currentLang);
      } catch (err) {
        console.error('i18n listener error:', err);
      }
    });
  }

  function toggleLang() {
    setLang(currentLang === 'en' ? 'am' : 'en');
  }

  function extendDictionary(enMap, amMap) {
    if (enMap && typeof enMap === 'object') Object.assign(DICT.en, enMap);
    if (amMap && typeof amMap === 'object') Object.assign(DICT.am, amMap);
  }

  loadSavedLang();

  document.addEventListener('DOMContentLoaded', () => {
    applyToDOM(document);
    const btn = document.getElementById('btn-lang-toggle');
    if (btn) {
      btn.addEventListener('click', toggleLang);
    }
  });

  global.MicahI18n = {
    getLang: () => currentLang,
    setLang,
    toggleLang,
    t,
    applyToDOM,
    extendDictionary,
    onChange: (fn) => {
      if (typeof fn === 'function') listeners.add(fn);
      return () => listeners.delete(fn);
    }
  };
})(window);

/**
 * MICAH Office Next — Word Studio OOXML (.DOCX) Serializer Module
 * Converts Quill DOM + pagination/section metadata into MS Word-compliant OOXML
 * via docx.js (v8.5.0), preserving Multi-Section Breaks, Page Breaks, per-section
 * Headers/Footers & Page Numbers, Columns, Page Borders, Watermarks, Footnotes,
 * Table Style Presets, Images, Hyperlinks, and exact Office Font mappings.
 */
(function (global) {
  'use strict';

  const ELEMENT_NODE = 1;
  const TEXT_NODE = 3;

  const PAGE_SIZES_TWIPS = {
    a4: { w: 11906, h: 16838 },
    letter: { w: 12240, h: 15840 },
    legal: { w: 12240, h: 20160 }
  };

  const MARGIN_TWIPS = {
    narrow: 720,
    normal: 1440,
    wide: 2160
  };

  const DEFAULT_TABLE_PRESETS = {
    blue: { headerFill: 'E8F3FF', headerText: '0C2144', stripeFill: 'F8FAFC', borderColor: '94A3B8' },
    navy: { headerFill: '0C2144', headerText: 'F5FAFF', stripeFill: 'F1F5F9', borderColor: '475569' },
    emerald: { headerFill: 'DCFCE7', headerText: '064E3B', stripeFill: 'F0FDF4', borderColor: '86EFAC' },
    minimal: { headerFill: 'F3F4F6', headerText: '111827', stripeFill: '', borderColor: '64748B' }
  };

  function getAttr(el, name) {
    return (el && typeof el.getAttribute === 'function') ? el.getAttribute(name) : null;
  }

  function cssColorToHex(colorStr) {
    if (!colorStr) return undefined;
    const s = String(colorStr).trim();
    if (s.startsWith('#')) {
      const hex = s.slice(1);
      if (hex.length === 3) return hex.split('').map((c) => c + c).join('').toUpperCase();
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
    const fontsMod = global.MicahWordModules && global.MicahWordModules.fonts;
    if (fontsMod && typeof fontsMod.mapFontNameForDocx === 'function') {
      return fontsMod.mapFontNameForDocx(el, text);
    }
    if (/[\u1200-\u137F\u1380-\u139F\u2D80-\u2DDF]/.test(text || '')) {
      return 'Noto Sans Ethiopic';
    }
    return 'Calibri';
  }

  /**
   * Splits a flat list of editor child nodes into discrete OOXML sections
   * whenever a Section Break (<div data-break="section">) is encountered.
   */
  function splitNodesIntoSections(nodesList, baseLayout, baseHeaderFooter) {
    const baseLay = {
      size: 'a4',
      orient: 'portrait',
      margin: 'normal',
      spacing: '1.5',
      cols: 1,
      tableStyle: 'blue',
      pageBorder: 'none',
      pageColor: '',
      watermark: '',
      ...(baseLayout || {})
    };
    const baseHf = {
      headerText: '',
      footerText: '',
      align: 'center',
      showPageNum: false,
      pageNumPos: 'footer',
      pageNumFmt: 'page_of',
      ...(baseHeaderFooter || {})
    };

    const sections = [{
      index: 0,
      layout: { ...baseLay },
      headerFooter: { ...baseHf },
      nodes: []
    }];

    const items = Array.from(nodesList || []);
    for (let i = 0; i < items.length; i++) {
      const node = items[i];
      if (!node) continue;

      if (node.nodeType === ELEMENT_NODE && getAttr(node, 'data-break') === 'section') {
        const nextOrient = getAttr(node, 'data-orient') === 'landscape' ? 'landscape' : 'portrait';
        const nextCols = Number(getAttr(node, 'data-cols') || baseLay.cols || 1) === 2 ? 2 : 1;
        const secHdr = getAttr(node, 'data-header');
        const secFtr = getAttr(node, 'data-footer');

        sections.push({
          index: sections.length,
          layout: {
            ...baseLay,
            orient: nextOrient,
            cols: nextCols
          },
          headerFooter: {
            ...baseHf,
            headerText: secHdr ? secHdr : baseHf.headerText,
            footerText: secFtr ? secFtr : baseHf.footerText
          },
          nodes: []
        });
        continue;
      }

      sections[sections.length - 1].nodes.push(node);
    }

    return sections;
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
  function extractInlineRuns(node, inherited, docx, outRuns, footnoteTracker) {
    if (!node) return;

    if (node.nodeType === TEXT_NODE) {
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
      if (inherited.underline) runOpts.underline = { type: docx.UnderlineType.SINGLE };
      if (inherited.color) runOpts.color = inherited.color;
      if (inherited.sizeHalfPt) runOpts.size = inherited.sizeHalfPt;
      if (inherited.bgHex) runOpts.shading = { type: docx.ShadingType.CLEAR, fill: inherited.bgHex };

      const run = new docx.TextRun(runOpts);
      if (inherited.link && docx.ExternalHyperlink) {
        outRuns.push(new docx.ExternalHyperlink({ children: [run], link: inherited.link }));
      } else {
        outRuns.push(run);
      }
      return;
    }

    if (node.nodeType !== ELEMENT_NODE) return;
    const tag = String(node.tagName || '').toUpperCase();

    if (tag === 'BR') {
      outRuns.push(new docx.TextRun({ break: 1 }));
      return;
    }

    // Inline Footnote Reference (<sup data-footnote-id="..." data-footnote-text="...">)
    const fnText = getAttr(node, 'data-footnote-text');
    if (fnText !== null) {
      const fnId = footnoteTracker.nextId++;
      footnoteTracker.map[fnId] = {
        children: [
          new docx.Paragraph({
            children: [
              new docx.TextRun({
                text: fnText,
                font: mapFontName(node, fnText),
                size: 18
              })
            ]
          })
        ]
      };
      if (typeof docx.FootnoteReferenceRun === 'function') {
        outRuns.push(new docx.FootnoteReferenceRun(fnId));
      } else {
        outRuns.push(new docx.TextRun({ text: `[${fnId}]`, superScript: true, size: 16, color: '168BFF' }));
      }
      return;
    }

    if (tag === 'IMG') {
      const src = getAttr(node, 'src') || '';
      if (src.startsWith('data:image') && global.MicahBridge && global.MicahBridge.utils) {
        try {
          const bytes = global.MicahBridge.utils.base64ToUint8Array(src);
          const natW = node.naturalWidth || node.width || 480;
          const natH = node.naturalHeight || node.height || 320;
          const scale = natW > 500 ? 500 / natW : 1;
          outRuns.push(new docx.ImageRun({
            data: bytes,
            transformation: {
              width: Math.max(40, Math.round(natW * scale)),
              height: Math.max(40, Math.round(natH * scale))
            }
          }));
        } catch (err) {
          console.warn('Skipped image in OOXML export:', err);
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
    if (tag === 'A' && getAttr(node, 'href')) {
      next.link = getAttr(node, 'href');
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
        if (px > 0) next.sizeHalfPt = Math.round(px * 1.5);
      }
    }

    const children = node.childNodes || [];
    for (let i = 0; i < children.length; i++) {
      extractInlineRuns(children[i], next, docx, outRuns, footnoteTracker);
    }
  }

  function buildParagraphFromElement(el, docx, layout, footnoteTracker, extraOpts = {}) {
    const runs = [];
    extractInlineRuns(el, {}, docx, runs, footnoteTracker);
    if (runs.length === 0) runs.push(new docx.TextRun(''));

    const lineMult = parseFloat((layout && layout.spacing) || '1.5') || 1.5;
    const indentLvl = resolveIndentLevel(el);
    const pOpts = {
      children: runs,
      alignment: resolveAlignment(el, docx),
      spacing: { after: 120, line: Math.round(lineMult * 240) },
      ...extraOpts
    };
    if (indentLvl > 0 && !pOpts.bullet && !pOpts.numbering) {
      pOpts.indent = { left: indentLvl * 720 };
    }
    return new docx.Paragraph(pOpts);
  }

  function buildTableFromElement(tableEl, docx, layout, tablePresets, footnoteTracker) {
    const trNodes = Array.from(tableEl.querySelectorAll('tr'));
    if (trNodes.length === 0) return null;

    const presets = tablePresets || DEFAULT_TABLE_PRESETS;
    const preset = presets[(layout && layout.tableStyle) || 'blue'] || presets.blue || DEFAULT_TABLE_PRESETS.blue;
    const borderSpec = { style: docx.BorderStyle.SINGLE, size: 4, color: preset.borderColor };
    const cellBorders = { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec };

    const rows = trNodes.map((tr, rIdx) => {
      const cellNodes = Array.from(tr.querySelectorAll('td, th'));
      const colCount = Math.max(1, cellNodes.length);
      const cellPct = Math.floor(100 / colCount);

      const cells = cellNodes.map((cellEl) => {
        const inherited = rIdx === 0 ? { bold: true, color: preset.headerText } : {};
        const runs = [];
        extractInlineRuns(cellEl, inherited, docx, runs, footnoteTracker);
        if (runs.length === 0) runs.push(new docx.TextRun(''));

        const cellOpts = {
          width: { size: cellPct, type: docx.WidthType.PERCENTAGE },
          borders: cellBorders,
          margins: { top: 80, bottom: 80, left: 110, right: 110 },
          children: [new docx.Paragraph({ children: runs })]
        };
        if (rIdx === 0 && preset.headerFill) {
          cellOpts.shading = { type: docx.ShadingType.CLEAR, fill: preset.headerFill };
        } else if (rIdx > 0 && rIdx % 2 === 1 && preset.stripeFill) {
          cellOpts.shading = { type: docx.ShadingType.CLEAR, fill: preset.stripeFill };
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
  function buildHeaderOrFooter(docx, hf, layout, isHeader) {
    const text = String(isHeader ? (hf.headerText || '') : (hf.footerText || '')).trim();
    const includePg = Boolean(hf.showPageNum)
      && ((isHeader && hf.pageNumPos === 'header') || (!isHeader && hf.pageNumPos !== 'header'));
    const watermark = isHeader ? String((layout && layout.watermark) || '').trim() : '';

    if (!text && !includePg && !watermark) return null;

    const children = [];
    const alignMap = {
      left: docx.AlignmentType.LEFT,
      center: docx.AlignmentType.CENTER,
      right: docx.AlignmentType.RIGHT
    };

    if (text || includePg) {
      const runs = [];
      const baseStyle = {
        font: /[\u1200-\u137F\u1380-\u139F\u2D80-\u2DDF]/.test(text) ? 'Noto Sans Ethiopic' : 'Calibri',
        size: 18,
        color: '64748B'
      };

      if (text) {
        runs.push(new docx.TextRun({ ...baseStyle, text: includePg ? `${text}   |   ` : text }));
      }

      if (includePg && docx.PageNumber) {
        const pgChildren = [];
        if (hf.pageNumFmt === 'num_only') {
          pgChildren.push(docx.PageNumber.CURRENT);
        } else if (hf.pageNumFmt === 'page_x') {
          pgChildren.push('Page ', docx.PageNumber.CURRENT);
        } else {
          pgChildren.push('Page ', docx.PageNumber.CURRENT, ' of ', docx.PageNumber.TOTAL_PAGES);
        }
        runs.push(new docx.TextRun({ ...baseStyle, children: pgChildren }));
      }

      children.push(new docx.Paragraph({
        alignment: alignMap[hf.align] || docx.AlignmentType.CENTER,
        children: runs
      }));
    }

    if (watermark) {
      children.push(new docx.Paragraph({
        alignment: docx.AlignmentType.CENTER,
        spacing: { before: 40, after: 40 },
        children: [
          new docx.TextRun({
            text: watermark.toUpperCase(),
            bold: true,
            size: 32,
            color: 'CBD5E1',
            font: /[\u1200-\u137F\u1380-\u139F\u2D80-\u2DDF]/.test(watermark) ? 'Noto Sans Ethiopic' : 'Calibri'
          })
        ]
      }));
    }

    if (isHeader && docx.Header) return new docx.Header({ children });
    if (!isHeader && docx.Footer) return new docx.Footer({ children });
    return null;
  }

  function buildPageBorders(docx, borderKind) {
    if (!borderKind || borderKind === 'none' || !docx.BorderStyle) return undefined;
    let spec;
    if (borderKind === 'double') {
      spec = { style: docx.BorderStyle.DOUBLE, size: 12, space: 24, color: '0C2144' };
    } else if (borderKind === 'accent') {
      spec = { style: docx.BorderStyle.SINGLE, size: 18, space: 24, color: '168BFF' };
    } else {
      spec = { style: docx.BorderStyle.SINGLE, size: 8, space: 24, color: '475569' };
    }
    return {
      pageBorderTop: spec,
      pageBorderBottom: spec,
      pageBorderLeft: spec,
      pageBorderRight: spec
    };
  }

  function convertNodesToDocxChildren(nodes, docx, layout, tablePresets, footnoteTracker) {
    const children = [];

    for (let i = 0; i < nodes.length; i++) {
      const node = nodes[i];
      if (!node) continue;

      if (node.nodeType === TEXT_NODE) {
        if (node.nodeValue && node.nodeValue.trim()) {
          children.push(new docx.Paragraph({ children: [new docx.TextRun(node.nodeValue)] }));
        }
        continue;
      }
      if (node.nodeType !== ELEMENT_NODE) continue;

      const breakType = getAttr(node, 'data-break');
      if (breakType === 'page') {
        if (typeof docx.PageBreak === 'function') {
          children.push(new docx.Paragraph({ children: [new docx.PageBreak()] }));
        } else {
          children.push(new docx.Paragraph({ pageBreakBefore: true, children: [new docx.TextRun('')] }));
        }
        continue;
      }

      const tag = String(node.tagName || '').toUpperCase();

      if (tag === 'H1') {
        children.push(buildParagraphFromElement(node, docx, layout, footnoteTracker, {
          heading: docx.HeadingLevel.HEADING_1
        }));
      } else if (tag === 'H2') {
        children.push(buildParagraphFromElement(node, docx, layout, footnoteTracker, {
          heading: docx.HeadingLevel.HEADING_2
        }));
      } else if (tag === 'H3') {
        children.push(buildParagraphFromElement(node, docx, layout, footnoteTracker, {
          heading: docx.HeadingLevel.HEADING_3
        }));
      } else if (tag === 'HR') {
        children.push(new docx.Paragraph({
          border: { bottom: { color: 'CBD5E1', space: 1, style: docx.BorderStyle.SINGLE, size: 6 } },
          children: [new docx.TextRun('')]
        }));
      } else if (tag === 'BLOCKQUOTE') {
        children.push(buildParagraphFromElement(node, docx, layout, footnoteTracker, {
          indent: { left: 720 },
          border: { left: { color: '168BFF', space: 8, style: docx.BorderStyle.SINGLE, size: 18 } }
        }));
      } else if (tag === 'TABLE') {
        const tbl = buildTableFromElement(node, docx, layout, tablePresets, footnoteTracker);
        if (tbl) children.push(tbl);
      } else if (tag === 'UL' || tag === 'OL') {
        const items = Array.from(node.querySelectorAll(':scope > li'));
        items.forEach((li) => {
          const dataList = getAttr(li, 'data-list') || (tag === 'OL' ? 'ordered' : 'bullet');
          const lvl = Math.min(4, resolveIndentLevel(li));
          if (dataList === 'ordered') {
            children.push(buildParagraphFromElement(li, docx, layout, footnoteTracker, {
              numbering: { reference: 'micah-ordered', level: lvl }
            }));
          } else if (dataList === 'checked' || dataList === 'unchecked') {
            const prefix = dataList === 'checked' ? '☑ ' : '☐ ';
            const runs = [new docx.TextRun({ text: prefix, font: 'Noto Sans Ethiopic' })];
            extractInlineRuns(li, {}, docx, runs, footnoteTracker);
            children.push(new docx.Paragraph({
              children: runs,
              indent: { left: (lvl + 1) * 360 },
              spacing: { after: 80 }
            }));
          } else {
            children.push(buildParagraphFromElement(li, docx, layout, footnoteTracker, {
              bullet: { level: lvl }
            }));
          }
        });
      } else {
        children.push(buildParagraphFromElement(node, docx, layout, footnoteTracker));
      }
    }

    if (children.length === 0) {
      children.push(new docx.Paragraph({ children: [new docx.TextRun('')] }));
    }
    return children;
  }

  async function buildDocxBytes({ editorRoot, layoutState, headerFooterState, tablePresets, docx }) {
    const engine = docx || global.docx;
    if (!engine || !engine.Document || !engine.Packer) {
      throw new Error('docx.js engine is not loaded');
    }

    const footnoteTracker = { nextId: 1, map: {} };
    const rawSections = splitNodesIntoSections(
      editorRoot ? editorRoot.childNodes : [],
      layoutState,
      headerFooterState
    );

    const docxSections = rawSections.map((sec, sIdx) => {
      const dim = PAGE_SIZES_TWIPS[sec.layout.size] || PAGE_SIZES_TWIPS.a4;
      const isLand = sec.layout.orient === 'landscape';
      const marginTwips = MARGIN_TWIPS[sec.layout.margin] || MARGIN_TWIPS.normal;
      const pageProps = {
        size: {
          width: isLand ? dim.h : dim.w,
          height: isLand ? dim.w : dim.h,
          orientation: isLand ? engine.PageOrientation.LANDSCAPE : engine.PageOrientation.PORTRAIT
        },
        margin: { top: marginTwips, right: marginTwips, bottom: marginTwips, left: marginTwips }
      };

      const borders = buildPageBorders(engine, sec.layout.pageBorder);
      if (borders) pageProps.borders = borders;

      const props = { page: pageProps };
      if (sIdx > 0 && engine.SectionType) {
        props.type = engine.SectionType.NEXT_PAGE;
      }
      if (Number(sec.layout.cols) === 2) {
        props.column = { count: 2, space: 720, separate: false };
      }

      const sectionObj = {
        properties: props,
        children: convertNodesToDocxChildren(sec.nodes, engine, sec.layout, tablePresets, footnoteTracker)
      };

      const hdr = buildHeaderOrFooter(engine, sec.headerFooter, sec.layout, true);
      const ftr = buildHeaderOrFooter(engine, sec.headerFooter, sec.layout, false);
      if (hdr) sectionObj.headers = { default: hdr };
      if (ftr) sectionObj.footers = { default: ftr };
      return sectionObj;
    });

    const docConfig = {
      numbering: {
        config: [
          {
            reference: 'micah-ordered',
            levels: [0, 1, 2, 3, 4].map((lvl) => ({
              level: lvl,
              format: engine.LevelFormat.DECIMAL,
              text: `%${lvl + 1}.`,
              alignment: engine.AlignmentType.START,
              style: { paragraph: { indent: { left: (lvl + 1) * 720, hanging: 360 } } }
            }))
          }
        ]
      },
      sections: docxSections
    };

    if (Object.keys(footnoteTracker.map).length > 0) {
      docConfig.footnotes = footnoteTracker.map;
    }

    const pageBgHex = cssColorToHex(layoutState && layoutState.pageColor);
    if (pageBgHex && pageBgHex !== 'FFFFFF') {
      docConfig.background = { color: pageBgHex };
    }

    const doc = new engine.Document(docConfig);
    if (typeof engine.Packer.toUint8Array === 'function') {
      return await engine.Packer.toUint8Array(doc);
    }
    const blob = await engine.Packer.toBlob(doc);
    return new Uint8Array(await blob.arrayBuffer());
  }

  global.MicahWordModules = global.MicahWordModules || {};
  global.MicahWordModules.ooxml = {
    PAGE_SIZES_TWIPS,
    MARGIN_TWIPS,
    splitNodesIntoSections,
    cssColorToHex,
    buildDocxBytes
  };
})(typeof window !== 'undefined' ? window : globalThis);

import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import assert from 'node:assert/strict';

const ROOT = process.cwd();
const WORD_DIR = path.join(ROOT, 'app/src/main/assets/modules/word');

function readWordFile(name) {
  return fs.readFileSync(path.join(WORD_DIR, name), 'utf8');
}

function assertValidSyntax(fileName) {
  const code = readWordFile(fileName);
  new vm.Script(code, { filename: fileName });
  console.log(`PASS syntax: ${fileName} (${code.length} bytes)`);
  return code;
}

function createMockQuill() {
  const calls = [];
  let text = 'Hello World\n';
  let sel = { index: 0, length: 0 };
  const formatsAt = {};

  return {
    calls,
    getLength: () => text.length,
    getText: (i = 0, l = text.length) => text.slice(i, i + l),
    getSelection: () => sel,
    setSelection: (index, length = 0) => { sel = { index, length }; },
    focus: () => calls.push(['focus']),
    format: (k, v, src) => {
      formatsAt[k] = v;
      calls.push(['format', k, v, src]);
    },
    formatText: (index, length, k, v, src) => {
      calls.push(['formatText', index, length, k, v, src]);
    },
    getFormat: () => ({ ...formatsAt }),
    deleteText: (index, length) => {
      text = text.slice(0, index) + text.slice(index + length);
      calls.push(['deleteText', index, length]);
    },
    insertText: (index, str) => {
      text = text.slice(0, index) + str + text.slice(index);
      calls.push(['insertText', index, str]);
    }
  };
}

// 1. Baseline syntax & HTML structure verification
assertValidSyntax('word.js');
const wordHtml = readWordFile('word.html');
const requiredIds = [
  'word-doc-title', 'word-fmt-header', 'word-fmt-font', 'word-fmt-size',
  'word-panel-home', 'word-panel-insert', 'word-panel-layout', 'word-panel-view',
  'word-viewport', 'word-paper-zoom', 'word-paper-sheet', 'word-quill-editor',
  'word-stat-counts', 'word-stat-pageinfo', 'word-file-modal'
];
for (const id of requiredIds) {
  assert.ok(wordHtml.includes(`id="${id}"`), `Missing required element id="${id}" in word.html`);
}
console.log(`PASS word.html structure (${requiredIds.length} required IDs verified)`);

// 2. Test word-fonts.js module
const fontsCode = assertValidSyntax('word-fonts.js');
const sandbox = { window: {}, globalThis: {} };
sandbox.window = sandbox;
sandbox.globalThis = sandbox;
vm.runInNewContext(fontsCode, sandbox);

const fontsMod = sandbox.MicahWordModules.fonts;
assert.ok(fontsMod, 'MicahWordModules.fonts must be registered');
assert.ok(fontsMod.OFFICE_FONTS.some((f) => f.value === 'times-new-roman'), 'Times New Roman must exist');
assert.ok(fontsMod.OFFICE_FONTS.some((f) => f.value === 'calibri'), 'Calibri must exist');
assert.equal(fontsMod.transformCase('hello world', 'upper'), 'HELLO WORLD');
assert.equal(fontsMod.transformCase('hello world', 'title'), 'Hello World');
assert.equal(fontsMod.mapFontNameForDocx(null, 'ሰላም'), 'Noto Sans Ethiopic');
assert.equal(
  fontsMod.mapFontNameForDocx({ closest: (s) => s === '.ql-font-times-new-roman' }, 'Report'),
  'Times New Roman'
);

// 2a. Verify selected text font change uses formatText(index, length, 'font', ...)
const q1 = createMockQuill();
q1.setSelection(0, 5);
const ctrl1 = fontsMod.createController({
  rootEl: null,
  getQuill: () => q1,
  getSafeSelection: () => q1.getSelection()
});
ctrl1.applyFont('times-new-roman');
assert.ok(
  q1.calls.some((c) => c[0] === 'formatText' && c[1] === 0 && c[2] === 5 && c[3] === 'font' && c[4] === 'times-new-roman'),
  'Applying font to selected text must call formatText on the exact range'
);

// 2b. Verify selecting font BEFORE typing applies chosen font to newly typed characters
const q2 = createMockQuill();
q2.setSelection(0, 0);
const ctrl2 = fontsMod.createController({
  rootEl: null,
  getQuill: () => q2,
  getSafeSelection: () => q2.getSelection()
});
ctrl2.applyFont('calibri');
ctrl2.handleTextChange({ ops: [{ insert: 'ABC' }] }, 'user');
assert.ok(
  q2.calls.some((c) => c[0] === 'formatText' && c[1] === 0 && c[2] === 3 && c[3] && c[3].font === 'calibri'),
  'Typing after choosing a font must apply that font to inserted characters'
);
console.log('PASS word-fonts.js behavior tests (selection + pre-typing + OOXML font mapping)');

// 3. Optional module checks (activated automatically as Steps 2, 3, 4 are added)
for (const modFile of ['word-pagination.js', 'word-ooxml.js', 'word-pro-ui.js']) {
  const full = path.join(WORD_DIR, modFile);
  if (fs.existsSync(full)) {
    const modCode = assertValidSyntax(modFile);
    vm.runInNewContext(modCode, sandbox);
  }
}

if (sandbox.MicahWordModules.ooxml && typeof sandbox.MicahWordModules.ooxml.splitNodesIntoSections === 'function') {
  const mockNodes = [
    { nodeType: 1, tagName: 'P', getAttribute: () => null },
    { nodeType: 1, tagName: 'DIV', getAttribute: (k) => (k === 'data-break' ? 'section' : k === 'data-orient' ? 'landscape' : null) },
    { nodeType: 1, tagName: 'P', getAttribute: () => null }
  ];
  const sections = sandbox.MicahWordModules.ooxml.splitNodesIntoSections(mockNodes, { size: 'a4', orient: 'portrait', margin: 'normal' });
  assert.equal(sections.length, 2, 'Section break must split document into 2 OOXML sections');
  assert.equal(sections[0].layout.orient, 'portrait');
  assert.equal(sections[1].layout.orient, 'landscape');
  console.log('PASS word-ooxml.js multi-section break test');
}

console.log('ALL WORD STUDIO TESTS PASSED');

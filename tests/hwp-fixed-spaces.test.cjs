const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const ts = require('typescript');

function load(file, resolve = name => name.startsWith('.')
  ? load(path.join(path.dirname(file), name + '.ts')) : require(name)) {
  const source = fs.readFileSync(path.join(__dirname, '../src', file), 'utf8');
  const code = ts.transpileModule(source, {
    compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.CommonJS },
  }).outputText;
  const module = { exports: {} };
  new Function('require', 'module', 'exports', code)(resolve, module, module.exports);
  return module.exports;
}

const advances = load('hwp-text-advances.ts');
const { restoreHwpFixedSpaces } = load('hwp/fixed-spaces.ts', name => {
  assert.equal(name, '../hwp-text-advances');
  return advances;
});

test('only source fwSpace positions get quarter-em Unicode equivalents', () => {
  const html = '<p><span>가  나 다</span></p>';
  assert.equal(restoreHwpFixedSpaces(html, '가  나 다', [1, 2]), '<p><span>가  나 다</span></p>');
  assert.equal(restoreHwpFixedSpaces(html, '가  나 다', []), html);
});
test('UTF-16 positions survive supplementary characters, entities and inline styles', () => {
  const html = '<p>\n<span>😀&amp; </span><strong>&#8199;X</strong></p>';
  assert.equal(restoreHwpFixedSpaces(html, '😀&  X', [3, 4]), '<p>\n<span>😀&amp; </span><strong> X</strong></p>');
});
test('hard breaks and authored spaces keep their count and positions', () => {
  const html = '<p><span> A </span><br><span>  B </span></p>';
  const after = restoreHwpFixedSpaces(html, ' A \n  B ', [2, 5]);
  assert.equal(after, '<p><span> A </span><br><span>  B </span></p>');
});
test('ambiguous objects, missing text and invalid offsets remain unchanged', () => {
  for (const html of ['<p>A <img src="x"></p>', '<p>A B</p>', '<p>A <!-- rhwp: field --></p>'])
    assert.equal(restoreHwpFixedSpaces(html, 'A ', [1]), html);
  for (const position of [-1, 0, .5, 99]) assert.equal(restoreHwpFixedSpaces('<p>A </p>', 'A ', [position]), '<p>A </p>');
});

test('fixed-space conversion binds the existing source line evidence to the saved plain text', () => {
  const before = '가 나 다';
  const after = '가 나 다';
  const original = { fingerprint: advances.hwpWrapFingerprint(before), ends: [2, 5] };
  const tag = proof => '<p data-hwp-source-wrap="' + JSON.stringify(proof).replaceAll('"', '&quot;') + '">';
  const html = proof => tag(proof) + '<span>' + before + '</span></p>';
  assert.equal(restoreHwpFixedSpaces(html(original), before, [1]),
    tag({ ...original, fingerprint: advances.hwpWrapFingerprint(after) }) + '<span>' + after + '</span></p>');
  const stale = { ...original, fingerprint: advances.hwpWrapFingerprint('다른 텍스트') };
  assert.equal(restoreHwpFixedSpaces(html(stale), before, [1]), tag(stale) + '<span>' + after + '</span></p>');
});

test('fixed cell line hints require an intact source with unambiguous widths and offsets', () => {
  const { fixedHwpCellWrap, parseHwpSourceWrap, hwpWrapFingerprint } = advances;
  const text = '가나다 라마바 사아자';
  const metrics = { stored: true, controlCount: 0, lines: [
    { textStart: 0, width: 120 }, { textStart: 4, width: 120 }, { textStart: 8, width: 120 },
  ] };
  const hint = parseHwpSourceWrap(fixedHwpCellWrap(metrics, () => text, 140));
  assert.deepEqual(hint, { fingerprint: hwpWrapFingerprint(text), ends: [3, 6, 9], fixedCell: { outer: 140, text: 120 } });
  const changed = patch => fixedHwpCellWrap({ ...metrics, ...patch }, () => text, 140);
  for (const input of [{ stored: false }, { controlCount: 1 }, { lines: [] }, { lines: metrics.lines.slice(0, 1) },
    ...[{ width: 110 }, { textStart: 3 }, { textStart: 1.5 }, { textStart: 0 }, { textStart: 12 }]
      .map(patch => ({ lines: [metrics.lines[0], { ...metrics.lines[1], ...patch }] }))])
    assert.equal(changed(input), undefined);
  assert.equal(fixedHwpCellWrap(metrics, () => text.replace(' ', '\t'), 140), undefined);
  assert.equal(fixedHwpCellWrap(metrics, () => text, 100), undefined);
  for (const patch of [{ ends: [3] }, { ends: [3, 3] }, { cellWidth: hint.fixedCell },
    { fixedCell: { text: 120, outer: 90 } }, { fixedCell: { text: 120, outer: 140, scale: 2 } }])
    assert.equal(parseHwpSourceWrap(JSON.stringify({ ...hint, ...patch })), undefined);
});

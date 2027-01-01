const test = require('node:test');
const assert = require('node:assert/strict');
const read = () => import('../scripts/layout-structure.mjs');
const doc = (...content) => ({ content: { type: 'doc', content } });
const text = (value, url, size = '12pt', style = {}) => ({
  type: 'text',
  text: value,
  marks: [
    { type: 'textStyle', attrs: { fontSize: size, ...style } },
    ...(url ? [{ type: 'link', attrs: { href: url } }] : []),
  ],
});
const p = (attrs, ...content) => ({ type: 'paragraph', attrs, content });
const table = (...content) => ({
  type: 'table',
  content: [{ type: 'tableRow', attrs: { rowSplit: 'allow' }, content }],
});
const cell = (attrs, ...content) => ({ type: 'tableCell', attrs, content });

test('editable profile compares authored lengths once in twips and coalesces split spans and links', async () => {
  const { compareEditable, editedProperties, editableProfile } = await read();
  const link = 'https://example.invalid/a?token=private';
  const a = doc(
    p({ indent: 24, firstLineIndent: '-12pt', lineSpacing: '12pt' }, text('회사이름', link)),
    table(cell({ paddingLeft: '2.54mm' }, p({}, text('이름')))),
  );
  const b = doc(
    p(
      { indent: 24, firstLineIndent: '-16px', lineSpacing: '16px', wordLineRule: 'exact' },
      text('회사', link, '16px'),
      text('이름', link),
    ),
    table(cell({ paddingLeft: '0.1in' }, p({}, text('이름')))),
  );
  const report = compareEditable(editableProfile(a), editableProfile(b));
  assert.deepEqual(editedProperties(report), []);
  assert.equal(report.links.equal, 1);
  assert.equal(report.typefaces.equal, 2);
  assert.doesNotMatch(JSON.stringify(report), /이름|token|example|private/);
});

test('opposite indents and padding edits cannot cancel and changed link targets are not disclosed', async () => {
  const { compareEditable, editedProperties, editableProfile } = await read();
  function form(sign) {
    return doc(
      table(
        ...[1, -1].map((k) =>
          cell(
            { paddingRight: 5 + sign * k + 'px' },
            p(
              { indent: 10 + sign * k },
              text('반복', 'https://example.invalid/' + sign, '12pt', { characterScale: 100 + sign * k }),
            ),
          ),
        ),
      ),
    );
  }
  const report = compareEditable(editableProfile(form(-1)), editableProfile(form(1)));
  assert.deepEqual(editedProperties(report), ['typefaces', 'indents', 'margins', 'links']);
  for (const key of editedProperties(report))
    assert.deepEqual(report[key], { source: 2, output: 2, matched: 2, equal: 0, changed: 2, missing: 0, extra: 0 });
  assert.doesNotMatch(JSON.stringify(report), /반복|https/);
});

test('nested tables in separate frames retain distinct keys and lost fields are counted without copying text', async () => {
  const { compareEditable, editedProperties, editableProfile } = await read();
  const group = () => ({
    type: 'sectionContent',
    content: [
      table(
        cell(
          { tr2bl: '8 auto' },
          table({
            type: 'tableHeader',
            content: [
              p(
                { wordInsertedBreak: 'id' },
                { type: 'referenceField', attrs: { code: 'SEQ Table', display: '1' } },
                { type: 'deletedText', attrs: { value: 'removed' } },
              ),
            ],
          }),
        ),
      ),
    ],
  });
  const a = doc(group(), group());
  a.comments = [{ text: 'memo', quote: 'word' }];
  const report = compareEditable(editableProfile(a), editableProfile(doc(group())));
  for (const key of ['margins', 'diagonals', 'nesting', 'repeat', 'split', 'references', 'comments', 'revisions'])
    assert.ok(editedProperties(report).includes(key));
  assert.equal(report.nesting.missing, 1);
  assert.equal(report.diagonals.equal, 1);
  assert.equal(report.revisions.missing, 2);
  assert.equal(report.repeat.source, 2);
  assert.doesNotMatch(JSON.stringify(report), /memo|removed|word|Table/);
});

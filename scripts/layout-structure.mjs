// Compare reopened, editable models, not rendered pixels. Keys and document
// text live in the local browser only. Only aggregate counts leave this module.
export const modelLabels = {
  styles: '문단 스타일',
  typefaces: '글자 서식',
  indents: '들여쓰기',
  spacing: '문단 간격',
  margins: '셀 여백',
  nesting: '중첩 표',
  diagonals: '대각선',
  repeat: '제목 행',
  split: '행 분할',
  links: '하이퍼링크',
  notes: '각주·미주',
  references: '참조 필드',
  comments: '메모',
  revisions: '변경 추적',
};

const lengthUnits = { pt: 20, px: 15, mm: 1440 / 25.4, cm: 1440 / 2.54, in: 1440 };
function length(value, fallback = 0) {
  if (value == null || value === '') return fallback;
  if (typeof value === 'number') return Math.round(value * 15);
  const found = /^([+-]?(?:\d+\.?\d*|\.\d+))(px|pt|mm|cm|in)$/i.exec(value);
  if (found) return Math.round(Number(found[1]) * lengthUnits[found[2].toLowerCase()]);
  return Number(value) === 0 ? 0 : String(value);
}

function inlineValue(n) {
  switch (n.type) {
    case 'text':
      return n.text ?? '';
    case 'documentTab':
      return '\t';
    case 'hardBreak':
      return '\n';
    case 'deletedText':
    case 'documentBookmark':
      return '';
    case 'image':
    case 'inlineImage':
      return '\ufffc';
    default:
      return n.attrs?.display ?? n.attrs?.label ?? n.attrs?.glyph ?? '\ufffc';
  }
}

function textStyle(part, para) {
  const marks = part.marks ?? [],
    s = marks.find((m) => m.type === 'textStyle')?.attrs ?? {};
  return JSON.stringify([
    s.fontFamily ?? para.paragraphFont ?? '',
    length(s.fontSize ?? para.paragraphSize, ''),
    s.color ?? para.paragraphColor ?? '',
    s.backgroundColor ?? '',
    length(s.letterSpacing),
    Number(s.characterScale ?? 100),
    marks
      .map((m) => m.type)
      .filter((m) => ['bold', 'italic', 'underline', 'strike', 'highlight', 'subscript', 'superscript'].includes(m))
      .sort(),
  ]);
}

export function editableProfile(doc) {
  const maps = Object.fromEntries(Object.keys(modelLabels).map((k) => [k, new Map()]));
  // Occurrence within the same owner disambiguates equal paragraph labels.
  // An insertion in another cell cannot shift them all by one row.
  const occurrences = new Map(),
    containers = new Map();
  function nextId(key) {
    const id = containers.get(key) ?? 0;
    containers.set(key, id + 1);
    return key + id;
  }
  function keyFor(address, literal) {
    const raw = JSON.stringify([address, literal]);
    const seen = occurrences.get(raw) ?? 0;
    occurrences.set(raw, seen + 1);
    return raw + '/' + seen;
  }
  function paragraph(n, address) {
    const a = n.attrs ?? {};
    let text = '',
      lastLink,
      ordinal = 0,
      reference = 0,
      revision = 0;
    const runs = [],
      links = [],
      fields = [],
      edits = [];
    for (const child of n.content ?? []) {
      const v = inlineValue(child),
        from = text.length;
      text += v;
      const marks = child.marks ?? [];
      const link = marks.find((m) => m.type === 'link')?.attrs?.href;
      if (v) {
        if (link) {
          if (lastLink === link) links.at(-1)[1] += v;
          else links.push([link, v, from]);
        }
        lastLink = link;
        const style = textStyle(child, a);
        if (runs.at(-1)?.[1] !== style) runs.push([from, style]);
      }
      if (child.type === 'referenceField') fields.push([from, child.attrs?.code, v]);
      if (child.type === 'deletedText') edits.push(['del', from, child.attrs?.value]);
      if (marks.some((m) => m.type === 'insertion')) edits.push(['ins', from, v]);
    }
    const key = keyFor(address, text.normalize('NFC'));
    const style = a.wordParagraphStyleName || a.wordParagraphStyle || 'Normal';
    maps.styles.set(key, JSON.stringify([n.type, a.level ?? 0, style, a.textAlign ?? 'left']));
    maps.indents.set(key, JSON.stringify([length(a.indent), length(a.firstLineIndent), length(a.rightIndent)]));
    // The DOCX serializer maps an absolute CSS pitch to an exact line
    // unless a drawing must grow. No explicit rule and this same rule
    // after the first save describe the same layout.
    const lineRule =
      a.wordLineRule ??
      (/(?:pt|px)$/.test(a.lineSpacing)
        ? n.content?.some((child) => child.type === 'inlineImage' && !child.attrs?.floating)
          ? 'atLeast'
          : 'exact'
        : Number(a.lineSpacing) > 0
          ? 'auto'
          : '');
    maps.spacing.set(
      key,
      JSON.stringify([length(a.spaceBefore), length(a.spaceAfter), length(a.lineSpacing, ''), lineRule]),
    );
    if (runs.length) maps.typefaces.set(key, JSON.stringify(runs));
    for (const entry of links) maps.links.set(key + '/' + ordinal++, JSON.stringify(entry));
    for (const entry of fields) maps.references.set(key + '/' + reference++, JSON.stringify(entry));
    if (a.wordInsertedBreak) edits.push(['ins-break']);
    if (a.wordDeletedBreak) edits.push(['del-break']);
    for (const entry of edits) maps.revisions.set(key + '/' + revision++, JSON.stringify(entry));
  }
  function walk(parent, address = 'body', insideTable = false) {
    for (const n of parent.content ?? []) {
      if (['paragraph', 'heading', 'codeBlock'].includes(n.type)) {
        paragraph(n, address);
        continue;
      }
      if (n.type === 'documentNote') {
        const id = nextId(address + '/n');
        maps.notes.set(id, JSON.stringify([n.attrs?.kind, n.attrs?.label]));
        walk(n, id, insideTable);
        continue;
      }
      if (n.type !== 'table') {
        if (n.content) walk(n, address, insideTable);
        continue;
      }
      const id = nextId(address + '/t');
      if (insideTable) maps.nesting.set(id, (n.content ?? []).length);
      for (const [i, row] of (n.content ?? []).entries()) {
        const index = id + '/r' + i,
          cells = row.content ?? [];
        if (cells.length && cells.every((c) => c.type === 'tableHeader')) maps.repeat.set(index, cells.length);
        const policy = row.attrs?.rowSplit ?? row.attrs?.wordRowSplit;
        if (policy) maps.split.set(index, policy);
        for (const [j, cell] of cells.entries()) {
          const a = cell.attrs ?? {},
            position = index + '/c' + j;
          maps.margins.set(
            position,
            JSON.stringify(['Top', 'Right', 'Bottom', 'Left'].map((side) => length(a['padding' + side], null))),
          );
          if (a.tl2br || a.tr2bl) maps.diagonals.set(position, JSON.stringify([a.tl2br ?? '', a.tr2bl ?? '']));
          walk(cell, position, true);
        }
      }
    }
  }
  walk(doc.content);
  for (const [i, c] of (doc.comments ?? []).entries())
    maps.comments.set(i, JSON.stringify([c.text, c.quote, c.author ?? '', !!c.resolved]));
  return maps;
}

export function compareEditable(source, output) {
  const report = {};
  for (const k of Object.keys(modelLabels)) {
    const a = source[k],
      b = output[k];
    if (!a.size && !b.size) continue;
    let matched = 0,
      equal = 0;
    for (const [key, value] of a) {
      if (!b.has(key)) continue;
      matched++;
      if (b.get(key) === value) equal++;
    }
    report[k] = {
      source: a.size,
      output: b.size,
      matched,
      equal,
      changed: matched - equal,
      missing: a.size - matched,
      extra: b.size - matched,
    };
  }
  return report;
}

export function editedProperties(report) {
  return Object.keys(modelLabels).filter((k) => {
    const row = report?.[k];
    return row && (row.changed || row.missing || row.extra);
  });
}

// Revision metadata is a bounded scalar in the portable editor schema.
export const insertionAttribute = 'data-word-insertion';
export const deletionAttribute = 'data-word-deletion';
export const deletedTextAttribute = 'data-word-deleted-text';
export const deletedControlAttribute = 'data-word-deleted-control';
export function controlText(name: unknown) {
  return name === 'documentTab' ? '\t' : name === 'hardBreak' ? '\n' : '';
}
export type RevisionInfo = { id: string; author: string; date: string };

export function readRevision(value: unknown): RevisionInfo | undefined {
  if (typeof value !== 'string' || value.length > 1800) return;
  try {
    const { id, author, date } = JSON.parse(value);
    if (
      typeof id === 'string' &&
      /^[a-zA-Z0-9_-]{1,96}$/.test(id) &&
      typeof author === 'string' &&
      author.length <= 256 &&
      !/[\x00-\x1f\x7f]/.test(author) &&
      typeof date === 'string' &&
      (!date || (date.length <= 48 && Number.isFinite(Date.parse(date))))
    )
      return { id, author, date };
  } catch {
    /* Ignore foreign markup, never evaluate it. */
  }
}

export function deletionPieces(text: string) {
  const result: string[] = [];
  for (let i = 0; i < text.length; ) {
    let end = Math.min(text.length, i + 8000);
    if (end < text.length && /[\ud800-\udbff]/.test(text[end - 1])) end--;
    result.push(text.slice(i, end));
    i = end;
  }
  return result;
}

/** Decode inline changes and paragraph marks separately, never across stories. */
export function inlineWordRevisions(body: Document, w: string) {
  const supportedRun = (part: Element, name: string) =>
    part.namespaceURI === w &&
    (part.localName === name ||
      part.localName === 'tab' ||
      ((part.localName === 'br' || part.localName === 'cr') &&
        !part.hasAttributeNS(w, 'clear') &&
        (!part.hasAttributeNS(w, 'type') || part.getAttributeNS(w, 'type') === 'textWrapping')));
  const changes = new WeakMap<Element, { encoded: string; deleted: boolean }>();
  const breaks = new WeakMap<Element, { encoded: string; deleted: boolean }>();
  let supported = 0,
    unsupported = 0;
  function metadata(rev: Element) {
    const sourceDate = rev.getAttributeNS(w, 'date') || '';
    const author = (rev.getAttributeNS(w, 'author') || '').replace(/[\x00-\x1f\x7f]/g, '').slice(0, 256);
    return JSON.stringify({
      id: 'docx-' + supported++,
      author,
      date: Number.isFinite(Date.parse(sourceDate)) ? new Date(sourceDate).toISOString() : '',
    });
  }
  for (const rev of Array.from(body.getElementsByTagNameNS(w, '*')).filter(
    (n) => n.localName === 'ins' || n.localName === 'del',
  )) {
    const deleted = rev.localName === 'del',
      name = deleted ? 'delText' : 't';
    const runs = Array.from(rev.children);
    const parent = rev.parentElement;
    const props = parent?.parentElement,
      p = props?.parentElement;
    if (
      parent?.localName === 'rPr' &&
      props?.localName === 'pPr' &&
      p?.localName === 'p' &&
      parent.namespaceURI === w &&
      props.namespaceURI === w &&
      p.namespaceURI === w &&
      p.nextElementSibling?.localName === 'p' &&
      p.nextElementSibling.namespaceURI === w &&
      !props.getElementsByTagNameNS(w, 'sectPr').length &&
      !runs.length &&
      !breaks.has(p)
    ) {
      breaks.set(p, { encoded: metadata(rev), deleted });
      // Mammoth would otherwise discard the next paragraph's style when
      // joining here. Defer the join until each styled block is decoded.
      rev.remove();
      continue;
    }
    if (
      !parent ||
      parent.namespaceURI !== w ||
      !['p', 'hyperlink', 'smartTag', 'sdtContent'].includes(parent.localName) ||
      !runs.length ||
      !runs.every(
        (n) =>
          n.namespaceURI === w &&
          n.localName === 'r' &&
          Array.from(n.children).every(
            (c) => (c.namespaceURI === w && c.localName === 'rPr') || supportedRun(c, name),
          ) &&
          Array.from(n.children).some((c) => supportedRun(c, name)),
      )
    ) {
      unsupported++;
      continue;
    }
    const encoded = metadata(rev);
    for (const run of runs) {
      if (deleted)
        for (const t of Array.from(run.getElementsByTagNameNS(w, 'delText'))) {
          const plain = body.createElementNS(w, 'w:t');
          plain.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
          plain.textContent = t.textContent;
          t.replaceWith(plain);
        }
      changes.set(run, { encoded, deleted });
    }
    const content = body.createDocumentFragment();
    for (const run of runs) content.append(run);
    rev.replaceWith(content);
  }
  return { changes, breaks, supported, unsupported };
}

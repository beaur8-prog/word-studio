import { hwpWrapFingerprint } from '../hwp-text-advances';
import { parseFlowLine, type FlowLine } from '../hwp-flow-line';

// Marker position and distance to the text, in 1/7200 inch. Keep the
// glyph outside the editable paragraph. It must not become body text
// on a second save, or move the other items when a list is edited.
export type PrintBullet = [key: string, marker: number, gap: number, sequence: number, ordinal: number];

function geometry(p: HTMLElement) {
  const item = p.parentElement?.dataset;
  const dot =
    p.matches('ul > li[data-list-format="bullet"] > p:only-child') &&
    (item?.listLabel === '•' || (item?.listLabel === '\uf0b7' && item.listFont === 'Symbol'));
  const number =
    p.matches('ol > li[data-list-format="decimal"][data-list-pattern="%1."] > p:only-child') &&
    /^[1-9]\d{0,3}\.$/.test(item?.listLabel ?? '');
  if (
    !(dot || number) ||
    p.closest('td,th,[data-column-count],[data-document-textbox],[data-document-note],li li') ||
    p.querySelector('img,svg,[data-note-reference],[data-document-field],[data-docx-tab]')
  )
    return;
  const units = (value: string) =>
    Math.round(parseFloat(value) * (value.endsWith('pt') ? 100 : value.endsWith('px') ? 75 : NaN));
  const gap = -units(p.style.textIndent),
    marker = units(p.style.marginLeft) - gap;
  if (!(gap > 0 && gap <= 14400 && marker >= 0 && marker <= 72000)) return;
  return { marker, gap };
}

export function captureBullets(root: HTMLElement) {
  const result: PrintBullet[] = [];
  if (!root.querySelector('li[data-list-format]')) return;
  const literal = new Set<string>();
  for (const p of root.querySelectorAll('p,h1,h2,h3,h4,h5,h6')) {
    const text = p.textContent ?? '';
    if (text.startsWith('• ')) literal.add(hwpWrapFingerprint(text.slice(2).replace(/[\u00a0\u2007]/g, ' ')));
  }
  let sequence = 0;
  for (const list of root.querySelectorAll('ol,ul')) {
    const ordered = list.tagName === 'OL';
    const group = ordered ? ++sequence : 0;
    const rows: PrintBullet[] = [];
    for (const [i, item] of Array.from(list.children).entries()) {
      const p = item.firstElementChild;
      if (!(p instanceof HTMLElement)) continue;
      const size = geometry(p);
      const content = p.querySelector('br') ? (p.cloneNode(true) as HTMLElement) : p;
      if (content !== p) for (const br of content.querySelectorAll('br')) br.replaceWith('\n');
      const value = (content.textContent ?? '').replace(/[\u00a0\u2007]/g, ' ');
      if (!size || !value.trim() || value.length > 16384 || /^\s|^•|[\r\t]/.test(value)) continue;
      if (ordered && item.getAttribute('data-list-label') !== String(i + 1) + '.') continue;
      const id = hwpWrapFingerprint(value);
      if (!literal.has(id)) rows.push([id, size.marker, size.gap, group, ordered ? i + 1 : 0]);
      if (result.length + rows.length > 4096) return;
    }
    if (!ordered || rows.length === list.childElementCount) result.push(...rows);
  }
  return result.length ? result : undefined;
}

// The HTML paste step temporarily flattens a list item into a marker and
// a space. Adapt a copy of the live line starts to that intermediate text.
// Never add the marker to the editor, or to the stored DOCX paragraph.
export function projectBulletLines(p: HTMLElement, line: FlowLine, value: string) {
  const sizes = geometry(p);
  if (
    !sizes ||
    line[7][1].length ||
    line[8][0] ||
    line[8][2] ||
    line[9] ||
    Math.abs(line[8][1] - sizes.marker) > 5 ||
    line[7][2].some((l, i) => Math.abs(l[6] - sizes.marker) > 5 || (i && l[7] <= sizes.gap))
  )
    return;
  line[5] += 2;
  line[7][0] = hwpWrapFingerprint('• ' + value);
  line[8][0] = -sizes.gap;
  for (const l of line[7][2].slice(1)) {
    l[0] += 2;
    l[6] += sizes.gap;
    l[7] -= sizes.gap;
  }
}

export function restoreBulletLists(root: HTMLElement) {
  let group = 0,
    previous = -1;
  for (const p of root.querySelectorAll<HTMLElement>(':is(:scope, [data-section-content]) > p[data-hwp-bullet-gap]')) {
    const raw = /^(\d{1,5})(?:\/(\d{1,5}))?$/.exec(p.dataset.hwpBulletGap ?? '');
    const gap = Number(raw?.[1]),
      id = Number(raw?.[2] ?? 0);
    delete p.dataset.hwpBulletGap;
    const line = parseFlowLine(p.dataset.hwpFlowLine);
    if (
      !line ||
      !(gap > 0 && gap <= 14400) ||
      !p.textContent?.trim() ||
      p.querySelector('img,svg,table,[data-document-field]')
    )
      continue;
    const left = line[8][1] + gap;
    const prior = p.previousElementSibling;
    const list =
      previous === id && (prior instanceof HTMLUListElement || prior instanceof HTMLOListElement)
        ? prior
        : document.createElement(id ? 'ol' : 'ul');
    if (!list.parentElement) {
      p.before(list);
      group++;
    }
    previous = id;
    const item = document.createElement('li');
    Object.assign(item.dataset, {
      listId: String(group),
      listLevel: '0',
      listFormat: id ? 'decimal' : 'bullet',
      listPattern: id ? '%1.' : '•',
      listLabel: id ? String(list.childElementCount + 1) + '.' : '•',
      listStart: '1',
    });
    p.style.marginLeft = left / 75 + 'px';
    p.style.textIndent = -gap / 75 + 'px';
    item.append(p);
    list.append(item);
  }
}

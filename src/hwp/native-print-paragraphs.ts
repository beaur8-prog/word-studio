import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import type { NativeLine } from '../hwp-column-lines';
import { elementRanges } from './markup-ranges';
import { attributes, bodyLines, lineArray, paragraphText, readParts } from './native-column-lines';
import { editSpacings, flowShape, paper, pictureFollowingGrid } from './native-flow-grid';
import { nativeBodyRuns, nativePaintedControls, printedBody } from './export-binary-pages';
import type { PrintedParagraph } from './print-paragraphs';

type Core = typeof HwpDocument;
type Match = { sample: PrintedParagraph; prefix: string };
const visible = (s: string) => s.replace(/\s/gu, '');
const listLabel = /^(?:[•▪◦\uf0b7]|\d{1,6}[.)])/u;

// Use the live, ordered paragraphs. A table, note or frame may have made
// its own owner in the native document. Never assign by global index alone.
export function matchPrint(samples: readonly PrintedParagraph[]) {
  let next = 0;
  const keys = samples.map((p) => p.lines.join(''));
  return (value: string): Match | undefined => {
    const text = visible(value);
    if (!text) return;
    const marker = listLabel.exec(text)?.[0];
    for (let j = next; j < Math.min(next + 32, keys.length); ++j) {
      const prefix = samples[j].list && marker ? marker : '';
      if (prefix + keys[j] !== text) continue;
      next = j + 1;
      return { sample: samples[j], prefix };
    }
  };
}

// Section definitions, page furniture, bookmarks and link delimiters
// consume native character positions but contribute no visible body text.
// Keep their exact XML (including the URL or nested story) in the writer.
export function printedText(inner: string) {
  let text = '',
    at = 0;
  const offsets: number[] = [];
  const append = (value: string) => {
    if (/<hp:(?!(?:run|t|tab|lineBreak|fwSpace|nbSpace|linesegarray|lineseg)\b)/.test(value)) return false;
    text += paragraphText(value);
    return true;
  };
  const controls = [...elementRanges(inner, 'hp:ctrl'), ...elementRanges(inner, 'hp:secPr')];
  for (const m of controls.sort((a, b) => a.start - b.start)) {
    if (
      m.open.startsWith('<hp:ctrl') &&
      !/^<hp:(?:(?:colPr|bookmark|fieldEnd|header|footer|pageHiding)\b|newNum\b[^>]*\bnumType="PAGE"|fieldBegin\b[^>]*\btype="HYPERLINK")/.test(
        m.inner,
      )
    )
      return;
    if (m.start < at || !append(inner.slice(at, m.start))) return;
    offsets.push(text.length);
    at = m.end;
  }
  if (append(inner.slice(at))) return { text, offsets };
}

function printedOwner(inner: string) {
  if (!inner.includes('<hp:pic ')) return printedText(inner);
  const [pic, second] = elementRanges(inner, 'hp:pic');
  if (!pic || second || !/^<hp:run\b[^>]*>$/.test(inner.slice(0, pic.start))) return;
  const pos = /<hp:pos\b[^>]*>/.exec(pic.inner)?.[0] ?? '';
  const square =
    pic.open.includes('textWrap="SQUARE"') &&
    pos.includes('treatAsChar="0"') &&
    pos.includes('vertRelTo="PARA"') &&
    pos.includes('vertAlign="TOP"');
  if (!square && !pos.includes('treatAsChar="1"')) return;
  const size = /<hp:sz\b[^>]*>/.exec(pic.inner)?.[0] ?? '';
  const width = Number(/\bwidth="(\d+)"/.exec(size)?.[1]);
  const height = Number(/\bheight="(\d+)"/.exec(size)?.[1]);
  const owner = printedText(inner.slice(0, pic.start) + inner.slice(pic.end));
  if (!owner || owner.offsets.length || !(width > 0 && height > 0)) return;
  const outer = /<hp:outMargin\b[^>]*>/.exec(pic.inner)?.[0] ?? '';
  const right = Number(/\bright="(\d+)"/.exec(outer)?.[1]);
  const y = Number(/\bvertOffset="(-?\d+)"/.exec(pos)?.[1]) | 0;
  const top = Number(/\btop="(\d+)"/.exec(outer)?.[1]);
  return { text: owner.text, offsets: [0], image: { width, height, square, right, y, offset: y + top } };
}

export function printedLines(text: string, { sample, prefix }: Match, sides: number[], controls: number[]) {
  const [indent, left, right] = sides;
  const { lines, pitch, font, width } = sample;
  let offset = 0,
    count = 0,
    target = prefix.length,
    tabs = 0;
  const rows: NativeLine[] = [];
  for (const [i, line] of lines.entries()) {
    // A HWP tab occupies eight UTF-16 positions. A hard break occupies
    // one. Never split a word by using offsets from whitespace-stripped XML.
    if (i) {
      while (offset < text.length && (count < target || /\s/u.test(text[offset]))) {
        if (text[offset] === '\t') ++tabs;
        if (!/\s/u.test(text[offset])) ++count;
        ++offset;
      }
      if (offset === text.length || count !== target || /[\udc00-\udfff]/.test(text[offset])) return;
    }
    const x = left + Math.max(0, i ? -indent : indent);
    const span = width - x - right;
    if (span < font || x < 0) return;
    const controlPositions = i ? 8 * controls.filter((pos) => pos < offset).length : 0;
    // An inline picture consumes eight positions and sits on the text
    // baseline. Only its own line grows. Keep subsequent baselines regular.
    const extra = sample.inline ? sample.inline.advance - pitch : 0;
    const height = !i && sample.inline ? sample.inline.height : font;
    // The native image control reserves its trailing wrap gap before
    // applying the line segment. Do not count that gap again.
    const gap = sample.square?.right ?? 0;
    rows.push([
      offset + 7 * tabs + controlPositions,
      sample.top + i * pitch + (i ? extra : 0),
      height,
      height,
      Math.round(height - font * 0.15),
      pitch + (i ? 0 : extra) - height,
      x - gap,
      span + gap,
      i ? 0x160000 : 0x60000,
    ]);
    target += line.length;
  }
  return lineArray(rows);
}

/** Fit only the paragraphs whose last visible character extends into the
 * margin after restoring the breaks. A shaped blank at the end of a line
 * is not ink. Never change an explicit character scale or shared style. */
function fitInk(Core: Core, candidate: HwpDocument, expected: Map<string, Match>) {
  const fits = new Map<string, number>();
  for (let pg = 0; pg < candidate.pageCount(); ++pg) {
    const page = JSON.parse(candidate.getPageInfo(pg));
    for (const r of nativeBodyRuns(candidate, pg)) {
      if (r.cellPath?.length || !r.text.trim()) continue;
      const key = r.secIdx + '/' + r.paraIdx;
      const sample = expected.get(key)?.sample;
      if (!sample) continue;
      const end = r.x + (r.charX?.[Array.from(r.text.trimEnd()).length] ?? r.w);
      const available = page.width - page.marginRight - page.marginLeft - (sample.list?.left ?? 0) / 75;
      const excess = end - page.width + page.marginRight;
      if (excess <= 1 || available < 48) continue;
      const ratio = Math.floor((100 * available) / (available + excess));
      if (ratio < 95) return;
      fits.set(key, Math.min(fits.get(key) ?? 100, ratio));
    }
  }
  if (!fits.size) return;
  const files = readParts(candidate),
    header = 'Contents/header.xml';
  const xml = strFromU8(files[header]);
  const shapes = elementRanges(xml, 'hh:charPr');
  const add = new Map<string, number>(),
    extra: string[] = [];
  function scaled(id: number, ratio: number) {
    const key = id + ':' + ratio;
    const known = add.get(key);
    if (known !== undefined) return known;
    const shape = shapes[id];
    const value = shape && /<hh:ratio\b[^>]*\/>/.exec(shape.inner)?.[0];
    const next = shapes.length + extra.length;
    if (
      !value ||
      !shape.open.includes(' id="' + id + '"') ||
      next > 65534 ||
      extra.length >= 2048 ||
      [...value.matchAll(/="(-?\d+)"/g)].some((m) => m[1] !== '100')
    )
      return id;
    const edited = shape.inner.replace(value, value.replaceAll('="100"', '="' + ratio + '"'));
    extra.push(attributes(shape.open, { id: next }) + edited + '</hh:charPr>');
    add.set(key, next);
    return next;
  }
  for (let s = 0; s < candidate.getSectionCount(); s++) {
    const name = 'Contents/section' + s + '.xml';
    const content = strFromU8(files[name]);
    const owners = elementRanges(content, 'hp:p');
    if (owners.length !== candidate.getParagraphCount(s)) return;
    let at = 0,
      out = '';
    for (const [i, p] of owners.entries()) {
      const ratio = fits.get(s + '/' + i);
      if (!ratio) continue;
      // A leading section paragraph can also contain a running title.
      // Scale its body runs only, never the nested header/footer story.
      let body = '',
        pos = 0;
      for (const run of elementRanges(p.inner, 'hp:run')) {
        const id = Number(/\bcharPrIDRef="(\d+)"/.exec(run.open)?.[1]);
        if (!Number.isSafeInteger(id) || !printedText(run.inner)?.text.trim()) continue;
        body += p.inner.slice(pos, run.start) + attributes(run.open, { charPrIDRef: scaled(id, ratio) });
        pos = run.start + run.open.length;
      }
      body += p.inner.slice(pos);
      out += content.slice(at, p.start) + p.open + body + '</hp:p>';
      at = p.end;
    }
    if (at) files[name] = strToU8(out + content.slice(at));
  }
  if (!extra.length) return;
  files[header] = strToU8(
    xml
      .replace(/<hh:charProperties\b[^>]*>/, (tag) => attributes(tag, { itemCnt: shapes.length + extra.length }))
      .replace('</hh:charProperties>', () => extra.join('') + '</hh:charProperties>'),
  );
  return new Core(zipSync(files, { level: 1 }));
}

// An omitted Word column definition is reported as zero until the
// first native save creates the default single-column definition.
export function onePrintColumn(doc: HwpDocument, section: number) {
  const { columnCount } = JSON.parse(doc.getColumnDef(section));
  return columnCount === 0 || columnCount === 1;
}

function proof(doc: HwpDocument, expected: Map<string, Match>) {
  const titles: string[] = [];
  const text = new Map<string, string>(),
    objects = new Set<string>();
  const lines = new Map<string, string[]>();
  let wrong = 0,
    overflow = 0,
    drift = 0;
  for (let pg = 0; pg < doc.pageCount(); pg++) {
    const info = JSON.parse(doc.getPageInfo(pg));
    const bottom = info.height - info.marginBottom - info.marginFooter;
    const edge = info.width - info.marginRight;
    const first = new Map<string, number>();
    for (const run of printedBody(doc, pg, info, titles)) {
      const content = visible(run.text);
      if (!content) continue;
      const key = run.secIdx + '/' + run.paraIdx;
      const owner = run.cellPath?.length ? JSON.stringify([key, run.parentParaIdx, run.cellPath]) : key;
      text.set(owner, (text.get(owner) ?? '') + content);
      const goal = expected.get(owner);
      if (!goal) continue;
      const x = run.x + (run.charX?.[Array.from(run.text.trimEnd()).length] ?? run.w);
      const [left, right] = (goal.sample.square && goal.sample.clearance) || [0, 0];
      if (
        run.y + run.h > bottom + 2 ||
        x > edge - right / 75 + 1.5 ||
        (left && run.x < info.marginLeft + left / 75 - 1.5)
      )
        overflow += content.length;
      if (pg !== goal.sample.page) wrong += content.length;
      const rows = lines.get(key) ?? [];
      const top = first.get(key);
      if (top === undefined || Math.abs(run.y - top) > run.h * 0.48) {
        if (!rows.length) {
          drift += Math.abs(run.y - info.marginTop - info.marginHeader - goal.sample.top / 75);
          if (goal.sample.list) drift += Math.abs(run.x - info.marginLeft - goal.sample.list.marker / 75);
        }
        rows.push('');
        first.set(key, run.y);
      }
      rows[rows.length - 1] += content;
      lines.set(key, rows);
    }
    for (const item of nativePaintedControls(doc, pg))
      objects.add(JSON.stringify([item.secIdx, item.paraIdx, item.type, item.controlIdx, item.cellPath]));
  }
  let wraps = 0;
  for (const [key, match] of expected) {
    const actual = lines.get(key);
    if (
      actual &&
      actual.length === match.sample.lines.length &&
      actual.every((v, i) => v === (i ? '' : match.prefix) + match.sample.lines[i])
    )
      wraps++;
  }
  return { payload: JSON.stringify([[...text].sort(), [...objects].sort(), titles]), wrong, overflow, wraps, drift };
}

/** Rebuild normal HWP line records from actual print fragments. Paragraph
 * text, run boundaries, images and fields stay editable. Read the serialized
 * candidate back before accepting either writer's changes. */
export function restorePrintedParagraphs(
  Core: Core,
  doc: HwpDocument,
  format: 'hwpx' | 'hwp',
  samples: readonly PrintedParagraph[] | undefined,
  pages: number,
) {
  if (!samples?.length || doc.pageCount() > 640 || doc.pageCount() < pages) return doc;
  let next: HwpDocument | undefined;
  try {
    const match = matchPrint(samples);
    const files = readParts(doc),
      header = 'Contents/header.xml';
    const xml = strFromU8(files[header]);
    const styles = editSpacings(xml);
    const shapes = new Map(
      [...xml.matchAll(/<hh:paraPr\b[^>]*>[\s\S]*?<\/hh:paraPr>/g)].map((m) => [
        Number(/\bid="(\d+)"/.exec(m[0])?.[1]),
        m[0],
      ]),
    );
    const expected = new Map<string, Match>();
    for (let s = 0; s < doc.getSectionCount(); s++) {
      const [width, height] = paper(doc, s);
      const key = 'Contents/section' + s + '.xml';
      if (!onePrintColumn(doc, s)) continue;
      const content = strFromU8(files[key]);
      const paras = elementRanges(content, 'hp:p');
      if (paras.length !== doc.getParagraphCount(s)) continue;
      let at = 0,
        updated = '';
      let prior: { index: number; page: number; bottom: number; after: number } | undefined;
      for (const [i, p] of paras.entries()) {
        const owner = printedOwner(p.inner);
        if (!owner) continue;
        const value = owner.text;
        const row = match(value);
        const definition = shapes.get(Number(/\bparaPrIDRef="(\d+)"/.exec(p.open)?.[1]));
        if (!row || !definition || Math.abs(row.sample.width - width) > 10) continue;
        const { sample } = row;
        const pictureSize = 'image' in owner ? owner.image : undefined;
        const sourcePicture = sample.inline ?? sample.square;
        if (
          sourcePicture
            ? !pictureSize ||
              pictureSize.square !== !!sample.square ||
              Math.abs(pictureSize.width - sourcePicture.width) > 75 ||
              Math.abs(pictureSize.height - sourcePicture.height) > 75
            : pictureSize
        )
          continue;
        if (
          sample.square &&
          (!pictureSize ||
            pictureSize.right !== sample.square.right ||
            !(Math.abs(pictureSize.offset - sample.square.offset) <= 1) ||
            !sample.clearance)
        )
          continue;
        const shape = flowShape(definition);
        // Word's "at least" is a floor, not the rendered pitch. HWP's
        // unswitched representation stores twice the physical units.
        // Restore the measured breaks without replacing that minimum.
        const minimum =
          shape[5] === 3 &&
          !sample.list &&
          sample.lines.length > 1 &&
          shape[6] > 0 &&
          shape[6] <= sample.pitch * (definition.includes('<hp:default>') ? 1 : 2) + 5;
        const fixedPicture =
          sourcePicture &&
          shape[5] === 1 &&
          Math.abs(shape[6] - sample.pitch * (definition.includes('<hp:default>') ? 1 : 2)) <= 10;
        if (!shape.every(Number.isFinite) || (shape[5] !== 0 && !minimum && !fixedPicture)) continue;
        if (sample.square && shape.slice(0, 3).some(Boolean)) continue;
        const list = sample.list;
        const sides = list
          ? [list.marker - list.left, list.marker, 0]
          : sample.clearance && shape.slice(0, 3).every((v) => !v)
            ? [0, ...sample.clearance]
            : shape.slice(0, 3);
        const rows = printedLines(value, row, sides, owner.offsets);
        if (!rows) continue;
        let before = list?.before ?? shape[3];
        // Replace only the paste engine’s default leading for "normal".
        const inferred = shape[5] === 0 && shape[6] === 160 ? sample.normalLine : undefined;
        const after = list?.after ?? shape[4] + (inferred?.borderGap ?? 0);
        const gapLine =
          sample.inline &&
          !before &&
          i &&
          paras[i - 1].start >= at &&
          !styles.hard(paras[i - 1]) &&
          printedText(paras[i - 1].inner)?.text === ''
            ? paras[i - 1]
            : undefined;
        if ((sample.leading || gapLine) && sample.page < doc.pageCount() && !prior) {
          // HTML paste can strip leading breaks or the empty line's strut after a title.
          // Restore only the missing vertical gap, never another text run.
          const run = nativeBodyRuns(doc, sample.page).find(
            (r) => r.secIdx === s && !r.cellPath?.length && r.paraIdx === i && r.text.trim(),
          );
          const page = JSON.parse(doc.getPageInfo(sample.page));
          const missing = run && Math.round(sample.top - (run.y - page.marginTop - page.marginHeader) * 75);
          if (missing && missing > 0 && missing < sample.pitch * 8) {
            if (gapLine) {
              // Keep one space-after on the empty paragraph. Splitting
              // the gap between adjacent margins loses the smaller one
              // when the DOCX reader collapses them again.
              const old = styles.shape(gapLine.open);
              if (old && old[4] >= 0 && old[4] + missing < 30000) {
                updated += content.slice(at, gapLine.start) + styles.apply(gapLine.open, old[3], old[4] + missing);
                at = gapLine.start + gapLine.open.length;
              }
            } else before += missing;
          }
        }
        // Adjacent Word paragraphs share the larger gap. Native addends
        // must not count the preceding space-after twice.
        if (prior && prior.index + 1 === i && prior.page === sample.page && prior.after > 0 && before > 0) {
          const gap = sample.top - prior.bottom;
          if (Math.abs(gap - Math.max(before, prior.after)) <= 10) before = Math.max(0, before - prior.after);
        }
        const open = styles.apply(
          p.open,
          before,
          after,
          sample.square || ((minimum || fixedPicture) && !sample.clearance) ? undefined : sides,
          minimum || fixedPicture
            ? undefined
            : {
                hard: +styles.hard(p),
                kind: 0,
                value: list || inferred ? Math.round((sample.pitch * 100) / sample.font) : shape[6],
              },
          sample.align,
        );
        prior = {
          index: i,
          page: sample.page,
          bottom: sample.top + sample.pitch * (sample.lines.length - 1) + (sample.inline?.advance ?? sample.pitch),
          after,
        };
        let body = p.inner.replace(bodyLines, '');
        if (sample.square && pictureSize && before) {
          // The Word anchor starts at the text. With stored HWP line
          // positions the paragraph anchor includes space-before.
          body = body.replace(/<hp:pos\b[^>]*>/, (tag) => attributes(tag, { vertOffset: pictureSize.y + before }));
        }
        const tabs = sample.tabs;
        if (tabs && !owner.offsets.length && tabs.length === value.split('\t').length - 1) {
          let tab = 0;
          body = body.replace(/<hp:tab\b[^>]*\/>/g, (t) => attributes(t, { width: tabs[tab++] }));
        }
        updated += content.slice(at, p.start) + open + body + rows + '</hp:p>';
        at = p.end;
        const picture = paras[i + 1],
          box = sample.nextImage;
        if (picture && box && !styles.hard(picture) && !picture.open.includes('columnBreak="1"')) {
          const size = /<hp:sz\b[^>]*>/.exec(picture.inner)?.[0] ?? '';
          const w = Number(/\bwidth="(\d+)"/.exec(size)?.[1]);
          const h = Number(/\bheight="(\d+)"/.exec(size)?.[1]);
          if (Math.abs(w - box.width) <= 75 && Math.abs(h - box.height) <= 75) {
            const changed = pictureFollowingGrid(picture.inner, box.top, height);
            if (changed) {
              updated += content.slice(at, picture.start) + picture.open + changed + '</hp:p>';
              at = picture.end;
            }
          }
        }
        expected.set(s + '/' + i, row);
      }
      if (at) files[key] = strToU8(updated + content.slice(at));
    }
    if (!expected.size) return doc;
    files[header] = strToU8(styles.finish());
    next = new Core(zipSync(files, { level: 1 }));
    const fitted = fitInk(Core, next, expected);
    if (fitted) {
      next.free();
      next = fitted;
    }
    const baseline = new Core(format === 'hwp' ? doc.exportHwp() : doc.exportHwpx());
    try {
      const check = new Core(format === 'hwp' ? next.exportHwp() : next.exportHwpx());
      try {
        const before = proof(baseline, expected),
          after = proof(check, expected);
        if (
          check.getSectionCount() !== baseline.getSectionCount() ||
          Math.abs(check.pageCount() - pages) > Math.abs(baseline.pageCount() - pages) ||
          after.payload !== before.payload ||
          after.overflow > before.overflow ||
          after.wrong > before.wrong ||
          after.wraps < before.wraps ||
          (after.wraps === before.wraps && after.wrong === before.wrong && after.drift >= before.drift)
        )
          return doc;
        const result = next;
        next = undefined;
        return result;
      } finally {
        check.free();
      }
    } finally {
      baseline.free();
    }
  } catch {
    return doc;
  } finally {
    next?.free();
  }
}

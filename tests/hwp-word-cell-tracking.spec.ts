import { expect, test } from '@playwright/test';
import { Document, Packer, Paragraph } from 'docx';

test('foreign Word defaults keep Korean words together without changing unrelated text', async ({ page }) => {
  const input = await Packer.toBuffer(new Document({ sections: [{ children: [
    new Paragraph('가나다라마 바사아자차 카타파하바다이야기'), new Paragraph('normal Latin paragraph'), new Paragraph('かなの文章'),
  ] }] }));
  await page.goto('/');
  const result = await page.evaluate(async bytes => {
    const { importFile, exportDocx } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const styles = [];
    let file = new File([new Uint8Array(bytes)], 'foreign.docx');
    for (let i = 0; i < 2; i++) {
      const loaded = await importFile(file);
      const div = document.createElement('div'); div.innerHTML = loaded.html!;
      styles.push([...div.querySelectorAll('p')].map(p => p.style.wordBreak));
      if (!i) file = new File([await exportDocx({ ...loaded.document, content: parseDocumentHtml(loaded.html!) })], 'again.docx');
    }
    return styles;
  }, [...input]);
  expect(result).toEqual([['keep-all', '', ''], ['keep-all', '', '']]);
});

test('a verified DotumChe cell uses editable spacing and rejects stale measurements', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { W } = await import('/src/docx-format.ts');
    const { projectHwpWordTracking, restoreHwpWordTracking } = await import('/src/hwp-word-cell-tracking.ts');
    const { hwpSourceSpacesNamespace: A, hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const text = '가나다라마바아자차카타파하늘빛두번째줄';
    const wrap = { fingerprint: hwpWrapFingerprint(text), ends: [15, text.length], cellWidth: { outer: 200, text: 2960 / 15 } };
    const make = () => {
      const xml = '<w:tbl xmlns:w="' + W + '" xmlns:wsa="' + A + '" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        '<w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="3000"/>' +
        '<w:tcMar><w:left w:w="20"/><w:right w:w="20"/></w:tcMar></w:tcPr>' +
        '<w:p wsa:fixed="1" mc:Ignorable="wsa" mc:PreserveAttributes="wsa:fixed wsa:wrap">' +
        '<w:pPr><w:wordWrap w:val="0"/><w:spacing w:lineRule="exact" w:line="250"/><w:jc w:val="left"/></w:pPr>' +
        '<w:r><w:rPr><w:rFonts w:ascii="돋움체" w:hAnsi="돋움체" w:eastAsia="돋움체"/><w:sz w:val="20"/></w:rPr>' +
        '<w:t xml:space="preserve">' + text + '</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      const p = doc.getElementsByTagNameNS(W, 'p')[0];
      p.setAttributeNS(A, 'wsa:wrap', JSON.stringify(wrap));
      const tag = (name: string) => doc.getElementsByTagNameNS(W, name)[0];
      return { doc, p, tag };
    };
    const changes = {
      column: ({ tag }: ReturnType<typeof make>) => tag('tcW').setAttributeNS(W, 'w:w', '3200'),
      font: ({ tag }: ReturnType<typeof make>) => tag('rFonts').setAttributeNS(W, 'w:eastAsia', '돋움'),
      text: ({ tag }: ReturnType<typeof make>) => { tag('t').textContent += '편집'; },
      words: ({ tag }: ReturnType<typeof make>) => tag('wordWrap').setAttributeNS(W, 'w:val', '1'),
      auto: ({ tag }: ReturnType<typeof make>) => tag('tblLayout').setAttributeNS(W, 'w:type', 'autofit'),
      glyphs: ({ tag }: ReturnType<typeof make>) => tag('rPr').append(document.createElementNS(W, 'w:w')),
    };
    const ignored: string[] = [];
    for (const [key, alter] of Object.entries(changes)) {
      const item = make(); alter(item); await projectHwpWordTracking(item.doc);
      if (!item.p.hasAttributeNS(A, 'tracking')) ignored.push(key);
    }
    const { doc, p, tag } = make();
    const spacing = () => [...p.getElementsByTagNameNS(W, 'r')].map(r =>
      r.getElementsByTagNameNS(W, 'spacing')[0]?.getAttributeNS(W, 'val') ?? null);
    // A 15-character line with 2960 twips of room lands exactly on the
    // five-twip threshold at -3. A separately rounded hanging indent needs
    // another twip of clearance. A change back to -3 in Word is an edit.
    const hanging = [];
    for (const mode of ['new', 'edited', 'legacy']) {
      const item = make(), ind = item.doc.createElementNS(W, 'w:ind');
      ind.setAttributeNS(W, 'w:left', '15');
      ind.setAttributeNS(W, 'w:hanging', '15');
      item.tag('pPr').append(ind);
      item.p.setAttributeNS(A, 'wsa:wrap', JSON.stringify({ ...wrap, cellWidth: { outer: 200, text: 2945 / 15 } }));
      await projectHwpWordTracking(item.doc);
      const spacing = () => item.tag('rPr').getElementsByTagNameNS(W, 'spacing')[0];
      const saved = spacing()?.getAttributeNS(W, 'val');
      if (mode !== 'new') spacing().setAttributeNS(W, 'w:val', '-3');
      if (mode === 'legacy') item.p.setAttributeNS(A, 'wsa:tracking', '[null,null]');
      restoreHwpWordTracking(item.p);
      hanging.push([saved, spacing()?.getAttributeNS(W, 'val') ?? null, item.p.hasAttributeNS(A, 'wrap')]);
    }
    const stages = [];
    for (let i = 0; i < 2; i++) {
      await projectHwpWordTracking(doc);
      stages.push({ spacing: spacing(), text: p.textContent, breaks: doc.getElementsByTagNameNS(W, 'br').length });
      restoreHwpWordTracking(p); stages.push({ spacing: spacing(), text: p.textContent });
    }
    await projectHwpWordTracking(doc);
    tag('rPr').getElementsByTagNameNS(W, 'spacing')[0].setAttributeNS(W, 'w:val', '6');
    restoreHwpWordTracking(p);
    await projectHwpWordTracking(doc);
    return { stages, text, ignored, hanging, changed: spacing(), stale: p.hasAttributeNS(A, 'wrap') };
  });
  const projected = { text: result.text, spacing: ['-3', null], breaks: 0 };
  const original = { text: result.text, spacing: [null, null] };
  expect(result.stages).toEqual([projected, original, projected, original]);
  expect(result.ignored).toEqual(['column', 'font', 'text', 'words', 'auto', 'glyphs']);
  expect(result.hanging).toEqual([['-4', null, true], ['-4', '-3', false], ['-4', null, true]]);
  expect(result.changed).toEqual(['6', null]);
  expect(result.stale).toBe(false);
});

test('proportional HWP text uses measured spaces only on a verified Windows page', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { W } = await import('/src/docx-format.ts');
    const { projectHwpWordTracking, restoreHwpWordTracking } = await import('/src/hwp-word-cell-tracking.ts');
    const { hwpSourceSpacesNamespace: A, hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { useWindowsHwpMetrics } = await import('/src/hwp/layout-platform.ts');
    const first = '가 나 다 라 마 바 사 아 자차카타파하', text = first + '다음줄입니다';
    const make = (section = '', width = 6440) => {
      const xml = '<w:document xmlns:w="' + W + '" xmlns:wsa="' + A + '" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        '<w:body><w:p wsa:fixed="1" mc:Ignorable="wsa" mc:PreserveAttributes="wsa:fixed wsa:wrap">' +
        '<w:pPr><w:wordWrap w:val="0"/><w:spacing w:lineRule="exact" w:line="250"/><w:jc w:val="left"/></w:pPr>' +
        '<w:r><w:rPr><w:rFonts w:ascii="바탕" w:hAnsi="바탕" w:eastAsia="바탕"/><w:sz w:val="20"/></w:rPr>' +
        '<w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>' + section + '<w:sectPr><w:pgSz w:w="' + width + '"/>' +
        '<w:pgMar w:left="1400" w:right="1400" w:gutter="0"/></w:sectPr></w:body></w:document>';
      const body = new DOMParser().parseFromString(xml, 'application/xml');
      const p = body.getElementsByTagNameNS(W, 'p')[0];
      const wrap = { fingerprint: hwpWrapFingerprint(text), ends: [14, 20], bodyWidth: 3640 / 15 };
      p.setAttributeNS(A, 'wsa:wrap', JSON.stringify(wrap));
      return { body, p };
    };
    const skipped = [];
    for (const { body, p } of [make('<w:sectPr/>'), make('', 6460), make('<w:sectPr><w:cols w:num="2"/></w:sectPr>')]) {
      await projectHwpWordTracking(body);
      skipped.push(!p.hasAttributeNS(A, 'tracking'));
    }
    const { body, p } = make();
    const spacing = () => Array.from(p.getElementsByTagNameNS(W, 'r'), r => {
      const s = r.getElementsByTagNameNS(W, 'spacing')[0];
      return [r.textContent, s?.getAttributeNS(W, 'val') ?? null];
    });
    await projectHwpWordTracking(body);
    const projected = spacing();
    const wasProjected = p.hasAttributeNS(A, 'tracking');
    restoreHwpWordTracking(p);
    const restored = spacing().every(([, s]) => !s);
    await projectHwpWordTracking(body);
    const repeated = JSON.stringify(spacing()) === JSON.stringify(projected);
    const ctx = document.createElement('canvas').getContext('2d')!;
    ctx.font = '1024px 바탕';
    const eligible = useWindowsHwpMetrics() && ctx.measureText(' ').width === 341 && ctx.measureText('가').width === 1024;
    return { skipped, restored, repeated, eligible, wasProjected, spaceRuns: projected.filter(([s]) => s === ' ').length,
      plain: p.textContent === text, fallback: projected.length === 1 && projected[0][1] === null };
  });
  expect(result.skipped).toEqual([true, true, true]);
  expect(result.plain && result.restored && result.repeated).toBe(true);
  expect(result.wasProjected).toBe(result.eligible);
  if (result.eligible) expect(result.spaceRuns).toBe(8);
  else expect(result.fallback).toBe(true);
});

test('unchanged Word tracking survives a save without the Windows fonts but cannot override an edit', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { W, all, child, val } = await import('/src/docx-format.ts');
    const { projectHwpWordTracking, restoreHwpWordTracking } = await import('/src/hwp-word-cell-tracking.ts');
    const { hwpSourceSpacesNamespace: A, hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const text = '가 나 다 라 마 바 사 아 자차카타파하다음줄입니다';
    // The eight gaps in this exported Batang line each gained 33 twips.
    // Supply the actual Word runs so the reader test runs on any OS.
    const parts = text.split(/( )/);
    const runs = parts.map(part =>
      '<w:r><w:rPr><w:rFonts w:ascii="바탕" w:hAnsi="바탕" w:eastAsia="바탕"/>' +
      (part === ' ' ? '<w:spacing w:val="33"/>' : '') +
      '<w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">' + part + '</w:t></w:r>').join('');
    const xml = '<w:document xmlns:w="' + W + '" xmlns:wsa="' + A + '" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      '<w:body><w:p wsa:fixed="1" mc:Ignorable="wsa" mc:PreserveAttributes="wsa:fixed wsa:wrap wsa:tracking">' +
      '<w:pPr><w:wordWrap w:val="0"/><w:spacing w:lineRule="exact" w:line="250"/><w:jc w:val="left"/></w:pPr>' +
      runs + '</w:p><w:sectPr><w:pgSz w:w="6440"/><w:pgMar w:left="1400" w:right="1400" w:gutter="0"/></w:sectPr></w:body></w:document>';
    async function save(mode: string) {
      const body = new DOMParser().parseFromString(xml, 'application/xml');
      const p = all(body, 'p')[0];
      const wrap = { fingerprint: hwpWrapFingerprint(text), ends: [14, 20], bodyWidth: 3640 / 15 };
      p.setAttributeNS(A, 'wsa:wrap', JSON.stringify(wrap));
      p.setAttributeNS(A, 'wsa:tracking', JSON.stringify(parts.map(() => null)));
      const widths = () => all(p, 'r').map((r: Element) => val(child(child(r, 'rPr'), 'spacing'))).filter(Boolean);
      if (mode === 'external') all(p, 'spacing')[1].setAttributeNS(W, 'w:val', '34');
      restoreHwpWordTracking(p);
      const restored = widths();
      if (mode === 'external') return restored;
      if (restored.length) throw Error('Verified Word spacing was not restored');
      // The editor can coalesce runs with identical properties.
      const first = all(p, 'r')[0];
      for (const r of all(p, 'r').slice(1)) r.remove();
      child(first, 't')!.textContent = mode === 'text' ? text.replace('가', '사') : text;
      if (mode === 'width') all(body, 'pgSz')[0].setAttributeNS(W, 'w:w', '6441');
      if (mode === 'font') for (const name of ['ascii', 'hAnsi', 'eastAsia'])
        all(first, 'rFonts')[0].setAttributeNS(W, 'w:' + name, 'Batang');
      if (mode === 'tracking') {
        const spacing = body.createElementNS(W, 'w:spacing');
        spacing.setAttributeNS(W, 'w:val', '-4');
        child(first, 'rPr')!.append(spacing);
      }
      if (mode === 'unverified') restoreHwpWordTracking(p);
      await projectHwpWordTracking(body);
      if (p.getAttributeNS(A, 'wrap')?.includes('wordSpacingProof')) throw Error('An editor proof leaked into Word');
      return widths();
    }
    const results = [];
    for (const platform of ['darwin', 'linux', 'android', 'win32']) {
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const checked = [];
      for (const mode of ['unchanged', 'width', 'text', 'font', 'tracking', 'external']) checked.push(await save(mode));
      if (platform !== 'win32') checked.push(await save('unverified'));
      results.push(checked);
    }
    return results;
  });
  for (const cases of result) {
    expect(cases.slice(0, 6)).toEqual([Array(8).fill('33'), [], [], [], ['-4'], ['34', ...Array(7).fill('33')]]);
    if (cases.length === 7) expect(cases[6]).toEqual([]);
  }
});

test('a verified Word spacing proof is independent of the original nested table height', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { sealHwpRowReserves, printedHwpContainerHeight, inlineContainerHeight } = await import('/src/hwp-row-reserve.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const samples = [];
    for (const kind of [2, 3]) {
      const root = document.createElement('div');
      root.innerHTML = '<table style="border-collapse:collapse"><tbody><tr style="height:300px">' +
        '<td colwidth="300" style="vertical-align:top"><p>가나다라마바사아자차</p>' +
        '<table><tbody><tr><td><p>표</p></td></tr></tbody></table></td></tr></tbody></table>';
      document.body.append(root);
      const table = root.querySelector('table')!, row = table.rows[0], p = row.querySelector('p')!;
      row.dataset.rowSplit = kind === 2 ? 'allow' : 'avoid';
      row.dataset.hwpRowReserve = kind + ' 300 250';
      const width = { outer: 300, text: 280 };
      const original = { fingerprint: hwpWrapFingerprint(p.textContent!), ends: [5, 10], cellWidth: width };
      p.dataset.hwpSourceWrap = JSON.stringify(original);
      sealHwpRowReserves(root);
      const height = () => (kind === 2 ? printedHwpContainerHeight(row) : inlineContainerHeight(table)) ?? null;
      const previous = height();
      const reopened = { ...original, wordSpacingProof: 'a12b34c56d78e90f' };
      function measure(changes: Record<string, unknown>) {
        p.dataset.hwpSourceWrap = JSON.stringify({ ...reopened, ...changes });
        return height();
      }
      // Preserve all original geometry and reject malformed or edited evidence.
      const heights = [previous, measure({}), measure({ ends: [6, 10] }),
        measure({ cellWidth: { ...width, text: 271 } }), measure({ wordSpacingProof: 'broken' })];
      p.textContent += '가';
      samples.push([...heights, measure({})]);
      root.remove();
    }
    return samples;
  });
  for (const heights of results) expect(heights).toEqual([250, 250, null, null, null, null]);
});

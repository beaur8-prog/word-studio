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
      const item = make(); alter(item); projectHwpWordTracking(item.doc);
      if (!item.p.hasAttributeNS(A, 'tracking')) ignored.push(key);
    }
    const { doc, p, tag } = make();
    const spacing = () => [...p.getElementsByTagNameNS(W, 'r')].map(r =>
      r.getElementsByTagNameNS(W, 'spacing')[0]?.getAttributeNS(W, 'val') ?? null);
    const stages = [];
    for (let i = 0; i < 2; i++) {
      projectHwpWordTracking(doc);
      stages.push({ spacing: spacing(), text: p.textContent, breaks: doc.getElementsByTagNameNS(W, 'br').length });
      restoreHwpWordTracking(p); stages.push({ spacing: spacing(), text: p.textContent });
    }
    projectHwpWordTracking(doc);
    tag('rPr').getElementsByTagNameNS(W, 'spacing')[0].setAttributeNS(W, 'w:val', '6');
    restoreHwpWordTracking(p);
    projectHwpWordTracking(doc);
    return { stages, text, ignored, changed: spacing(), stale: p.hasAttributeNS(A, 'wrap') };
  });
  const projected = { text: result.text, spacing: ['-3', null], breaks: 0 };
  const original = { text: result.text, spacing: [null, null] };
  expect(result.stages).toEqual([projected, original, projected, original]);
  expect(result.ignored).toEqual(['column', 'font', 'text', 'words', 'auto', 'glyphs']);
  expect(result.changed).toEqual(['6', null]);
  expect(result.stale).toBe(false);
});

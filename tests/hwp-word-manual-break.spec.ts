import { test, expect } from '@playwright/test';
import { Document, Packer, Paragraph, TextRun, AlignmentType } from 'docx';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { saveWordAndReadModel } from './word-save';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

test('HWP keeps short justified lines natural at manual breaks without inserting another paragraph', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async W => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile, validateDocument } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const create = (html: string) => importEditableHwp({ html, page: defaultPage, warnings: [] }, 'sample.hwp');
    const label = '<p style="text-align:justify">6. 임  금<br>다음 줄</p>';
    const natural = create(label);
    const samples = [natural, create('<table><tr><td>' + label + '</td></tr></table>'),
      create('<p style="text-align:justify">이 문장은 자동으로 줄이 넘어갑니다.</p>'),
      create('<p style="text-align:left">왼쪽<br>정렬</p>'),
      create('<p style="text-align:justify"><br>첫 줄이 비어 있음</p>')];
    const native = samples.map(doc => doc.wordDoNotExpandShiftReturn === true);
    const validation = [undefined, true, false, 'yes', null, 1].map(wordDoNotExpandShiftReturn => {
      try { validateDocument({ ...natural, wordDoNotExpandShiftReturn }); return true; } catch { return false; }
    });
    const rounds = [];
    for (let doc of samples.slice(0, 2)) for (let save = 0; save < 2; save++) {
      const bytes = await (await exportDocx(doc)).arrayBuffer(), zip = await JSZip.loadAsync(bytes);
      const xml = async (part: string) => new DOMParser().parseFromString(
        await zip.file('word/' + part + '.xml').async('string'), 'application/xml');
      const settings = await xml('settings'), body = await xml('document');
      const flags = [...settings.getElementsByTagNameNS(W, 'doNotExpandShiftReturn')];
      const breaks = [...body.getElementsByTagNameNS(W, 'br')];
      const p = [...body.getElementsByTagNameNS(W, 'p')].filter(node => !!node.textContent?.trim());
      const file = await importFile(new File([bytes], 'sample.docx'));
      doc = validateDocument({ ...file.document, content: parseDocumentHtml(file.html) });
      rounds.push({ flags: flags.map(el => [el.parentElement!.localName, el.getAttributeNS(W, 'val')]),
        breaks: breaks.map(el => el.getAttributeNS(W, 'type') ?? 'textWrapping'),
        paragraphs: p.map(el => el.textContent), reloaded: doc.wordDoNotExpandShiftReturn });
    }
    return { native, validation, rounds };
  }, W);
  expect(result.native).toEqual([true, true, false, false, false]);
  expect(result.validation).toEqual([true, true, true, false, false, false]);
  expect(result.rounds).toEqual(Array(4).fill({ flags: [['compat', null]], breaks: ['textWrapping'],
    paragraphs: ['6. 임  금다음 줄'], reloaded: true }));
});

test('ordinary Word files preserve explicit on, off and absent values across editor changes', async ({ page }) => {
  test.setTimeout(90000);
  await page.goto('/');
  const seed = await Packer.toBuffer(new Document({
    compatibility: { doNotExpandShiftReturn: true, suppressBottomSpacing: true, wrapTrailSpaces: true },
    sections: [{ children: [new Paragraph({ alignment: AlignmentType.JUSTIFIED,
      children: [new TextRun('항목'), new TextRun({ break: 1, text: '설명' })] })] }],
  }));
  for (const [name, value] of [['on', true], ['off', false], ['absent', undefined]] as const) {
    const zip = await JSZip.loadAsync(seed);
    const settings = await zip.file('word/settings.xml')!.async('string');
    expect(settings).toContain('<w:doNotExpandShiftReturn/>');
    zip.file('word/settings.xml', settings.replace('<w:doNotExpandShiftReturn/>', value === undefined
      ? '' : '<q:doNotExpandShiftReturn xmlns:q="' + W + '" q:val="' + name + '"/>'));
    await page.locator('input[type=file]').first().setInputFiles({ name: name + '.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
    await expect(page.getByRole('textbox', { name: '문서 제목', exact: true })).toHaveValue(name);
    const pending = page.waitForEvent('download');
    const model = await saveWordAndReadModel(page);
    expect(model.wordDoNotExpandShiftReturn).toBe(value);
    const result = await JSZip.loadAsync(await readFile(await (await pending).path()));
    const saved = await result.file('word/settings.xml')!.async('string');
    expect(saved).toContain('<w:wrapTrailSpaces');
    if (value === undefined) expect(saved).not.toContain('doNotExpandShiftReturn');
    else {
      expect(saved).toContain(value ? '<w:doNotExpandShiftReturn/>' : '<w:doNotExpandShiftReturn w:val="false"/>');
      expect(saved.indexOf('doNotExpandShiftReturn')).toBeLessThan(saved.indexOf('suppressBottomSpacing'));
    }
  }
});

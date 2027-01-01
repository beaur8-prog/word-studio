import { expect, test } from '@playwright/test';
import { stageLargeRaster } from '../src/hwp/native-bitmap-paste';

test('a large JPEG skips APP payloads, fill bytes and rejects truncated frames', () => {
  const raster = (data: number[]) => {
    const b64 = Buffer.from([...data, ...new Array(128).fill(0)]).toString('base64');
    return stageLargeRaster('<img src="data:image/jpeg;base64,' + b64 + '" width="50" height="80">', 80, 3)?.raster;
  };
  const prefix = [0xff, 0xd8, 0xff, 0xe1, 0, 6, 0xff, 0xc0, 0, 0];
  const frame = [0xff, 0xff, 0xc2, 0, 11, 8, 1, 0, 1, 28, 1, 1, 17, 0];
  expect(raster([...prefix, ...frame])).toMatchObject({ format: 'jpg', width: 284, height: 256 });
  expect(raster([...prefix, 0xff, 0xda, ...frame])).toBeUndefined();
  expect(raster([...prefix, 0xff, 0xe1, 0, 1, ...frame])).toBeUndefined();
  expect(raster([...prefix, 0xff, 0xe1, 255, 254, ...frame])).toBeUndefined();
  expect(raster([...prefix, 0xff, 0xc0, 0, 5, 8, 0, 1])).toBeUndefined();
});
test('a photographic JPEG larger than the native paste budget stays byte-identical, editable and inline', async ({
  page,
}) => {
  test.setTimeout(90000);
  await page.goto('/');
  const output = await page.evaluate(async () => {
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { exportEditableHwp } = await import('/src/hwp/editing.ts');
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const canvas = document.createElement('canvas');
    canvas.width = 1700;
    canvas.height = 1500;
    const ctx = canvas.getContext('2d')!;
    const raw = ctx.createImageData(canvas.width, canvas.height);
    let seed = 83;
    for (let i = 0; i < raw.data.length; i++) {
      seed = (Math.imul(1664525, seed) + 1013904223) >>> 0;
      raw.data[i] = i % 4 === 3 ? 255 : seed >>> 24;
    }
    ctx.putImageData(raw, 0, 0);
    const src = canvas.toDataURL('image/jpeg', 0.96);
    const html =
      '<p>위쪽</p><p><img data-inline-image="true" width="170" height="150" src="' +
      src +
      '" alt="검증용 사진"></p><p>아래쪽</p>';
    const doc = {
      format: 'word-studio',
      version: 1,
      title: '그림',
      comments: [],
      updatedAt: new Date().toISOString(),
      page: { size: 'A4', orientation: 'portrait', margin: 20, header: '', footer: '', pageNumbers: false },
      content: parseDocumentHtml(html),
    };
    const opened = await importFile(new File([await exportDocx(doc)], 'local.docx'));
    const word = opened.html ? { ...opened.document, content: parseDocumentHtml(opened.html) } : opened.document;
    const results = [];
    for (const format of ['hwpx', 'hwp'] as const) {
      const saved = await exportEditableHwp(word, format);
      const reader = new HwpReaderSession();
      try {
        const { count } = await reader.open(new File([saved.blob], 'copy.' + format));
        const root = document.createElement('div');
        root.innerHTML = (await reader.editable()).html;
        const img = root.querySelector('img');
        results.push({
          count,
          images: root.querySelectorAll('img').length,
          same: img?.getAttribute('src')?.split(',')[1] === src.split(',')[1],
          width: img?.width,
          height: img?.height,
          wrapped: img?.hasAttribute('data-image-floating'),
          text: root.textContent?.replace(/\s+/g, ''),
        });
      } finally {
        reader.close();
      }
    }
    return { length: src.length, results };
  });
  expect(output.length).toBeGreaterThan(2000000);
  expect(output.results).toHaveLength(2);
  for (const result of output.results)
    expect(result).toEqual({
      count: 1,
      images: 1,
      same: true,
      width: 170,
      height: 150,
      wrapped: false,
      text: '위쪽아래쪽',
    });
});

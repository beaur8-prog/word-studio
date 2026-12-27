import { expect, test } from '@playwright/test';

// Change the platform gates only. This checks the DOCX content on each
// handoff, not the shaping engines or installed fonts of the other OSes.
for (const fixture of ['standard-lease.hwp', 'deposit-guarantee-consent.hwp', 'public/01-employment-contract.hwp']) {
  test(`Word spacing survives five saves across platform branches in ${fixture}`, async ({ page }) => {
    test.setTimeout(120000);
    await page.goto('/');
    const rounds = await page.evaluate(async path => {
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const { importEditableHwp } = await import('/src/hwp/editing.ts');
      const { exportDocx, importFile, validateDocument } = await import('/src/document-io.ts');
      const { parseDocumentHtml } = await import('/src/extensions.ts');
      const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
      const { isAndroidRuntime } = await import('/src/android/platform.ts');
      const { useWindowsHwpMetrics } = await import('/src/hwp/layout-platform.ts');
      const { hwpSourceSpacesNamespace: A } = await import('/src/hwp-text-advances.ts');
      const { all, child, val } = await import('/src/docx-format.ts');
      const response = await fetch('/tests/fixtures/hwp/' + path);
      if (!response.ok) throw Error('Missing public form ' + path);
      const file = new File([await response.blob()], path.split('/').at(-1)!);
      const session = new HwpReaderSession();
      let saved: Blob;
      try {
        await session.open(file);
        saved = await exportDocx(await importEditableHwp(await session.editable(), file.name));
      } finally { session.close(); }
      const inspect = async () => {
        const zip = await JSZip.loadAsync(await saved.arrayBuffer());
        const xml = await zip.file('word/document.xml')!.async('string');
        const doc = new DOMParser().parseFromString(xml, 'application/xml');
        if (doc.querySelector('parsererror') || xml.includes('wordSpacingProof')) throw Error('Unexpected Word markup');
        const projected = all(doc, 'p').filter((p: Element) => p.hasAttributeNS(A, 'tracking')).map((p: Element) => [
          p.textContent, JSON.parse(p.getAttributeNS(A, 'wrap')!).ends,
          all(p, 'r').flatMap((r: Element) => Array.from(r.textContent ?? '', () => val(child(child(r, 'rPr'), 'spacing')))),
        ]);
        const bytes = new TextEncoder().encode(JSON.stringify(projected));
        const digest = Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)));
        return { count: projected.length, digest };
      };
      const host = navigator.platform, ua = navigator.userAgent;
      const result = [await inspect()];
      for (const platform of [host, 'MacIntel', 'Linux x86_64', 'Linux armv8l', host]) {
        const tablet = platform === 'Linux armv8l';
        Object.defineProperty(navigator, 'platform', { value: platform, configurable: true });
        Object.defineProperty(navigator, 'userAgent', { value: tablet ? 'Mozilla/5.0 (Linux; Android 14; Tablet)' : ua, configurable: true });
        if (isAndroidRuntime() !== tablet || useWindowsHwpMetrics() !== /^Win(32|64)$/i.test(platform))
          throw Error('Unexpected branch for ' + platform);
        const opened = await importFile(new File([saved], 'public.docx'));
        const doc = validateDocument({ ...opened.document, content: parseDocumentHtml(opened.html!) });
        saved = await exportDocx(doc);
        result.push(await inspect());
      }
      return result;
    }, fixture);
    await test.info().attach('projected-paragraphs', { body: JSON.stringify(rounds.map(r => r.count)), contentType: 'application/json' });
    for (const round of rounds.slice(1)) expect(round).toEqual(rounds[0]);
  });
}

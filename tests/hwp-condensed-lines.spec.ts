import { expect, test } from '@playwright/test';

test('compact Latin paragraphs use live line evidence without inserting breaks or accumulating tracking', async ({
  page,
}) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { markCondensedLines, restoreCondensedLines } = await import('/src/hwp/condensed-lines.ts');
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    const { parseFlowLine } = await import('/src/hwp-flow-line.ts');
    const canvas = document.createElement('canvas').getContext('2d')!;
    canvas.font = '16px monospace';
    const width = Math.round(canvas.measureText('abcd '.repeat(6)).width) + 1;
    const text = 'abcd '.repeat(42).trimEnd();
    const sample = [
      width * 75,
      67000,
      2,
      0,
      1,
      text.length,
      0,
      [
        hwpWrapFingerprint(text),
        [],
        Array.from({ length: 7 }, (_, i) => [i * 30, i * 1500, 1200, 1200, 1000, 300, 0, width * 75, 393216]),
      ],
      [0, 0, 0, 0, 0, 0, 125],
    ];
    const raw = JSON.stringify(sample),
      key = hwpWrapFingerprint('compact');
    const bad = [[0, key], [25, key], [2.5, key], [2, 'bad'], [1, key, 'a'], null].map(
      (x) => !!parseFlowLine(JSON.stringify([...sample, x])),
    );
    const variants = [
      'plain',
      'changed',
      'width',
      'image',
      'table',
      'continued',
      'spacing',
      'split',
      'badkey',
      'edited',
      'br',
      'nofit',
    ];
    const runs = variants.map((mode) => {
      const story = document.createElement('div');
      const p = document.createElement('p');
      p.dataset.hwpFlowLine = raw;
      p.style.cssText = 'margin:0;text-align:justify;font-family:monospace;font-size:16px;line-height:20px';
      p.innerHTML = '<span style="font-family:monospace;font-size:16px;letter-spacing:-1.6px">' + text + '</span>';
      story.append(p);
      const span = p.firstElementChild as HTMLElement;
      const box = {
        y: mode === 'continued' ? 300 : 20,
        top: 20,
        page: 0,
        bottom: 850,
        height: 16,
        width,
        body: mode === 'width' ? width - 40 : width,
        lines: 7,
      };
      if (mode === 'image') p.append(document.createElement('img'));
      if (mode === 'br') p.append(document.createElement('br'));
      if (mode === 'changed') span.textContent = text.replace('a', 'b');
      if (mode === 'nofit') span.style.letterSpacing = '-.1px';
      if (mode === 'table') story.append(document.createElement('table'));
      markCondensedLines(Array.from(story.children) as HTMLElement[], [
        box,
        ...(mode === 'table' ? [{ ...box, lines: 0 }] : []),
      ]);
      fitMeasuredHwpLines(story);
      const delta = parseFlowLine(p.dataset.hwpFlowLine)?.[9]?.[0] || 0;
      const initial = span.style.letterSpacing;
      if (delta) {
        markCondensedLines([p], [box]);
        fitMeasuredHwpLines(story);
        if (span.style.letterSpacing !== initial || p.textContent !== text || p.querySelector('br'))
          throw new Error('lossy adjustment');
        if (mode === 'edited') span.textContent += 'x';
        if (mode === 'spacing') span.style.letterSpacing = '1pt';
        if (mode === 'badkey') p.dataset.hwpFlowLine = JSON.stringify([...sample, [delta, key]]);
        if (mode === 'split') {
          const copy = span.cloneNode(true) as HTMLElement;
          span.textContent = text.slice(0, 54);
          copy.textContent = text.slice(54);
          p.append(copy);
        }
        restoreCondensedLines(story);
        restoreCondensedLines(story);
      }
      return {
        mode,
        adjusted: delta > 0,
        initial,
        spacing: span.style.letterSpacing,
        all: [...p.querySelectorAll('span')].map((s) => s.style.letterSpacing),
      };
    });
    return { bad, runs };
  });
  expect(values.bad).toEqual(Array(6).fill(false));
  expect(values.runs.filter((r) => r.adjusted).map((r) => r.mode)).toEqual([
    'plain',
    'spacing',
    'split',
    'badkey',
    'edited',
  ]);
  for (const r of values.runs) {
    if (r.mode === 'spacing') expect(r.spacing).toBe('1pt');
    else if (['badkey', 'edited'].includes(r.mode)) expect(r.spacing).toBe(r.initial);
    else if (r.mode === 'nofit') expect(r.spacing).toBe('-0.1px');
    else expect(r.all).toEqual(Array(r.mode === 'split' ? 2 : 1).fill('-1.6px'));
  }
});

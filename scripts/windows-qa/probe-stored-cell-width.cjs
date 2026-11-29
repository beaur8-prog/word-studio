'use strict';

// Try the authored width on a disposable copy of each over-wrapped paragraph.
// Compare visible line ends from the reader rather than trusting control offsets.
module.exports = async function probeStoredCellWidth(page, doc, para, control, cells, generation) {
  const normalize = s => s.normalize('NFKC').replace(/\s/gu, '');
  const items = [], paint = new Map();
  for (const {fragments, key: cellText, storedLines} of cells) {
    if (fragments.length !== 1 || !storedLines.length) continue;
    const box = fragments[0], cell = box.cellIdx;
    for (const [index, count] of storedLines.entries()) {
      if (!(count >= 2)) continue;
      const address = JSON.stringify([{controlIndex: control, cellIndex: cell, cellParaIndex: index}]);
      const text = doc.getTextInCellByPath(0, para, address, 0, 0xffffffff);
      const style = JSON.parse(doc.getCellParaPropertiesAt(0, para, control, cell, index));
      if (style.alignment !== 'left' || !(style.indent < 0) || !text.trim()) continue;
      const shapes = JSON.parse(doc.getCharShapeRunsInCellByPath(0, para, address, 0, [...text].length));
      if (shapes.length !== 1) continue;
      const char = JSON.parse(doc.getCellCharPropertiesAtByPath(0, para, address, 0));
      const scale = char.ratios[0];
      if (!(scale >= 50 && scale < 100) || !char.ratios.every(x => x === scale)) continue;
      if (!paint.has(box.pageIndex)) paint.set(box.pageIndex, JSON.parse(doc.getPageTextLayout(box.pageIndex)).runs);
      const glyphs = paint.get(box.pageIndex).filter(r => r.secIdx === 0 && r.parentParaIdx === para &&
        r.cellPath?.length === 1 && r.cellPath[0].controlIndex === control && r.cellPath[0].cellIndex === cell &&
        r.cellPath[0].cellParaIndex === index && r.text);
      if (glyphs.map(r => r.text).join('') !== text) continue;
      const lines = new Map();
      for (const r of glyphs) lines.set(r.y, (lines.get(r.y) ?? '') + r.text);
      if (lines.size !== count) continue;
      items.push({cellText, index, text, scale, hanging: -style.indent, lines: [...lines.values()].map(normalize)});
    }
  }
  const result = await page.locator('.print-layout.preview').evaluate((root, items) => {
    const key = s => s.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu, '');
    const cells = [...root.querySelectorAll('.print-content td')];
    const totals = { compared: 0, extra: 0, scaleRestoresCount: 0, scaleRestoresEnds: 0, exact: [], appliedExact: [] };
    for (const [index, item] of items.entries()) {
      const matches = cells.filter(c => key(c.textContent) === item.cellText);
      if (matches.length !== 1) continue;
      const cell = matches[0], p = cell.querySelectorAll(':scope > p')[item.index];
      if (!p || p.textContent !== item.text) continue;
      const measure = el => {
        const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT), range = document.createRange(), bands = [];
        const bounds = cell.getBoundingClientRect();
        let clipped = false;
        while (walker.nextNode()) {
          const node = walker.currentNode;
          let offset = 0;
          for (const ch of node.data) {
            const at = offset;
            offset += ch.length;
            if (!key(ch)) continue;
            range.setStart(node, at); range.setEnd(node, offset);
            const rect = range.getBoundingClientRect();
            if (!rect.width || !rect.height || rect.left < bounds.left - 1 || rect.right > bounds.right + 1) clipped = true;
            const middle = (rect.top + rect.bottom) / 2, last = bands.at(-1);
            if (!last || Math.abs(last.middle - middle) > rect.height * .45) bands.push({ middle, text: key(ch) });
            else last.text += key(ch);
          }
        }
        return {lines: bands.map(b => b.text), clipped};
      };
      totals.compared++;
      const actual = measure(p);
      if (!actual.clipped && JSON.stringify(actual.lines) === JSON.stringify(item.lines)) {
        totals.exact.push(index);
        if (getComputedStyle(p).transform !== 'none') totals.appliedExact.push(index);
      }
      if (actual.lines.length <= item.lines.length) continue;
      totals.extra++;
      const css = getComputedStyle(p);
      if (css.transform !== 'none' || Math.abs(parseFloat(css.marginLeft) - item.hanging) > .15) continue;
      const copy = p.cloneNode(true), factor = item.scale / 100;
      copy.style.width = 'calc(' + (100 / factor) + '% - ' + (item.hanging / factor) + 'px)';
      copy.style.textIndent = (-item.hanging / factor) + 'px';
      copy.style.transform = 'scaleX(' + factor + ')'; copy.style.transformOrigin = 'left center';
      p.replaceWith(copy);
      try {
        const trial = measure(copy);
        if (!trial.clipped && trial.lines.length === item.lines.length) totals.scaleRestoresCount++;
        if (!trial.clipped && JSON.stringify(trial.lines) === JSON.stringify(item.lines)) totals.scaleRestoresEnds++;
      } finally { copy.replaceWith(p); }
    }
    return totals;
  }, items);
  console.log('WINDOWS_DISPOSABLE_WIDTH_TRIAL ' + JSON.stringify({generation, ...result}));
};

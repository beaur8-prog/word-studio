import { pageMargins, paperDimensions, type PageSettings } from './types';

function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value)
    .filter(([, value]) => value !== undefined).sort(([a], [b]) => a.localeCompare(b))
    .map(([key, value]) => [key, canonical(value)]));
  return value;
}

/** A continuous boundary can share an editable paper frame only when every
 * effective setting, including stories and columns, remains the same. Keep
 * the source boundary in the model and DOCX; this is a view grouping rule. */
export function sameSectionFrameSettings(a: PageSettings, b: PageSettings) {
  if (b.pageNumberStart !== undefined) return false;
  const { breakType: _a, pageNumberStart: _start, ...first } = a, { breakType: _b, ...second } = b;
  return JSON.stringify(canonical(first)) === JSON.stringify(canonical(second));
}

/** Use the same editable page geometry on initial HWP conversion and after
 * DOCX import. HWP already has column groups and physical column breaks. */
export function placeSectionFrames(source: ParentNode, output: HTMLElement, pages: PageSettings[], format: 'hwp' | 'docx') {
  const differentSizes = new Set(pages.map(p => `${p.size}:${p.orientation}`)).size > 1;
  const geometry = (page: PageSettings) => {
    const margins = pageMargins(page);
    return [...paperDimensions(page), margins.top, margins.right, margins.bottom, margins.left]
      .map(value => Math.round(value * 1000)).join(':');
  };
  // Equal paper names can still have different physical dimensions or body
  // margins. Flat editing would keep the first section's page geometry while
  // print correctly changes it. Independent next-page sections need frames.
  // Identical continuous settings share their existing frame. A continuous
  // geometry/story change and parity boundaries keep the existing flat path.
  const compatibleBoundaries = pages.slice(1).every((page, index) =>
    !page.breakType || page.breakType === 'nextPage' ||
    page.breakType === 'continuous' && sameSectionFrameSettings(pages[index], page));
  const separateGeometry = compatibleBoundaries && new Set(pages.map(geometry)).size > 1;
  const sectionFrames = differentSizes || separateGeometry;
  if (format === 'hwp' && !sectionFrames) return;
  let page = pages[0], children: Element[] = [];
  const notes: Element[] = [];
  const flush = () => {
    if (!children.length) return;
    let nodes = children; children = [];
    if (format === 'docx' && (page?.columns?.count || 1) > 1) {
      // A Word page break ends every column on the current sheet. Keeping it
      // inside a CSS multicol box merely advances/extends that box and loses
      // the physical page boundary on reopen. Preserve the section wrapper,
      // but put each break between its column groups.
      const output: Element[] = [];
      let columns: HTMLDivElement | undefined;
      for (const child of nodes) {
        if (child.hasAttribute('data-page-break') || child.hasAttribute('data-section-page')) { columns = undefined; output.push(child); continue; }
        if (!columns) {
          columns = document.createElement('div'); columns.dataset.columnCount = String(page.columns!.count);
          columns.dataset.columnSpace = String(page.columns!.space); columns.dataset.columnBalance = String(page.columns!.balance !== false);
          output.push(columns);
        }
        columns.append(child);
      }
      nodes = output;
    }
    if (sectionFrames && page) {
      const section = document.createElement('div'); section.dataset.sectionContent = JSON.stringify(page); section.append(...nodes); nodes = [section];
    }
    output.append(...nodes);
  };
  for (const element of [...source.children]) {
    if (element.hasAttribute('data-document-note')) { notes.push(element); continue; }
    if (element.hasAttribute('data-section-page')) {
      const next = JSON.parse(element.getAttribute('data-section-page')!) as PageSettings;
      if (sectionFrames && compatibleBoundaries && next.breakType === 'continuous' && sameSectionFrameSettings(page, next)) {
        // Retain the exact standard section boundary inside its shared frame.
        // A later identical continuous section must not disable the geometry
        // change at an earlier independent next-page boundary.
        children.push(element);
      } else { flush(); output.append(element); page = next; }
    }
    else children.push(element);
  }
  flush(); output.append(...notes);
}

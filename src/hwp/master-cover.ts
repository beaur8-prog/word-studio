import type { PageSettings } from '../types';

// A title page can hide the running table but keep the normal footer.
// Creating a new section just for this changes the flow of columns.
export function blankMasterCover(page: PageSettings) {
  if (
    !page.differentFirstPage ||
    page.firstHeader?.trim() ||
    !page.headerHtml?.includes('data-table-anchor=') ||
    (page.differentOddEven && !page.evenHeaderHtml?.includes('data-table-anchor='))
  )
    return false;
  if (
    page.firstHeaderHtml &&
    (!/^\s*<p\b[^>]*>\s*(?:<br\s*\/?>\s*)?<\/p>\s*$/i.test(page.firstHeaderHtml) ||
      /border|background|data-(?:page-number|document-)/i.test(page.firstHeaderHtml))
  )
    return false;
  // pageNumbers is also true when the number lives in a heading.
  // A hidden heading must not force a section break on the title page.
  const generated = (enabled?: boolean, header = '', footer = '') =>
    !!enabled && !/data-page-number=/.test(header + footer);
  const regular = generated(page.pageNumbers, page.headerHtml, page.footerHtml);
  return (
    (page.firstFooter ?? '') === (page.footer ?? '') &&
    (page.firstFooterHtml ?? '') === (page.footerHtml ?? '') &&
    generated(page.firstPageNumbers, page.firstHeaderHtml, page.firstFooterHtml) === regular &&
    (!page.differentOddEven ||
      ((page.evenFooter ?? '') === (page.footer ?? '') &&
        (page.evenFooterHtml ?? '') === (page.footerHtml ?? '') &&
        generated(page.evenPageNumbers, page.evenHeaderHtml, page.evenFooterHtml) === regular))
  );
}

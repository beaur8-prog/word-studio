import { hwpWordSpaceAttribute } from './hwp-word-space';
import { hwpSourceTrackingAttribute } from './hwp/source-tracking';
import { hwpLatinFontAttribute } from './hwp-latin-font';
import { measuredGridAttribute } from './hwp-measured-grid';
import { hwpNativeGridAttribute } from './hwp-native-grid';
import { hwpInlineTableBottomAttribute, hwpInlineTableTopAttribute } from './table-anchor-data';
import { hwpRelatedTableLayoutAttribute } from './hwp-related-table-layout';
import { hwpNestedTableLayoutAttribute } from './hwp-nested-table-layout';
import { hwpIntactRowAttribute } from './hwp-intact-row';
import { hwpCellInsetsAttribute } from './hwp-cell-insets';
import { hwpCenteredCellLabelsAttribute } from './hwp-centered-cell-labels';
import { hwpCellRasterFillAttribute, parseHwpCellRasterFill } from './hwp-cell-raster-fill';
import { hwpBoxedDigitAttribute } from './hwp-boxed-digit';
import DOMPurify from "dompurify";
import { wordInputText } from './docx-package-text';
import documentLimits from '../electron/document-limits.json';
import { encodeHwpCellLine, parseHwpCellLine } from './hwp-cell-line';
import { encodeHwpBodyLine, parseHwpBodyLine } from './hwp-body-line';
import { parseWordReflection, wordReflectionAttribute, wordParagraphReflectionAttribute } from './word-reflection';
import { hwpSourceSpacesAttribute, hwpSourceWrapAttribute } from './hwp-text-advances';
import { parseStoryRule, storyRuleAttribute } from './word-story-rule';
import { characterScaleProperty, parseCharacterScale } from './character-scale';
import { hwpFootnoteLayoutAttribute, hwpFootnoteMarkAttribute } from './hwp-footnote-layout';
// Base64 expansion of one supported embedded raster, plus its data-URI header.
const MAX_IMAGE_SOURCE_LENGTH = Math.ceil(documentLimits.embeddedImageBytes / 3) * 4 + 64;
export const RASTER_DATA =
  /^data:image\/(png|jpe?g|gif|webp|bmp);base64,([A-Za-z0-9+/=\s]+)$/i;
const SAFE_LINK = /^(https?:\/\/|mailto:|tel:|#)/i;
export function validImage(src: unknown): src is string {
  return (
    typeof src === "string" &&
    src.length <= MAX_IMAGE_SOURCE_LENGTH &&
    RASTER_DATA.test(src)
  );
}
export function safeLink(value: unknown): value is string {
  return (
    typeof value === "string" &&
    value.length <= 8192 &&
    SAFE_LINK.test(value) &&
    !/[\u0000-\u001f]/.test(value)
  );
}

export function sanitizeImportedHtml(source: string): {
  html: string;
  warnings: string[];
} {
  const purified = DOMPurify.sanitize(source, {
    ALLOWED_TAGS: [
      "p",
      "br",
      "div",
      "span",
      "h1",
      "h2",
      "h3",
      "h4",
      "h5",
      "h6",
      "strong",
      "b",
      "em",
      "i",
      "u",
      "s",
      "strike",
      "del",
      "sub",
      "sup",
      "mark",
      "a",
      "ul",
      "ol",
      "li",
      "blockquote",
      "pre",
      "code",
      "hr",
      "table",
      "colgroup", "col",
      "thead",
      "tbody",
      "tfoot",
      "tr",
      "th",
      "td",
      "img",
    ],
    ALLOWED_ATTR: [
      "style",
      "href",
      "src",
      "alt",
      "title",
      "width",
      "height",
      "colspan",
      "colwidth",
      "rowspan",
      "start",
      "data-type",
      "data-color",
      "data-colwidth",
      "data-page-break", "data-hwp-measured-cut",
      "data-column-break",
      "data-section-page",
      "data-comment-ids",
      "data-inline-image", "data-inline-picture-position",
      "data-image-floating", "data-drawing-group-anchor",
      "data-document-textbox", "data-textbox-content",
      "data-table-anchor", "data-hwp-table-top-gap", "data-hwp-header-edge", hwpNestedTableLayoutAttribute, hwpRelatedTableLayoutAttribute, "data-hwp-centered-borders", "data-cell-table-position",
      "data-docx-tab", "data-tab-stops", "data-word-numbering-tabs",
      storyRuleAttribute, "data-word-line-rule", "data-word-line", "data-word-heading-marks",
      "data-word-auto-space-de", "data-word-auto-space-dn",
      "data-word-paragraph-style", "data-word-paragraph-style-name", "data-word-outline-level", "data-word-contextual-spacing", "data-word-keep-next", "data-word-keep-lines",
      "data-word-paragraph-bottom-border", "data-paragraph-border-box", wordReflectionAttribute, wordParagraphReflectionAttribute,
      "data-word-table-layout", "data-word-table-width-auto", "data-word-cell-width-auto", "data-word-no-wrap-dxa", "data-cell-tl2br", "data-cell-tr2bl", "data-word-compound-top", "data-word-compound-right", "data-word-compound-bottom", "data-word-compound-left", "data-word-text-alignment",
      "data-exact-line-height",
      "data-hwp-cell-line", "data-hwp-fit-line", "data-hwp-fit-table", hwpCellInsetsAttribute, hwpCenteredCellLabelsAttribute, hwpCellRasterFillAttribute, hwpSourceSpacesAttribute, hwpSourceWrapAttribute,
      "data-hwp-flow-line", "data-hwp-bullet-gap", "data-hwp-flow-grid", "data-hwp-column-lines", "data-hwp-body-line", "data-hwp-inline-table-spaces", "data-hwp-grid-row", "data-hwp-row-continued", "data-hwp-split-row-minimum", "data-hwp-row-reserve", "data-hwp-row-intact", hwpIntactRowAttribute, "data-hwp-kept-table-page", "data-hwp-table-continuation", hwpInlineTableTopAttribute, hwpInlineTableBottomAttribute, measuredGridAttribute, hwpNativeGridAttribute, hwpLatinFontAttribute, hwpSourceTrackingAttribute, hwpWordSpaceAttribute,
      "data-word-row-rule", "data-word-row-split",
      "data-row-split", "data-cell-split",
      "data-word-overlap", hwpBoxedDigitAttribute,
      "data-docx-bookmark", "data-word-reference", "data-word-toc", "id", "data-word-insertion", "data-word-inserted-break", "data-word-deleted-break", "data-word-deleted-paragraph", "data-word-deleted-control", "data-word-deletion", "data-word-deleted-text",
      "data-list-id", "data-list-level", "data-list-format", "data-list-pattern", "data-list-label", "data-list-suffix", "data-list-font", "data-list-start",
      "data-document-note", "data-note-reference", "data-note-kind", "data-note-label",
      hwpFootnoteLayoutAttribute, hwpFootnoteMarkAttribute, "data-page-number",
      "data-column-count", "data-column-space", "data-column-balance", "data-section-content",
      "data-symbol-font", "data-symbol-code", "data-symbol-glyph",
    ],
    // These values are literal label/font text, not URIs. URI whitespace
    // stripping includes U+2022 and otherwise drops a perfectly valid bullet.
    ADD_URI_SAFE_ATTR: ['data-list-pattern', 'data-list-label', 'data-list-font', hwpCellRasterFillAttribute],
    ALLOW_DATA_ATTR: false,
  });
  const template = document.createElement("template");
  template.innerHTML = purified;
  const warnings: string[] = [];
  for (const element of template.content.querySelectorAll(`[${hwpCellRasterFillAttribute}]`)) {
    if (!element.matches('td') || !parseHwpCellRasterFill(element.getAttribute(hwpCellRasterFillAttribute)))
      element.removeAttribute(hwpCellRasterFillAttribute);
  }
  let removedImages = 0;
  for (const img of template.content.querySelectorAll("img")) {
    if (!validImage(img.getAttribute("src"))) {
      img.replaceWith(
        document.createTextNode(img.getAttribute("alt") || "[외부 그림]"),
      );
      removedImages++;
    }
  }
  if (removedImages)
    warnings.push(
      `외부 주소 또는 지원하지 않는 그림 ${removedImages}개를 제외했습니다.`,
    );
  for (const anchor of template.content.querySelectorAll("a")) {
    if (!safeLink(anchor.getAttribute("href"))) anchor.removeAttribute("href");
    anchor.setAttribute("rel", "noopener noreferrer");
    anchor.setAttribute("target", "_blank");
  }
  for (const element of template.content.querySelectorAll('[' + storyRuleAttribute + ']')) {
    const rule = element.tagName === 'P' && parseStoryRule(element.getAttribute(storyRuleAttribute));
    if (rule) element.setAttribute(storyRuleAttribute, JSON.stringify(rule));
    else element.removeAttribute(storyRuleAttribute);
  }
  for (const [attribute, tags] of [
    [wordReflectionAttribute, 'span'],
    [wordParagraphReflectionAttribute, 'p,h1,h2,h3,h4,h5,h6'],
  ]) {
    for (const element of template.content.querySelectorAll('[' + attribute + ']')) {
      const reflection = element.matches(tags) && parseWordReflection(element.getAttribute(attribute));
      if (reflection) element.setAttribute(attribute, JSON.stringify(reflection));
      else element.removeAttribute(attribute);
    }
  }
  const safeStyles = new Set([
    "font-family",
    "font-size",
    "font-weight",
    "font-style",
    "text-decoration",
    "text-decoration-line",
    "text-decoration-style", "font-variant-caps", "text-transform",
    "color",
    "background-color",
    "text-align",
    "line-height",
    "margin-left",
    "margin-right", "margin-top", "margin-bottom", "text-indent", "letter-spacing",
    "vertical-align",
    "white-space",
    "word-break",
    "widows", "orphans",
    "width",
    "height",
    "border", "border-top", "border-right", "border-bottom", "border-left",
    "border-style", "border-width", "border-color",
    ...['top', 'right', 'bottom', 'left'].flatMap(side => [`border-${side}-style`, `border-${side}-width`, `border-${side}-color`]),
    "padding", "padding-top", "padding-right", "padding-bottom", "padding-left",
  ]);
  for (const element of template.content.querySelectorAll<HTMLElement>(
    "[style]",
  )) {
    const oldStyle = element.style;
    const cellLine = parseHwpCellLine(oldStyle.getPropertyValue('--hwp-cell-line') || element.dataset.hwpCellLine);
    if (cellLine) element.dataset.hwpCellLine = encodeHwpCellLine(cellLine);
    else element.removeAttribute('data-hwp-cell-line');
    const bodyLine = parseHwpBodyLine(oldStyle.getPropertyValue('--hwp-body-line') || element.dataset.hwpBodyLine);
    if (bodyLine) element.dataset.hwpBodyLine = encodeHwpBodyLine(bodyLine);
    else element.removeAttribute('data-hwp-body-line');
    const output: string[] = [];
    const characterScale = element.tagName === 'SPAN' && parseCharacterScale(oldStyle.getPropertyValue(characterScaleProperty));
    if (characterScale && characterScale !== 100) output.push(`${characterScaleProperty}:${characterScale}`);
    // New Chromium versions enumerate white-space's longhands instead of the
    // authored shorthand. Retain the validated shorthand for import parsers.
    if (oldStyle.whiteSpace && !/url\s*\(|var\s*\(|\\/i.test(oldStyle.whiteSpace)) output.push(`white-space:${oldStyle.whiteSpace}`);
    for (const name of Array.from(oldStyle)) {
      const value = oldStyle.getPropertyValue(name);
      if (
        safeStyles.has(name) &&
        !/url\s*\(|expression\s*\(|@import|var\s*\(|\\/i.test(value) &&
        value.length < 300
      )
        output.push(`${name}:${value}`);
    }
    element.removeAttribute("style");
    if (output.length) element.setAttribute("style", output.join(";"));
  }
  return { html: wordInputText(template.innerHTML, note => warnings.push(note)) || "<p></p>", warnings };
}

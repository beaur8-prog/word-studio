import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { editSpacings } from './native-flow-grid';
import { entities } from './cell-content';
import { xmlText } from './hyperlinks';
import documentLimits from '../../electron/document-limits.json';

type NamedStyle = { id: string; name: string; level?: number };
const valid = (name: string) => name.length > 0 && name.length <= 200 && !/[\x00-\x1f\x7f<>]/.test(name);
const headingLevel = (name: string) => Number(/^(?:Heading|제목)\s*([1-6])$/i.exec(name)?.[1]) || undefined;

/** Word uses a stable style identifier and display name. Hancom has a pair of
 * native names and an index into DocInfo. Keep the actual inline formatting
 * and let the first paragraph supply defaults for each additional style. */
export function stageParagraphStyles(html: string) {
  const prefix = 'WORDSTUDIO-STYLE-' + crypto.randomUUID() + '-';
  const names = new Map<string, NamedStyle>();
  const markers = new Map<string, { style?: NamedStyle; leading?: { type: 'AT_LEAST' | 'FIXED'; twips: number } }>();
  const staged = html.replace(/<p\b([^>]*\bdata-export-(?:leading|key)="[^"]+"[^>]*)>([\s\S]*?)<\/p>/g,
    (whole, attrs: string, body: string) => {
      if (!body.replace(/<[^>]*>/g, '').trim()) return whole;
      const key = /\bdata-export-key="([^"]+)"/.exec(attrs)?.[1] ?? '';
      const id = entities(key), name = entities(/\bdata-export-name="([^"]+)"/.exec(attrs)?.[1] || key);
      const style = valid(id) && valid(name) ? names.get(id) ?? { id, name } : undefined;
      if (style) names.set(id, style);
      const spacing = /\bdata-export-leading="(atLeast|exact) (\d{1,5})"/.exec(attrs);
      if (!style && !spacing) return whole;
      const marker = prefix + markers.size + '-END';
      markers.set(marker, { style, leading: spacing ?
        { type: spacing[1] === 'atLeast' ? 'AT_LEAST' : 'FIXED', twips: Number(spacing[2]) } : undefined });
      // A trailing unstyled token can replace the only character
      // shape of an empty cell. Stay in its existing outer span.
      const content = body.startsWith('<span') && body.endsWith('</span>') ?
        body.slice(0, -7) + marker + '</span>' : body + marker;
      return '<p' + attrs + '>' + content + '</p>';
    });
  return { html: staged, restore(Core: typeof HwpDocument, doc: HwpDocument, warnings: string[]) {
    if (!markers.size) return doc;
    let size = 0;
    const files = unzipSync(doc.exportHwpx(), { filter: file => {
      if ((size += file.originalSize) > documentLimits.documentInflatedBytes) throw Error('한글 스타일 변환 데이터가 너무 큽니다.');
      return true;
    } });
    const header = strFromU8(files['Contents/header.xml']);
    const original = Number(/<hh:styles\b[^>]*\bitemCnt="(\d+)"/.exec(header)?.[1]);
    if (!Number.isInteger(original) || original < 1) throw Error('한글 문단 스타일 목록을 읽을 수 없습니다.');
    const shapes = html.includes('data-export-leading="') ? editSpacings(header) : undefined;
    let leadingMisses = 0;
    const allocated = new Map<NamedStyle, number>();
    const styles: string[] = [];
    let overflow = 0;
    const token = new RegExp(prefix + '\\d+-END', 'g');
    for (const path of Object.keys(files).filter(s => /^Contents\/section\d+\.xml$/.test(s))) {
      const xml = strFromU8(files[path]);
      if (!xml.includes(prefix)) continue;
      // Pair a sentinel with its enclosing paragraph, including in a table.
      const stack: { start: number; open: string; character?: string }[] = [];
      const changed = new Map<number, string>();
      const pattern = new RegExp('<hp:p\\b[^>]*>|</hp:p>|<hp:run\\b[^>]*>|' + token.source, 'g');
      for (const m of xml.matchAll(pattern)) {
        const tag = m[0];
        if (tag.startsWith('<hp:p ')) { if (!tag.endsWith('/>')) stack.push({ start: m.index!, open: tag }); continue; }
        if (tag === '</hp:p>') { stack.pop(); continue; }
        const p = stack.at(-1);
        if (!p) continue;
        if (tag.startsWith('<hp:run')) { p.character ??= /\bcharPrIDRef="(\d+)"/.exec(tag)?.[1]; continue; }
        const marker = markers.get(tag);
        if (!marker) throw Error('한글 스타일의 문단 연결을 확인할 수 없습니다.');
        markers.delete(tag);
        const { style, leading } = marker;
        if (leading) {
          const adjusted = shapes?.absolute(p.open, leading.type, leading.twips);
          if (adjusted) { p.open = adjusted; changed.set(p.start, adjusted); }
          else leadingMisses++;
        }
        if (!style) continue;
        let index = allocated.get(style);
        if (index === undefined) {
          index = original + styles.length;
          // Binary HWP stores a paragraph style reference in one byte.
          if (index >= 255) { overflow++; continue; }
          const shape = /\bparaPrIDRef="(\d+)"/.exec(p.open)?.[1] ?? '0';
          styles.push('<hh:style id="' + index + '" type="PARA" name="' + xmlText(style.name) +
            '" engName="' + xmlText(style.id) + '" paraPrIDRef="' + shape + '" charPrIDRef="' + (p.character ?? '0') +
            '" nextStyleIDRef="0" langID="1042" lockForm="0"/>');
          allocated.set(style, index);
        }
        changed.set(p.start, p.open.replace(/\bstyleIDRef="\d+"/, 'styleIDRef="' + index + '"'));
      }
      files[path] = strToU8(xml.replace(/<hp:p\b[^>]*>/g, (tag, offset) => changed.get(offset) ?? tag)
        .replace(token, '').replace(/<hp:linesegarray\b[^>]*>[\s\S]*?<\/hp:linesegarray>/g, ''));
    }
    if (markers.size) throw Error('일부 문단 스타일의 저장 위치를 찾지 못했습니다.');
    if (overflow) warnings.push('한글 스타일 개수 한도를 넘은 문단 ' + overflow + '개는 직접 서식으로 저장했습니다.');
    if (leadingMisses) warnings.push('문단 ' + leadingMisses + '개의 절대 줄 간격을 일반 줄 간격으로 저장했습니다.');
    files['Contents/header.xml'] = strToU8((shapes?.finish() ?? header).replace(/(<hh:styles\b[^>]*\bitemCnt=")\d+"/, (_, start) => start + (original + styles.length) + '"')
      .replace('</hh:styles>', () => styles.join('') + '</hh:styles>'));
    return new Core(zipSync(files, { level: 1 }));
  } };
}

export function paragraphStyleReader(doc: HwpDocument) {
  const names = new Map<number, NamedStyle>();
  try {
    for (const style of JSON.parse(doc.getStyleList())) {
      if (style.type !== 0 || !style.id || typeof style.name !== 'string' || !valid(style.name)) continue;
      const id = typeof style.englishName === 'string' && valid(style.englishName) ? style.englishName : style.name;
      const level = headingLevel(id) ?? headingLevel(style.name);
      if (!level && /^(?:Body|Outline\s*\d+|Header|Footer|Page Number|Footnote|Endnote|Caption|Index\s*\d*)$/i.test(id)) continue;
      names.set(style.id, { id, name: style.name, level });
    }
  } catch { /* Older readers can still import the direct formatting. */ }
  return (section: number, paragraph: number, open: string, content: string, props: Record<string, any>) => {
    const plain = open + content + '</p>';
    if (!names.size || !open.startsWith('<p') || !content.trim()) return plain;
    let style: NamedStyle | undefined;
    try { style = names.get(JSON.parse(doc.getStyleAt(section, paragraph)).id); } catch { return plain; }
    if (!style) return plain;
    const { level, id, name } = style;
    const tag = level ? 'h' + level : 'p';
    let attrs = ' data-word-paragraph-style="' + xmlText(id) + '" data-word-paragraph-style-name="' + xmlText(name) + '"' +
      (level ? ' data-word-outline-level="' + (level - 1) + '"' : '');
    if (level && props.lineSpacingType === 'Percent' && props.lineSpacing > 0) {
      // A painted title's last line omits the leading reserved between
      // paragraphs. The style still owns both its line and its trailing gap.
      const font = Number([...open.matchAll(/font-size:\s*([\d.]+)pt/g)].at(-1)?.[1]);
      if (font > 0) {
        // A Word auto line is based on the font's full line box. A Hancom
        // percent is based on its em. Passing the percentage through Word
        // auto again multiplies the leading on every round trip.
        const height = Math.round(font * props.lineSpacing / 5) / 20;
        const spacing = 'line-height:' + height + 'pt;margin-top:' + (props.spacingBefore || 0) / 2 +
          'px;margin-bottom:' + (props.spacingAfter || 0) / 2 + 'px;';
        attrs += ' data-word-line-rule="exact" data-exact-line-height="true"';
        open = open.replace(/(?<=\s)style="([^"]*)"/, (_, css) => 'style="' + css + ';' + spacing + '"');
      }
    }
    return '<' + tag + attrs + open.slice(2) + content + '</' + tag + '>';
  };
}

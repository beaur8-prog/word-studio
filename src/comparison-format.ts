import type { JSONContent } from '@tiptap/core';
import { basePageMargins, paperSize, type PageSettings } from './types';

// Describe effective formatting only. Never compare native cache IDs, revision
// authors, hidden deleted runs, raw drawing data or conversion measurements.
const labels: Record<string, string> = {
  level: '제목 수준',
  textAlign: '정렬',
  wordParagraphStyle: '문단 스타일',
  wordParagraphStyleName: '스타일 이름',
  wordOutlineLevel: '개요 수준',
  paragraphFont: '기본 글꼴',
  paragraphSize: '기본 크기',
  paragraphColor: '기본 글자색',
  fontFamily: '글꼴',
  fontSize: '크기',
  color: '글자색',
  textColor: '글자색',
  backgroundColor: '배경색',
  lineSpacing: '줄 간격',
  lineHeight: '줄 높이',
  indent: '왼쪽 들여쓰기',
  firstLineIndent: '첫 줄 들여쓰기',
  rightIndent: '오른쪽 들여쓰기',
  spaceBefore: '문단 앞 간격',
  spaceAfter: '문단 뒤 간격',
  letterSpacing: '자간',
  characterScale: '장평',
  tabStops: '탭 위치',
  wordBreak: '단어 나누기',
  wordLineRule: '줄 간격 방식',
  wordTextAlignment: '줄 맞춤',
  decorationStyle: '장식',
  wordKeepNext: '다음 문단과 함께',
  wordKeepLines: '문단 보호',
  wordPageBreakBefore: '문단 앞에서 쪽 나누기',
  paddingTop: '위쪽 여백',
  paddingBottom: '아래쪽 여백',
  paddingLeft: '왼쪽 여백',
  paddingRight: '오른쪽 여백',
  borderLeft: '왼쪽 테두리',
  borderRight: '오른쪽 테두리',
  borderTop: '위쪽 테두리',
  borderBottom: '아래쪽 테두리',
  verticalAlign: '세로 정렬',
  whiteSpace: '자동 줄바꿈',
  cellSplit: '셀 나누기',
  colspan: '병합한 열 수',
  rowspan: '병합한 행 수',
  colwidth: '열 너비',
  padding: '안쪽 여백',
  cellPadding: '셀 여백',
  borders: '테두리',
  tl2br: '대각선 ↘',
  tr2bl: '대각선 ↗',
  width: '너비',
  height: '높이',
  rowHeight: '행 높이',
  wordRowRule: '높이 설정',
  rowSplit: '쪽에서 행 나누기',
  wordTableLayout: '열 너비 설정',
  tableIndent: '표 들여쓰기',
  tableSpacing: '셀 간격',
  tableAnchor: '표 배치',
  href: '링크 주소',
  name: '이름',
  alt: '대체 텍스트',
  floating: '개체 배치',
  inlinePosition: '그림 기준선',
  kind: '종류',
  label: '레이블',
  code: '필드 코드',
  target: '대상',
  count: '단 수',
  space: '단 간격',
  widths: '단 너비',
  numbering: '번호 매기기',
  start: '시작 번호',
};
const markNames: Record<string, string> = {
  bold: '굵게',
  italic: '기울임꼴',
  underline: '밑줄',
  strike: '취소선',
  highlight: '강조',
  code: '코드',
  subscript: '아래 첨자',
  superscript: '위 첨자',
};
const element: Record<string, string> = {
  paragraph: '문단',
  heading: '제목',
  codeBlock: '코드 블록',
  table: '표',
  tableCell: '셀',
  tableHeader: '셀',
  tableRow: '행',
  columnGroup: '다단',
  documentNote: '주석',
  inlineImage: '그림',
  image: '그림',
  bulletList: '글머리 기호',
  orderedList: '번호 매기기',
  blockquote: '인용문',
  listItem: '목록',
  documentTextBox: '텍스트 상자',
};
export type Format = Record<string, string>;
const factors: Record<string, number> = { pt: 4 / 3, mm: 96 / 25.4, cm: 96 / 2.54, px: 1, in: 96 };
const rounded = (n: number) => Math.round(n * 1000) / 1000;

const positionKeys: Record<string, string> = {
  horizontalPosition: '가로 위치',
  verticalPosition: '세로 위치',
  offset: '이동',
  relative: '기준',
  align: '맞춤',
  wrap: '본문 배치',
  type: '종류',
  side: '방향',
  distL: '왼쪽',
  distR: '오른쪽',
  distT: '위',
  distB: '아래',
  top: '위',
  bottom: '아래',
  left: '왼쪽',
  right: '오른쪽',
  margins: '여백',
  x: '가로',
  y: '세로',
  behindDocument: '글 뒤로',
  allowOverlap: '겹침 허용',
  layoutInCell: '셀 안에 배치',
  leader: '채움선',
  position: '위치',
};
const values: Record<string, string> = {
  left: '왼쪽',
  right: '오른쪽',
  center: '가운데',
  top: '위',
  bottom: '아래',
  justify: '양쪽 맞춤',
  middle: '가운데',
  page: '쪽',
  paragraph: '문단',
  margin: '여백',
  column: '단',
  character: '글자',
  line: '줄',
  bothSides: '양쪽',
  largest: '넓은 쪽',
  allow: '허용',
  avoid: '방지',
  fixed: '고정',
  auto: '자동',
  exact: '고정값',
  atLeast: '최소',
};
function describe(value: unknown, key: string, depth = 0): string {
  if (value == null || depth > 8) return '';
  if (typeof value === 'boolean') return value ? '사용' : '해제';
  if (typeof value === 'number') {
    if (key === 'type' && depth > 1)
      return ['앞·뒤', '어울림', '빽빽하게', '자리 차지', '통과'][value] ?? String(value);
    if (key === 'offset') return rounded(value / 36000) + ' mm';
    if (key === 'inlinePosition') return rounded(value / 2) + 'pt';
    if (key === 'characterScale') return rounded(value) + '%';
    return String(rounded(value));
  }
  if (Array.isArray(value)) return value.map((v) => describe(v, key, depth + 1)).join(', ');
  if (typeof value === 'object') {
    const obj = value as Record<string, unknown>;
    return Object.keys(obj)
      .sort()
      .filter((k) => !/^(?:drawingGroup|hwp.*|src|data|id|.*Xml)$/i.test(k))
      .map((k) => (Object.hasOwn(positionKeys, k) ? positionKeys[k] : k) + ' ' + describe(obj[k], k, depth + 1))
      .join(' · ');
  }
  const text = String(value);
  if (/^(?:href|target|name|label|code|alt)$/.test(key)) return text;
  if (depth === 0 && /^(?:tableAnchor|floating|tabStops)$/.test(key) && /^[{\[]/.test(text)) {
    try {
      return describe(JSON.parse(text), key, depth + 1);
    } catch {
      return '읽을 수 없는 설정';
    }
  }
  if (
    /^(?:align|textAlign|verticalAlign|relative|side|wordLineRule|wordTableLayout|wordRowRule|rowSplit)$/.test(
      key,
    ) &&
    Object.hasOwn(values, text)
  )
    return values[text];
  const unit = /^([+-]?(?:\d+\.?\d*|\.\d+))(px|pt|mm|cm|in)$/i.exec(text);
  if (unit) {
    const px = Number(unit[1]) * factors[unit[2].toLowerCase()];
    if (key === 'fontSize' || key === 'paragraphSize') return rounded(px * 0.75) + 'pt';
    return px === 0 ? '0' : rounded(px) + 'px';
  }
  if (/color$/i.test(key)) {
    const rgb = /^rgb\(\s*(\d+),\s*(\d+),\s*(\d+)\s*\)$/i.exec(text);
    if (rgb)
      return (
        '#' +
        rgb
          .slice(1)
          .map((n) => Number(n).toString(16).padStart(2, '0'))
          .join('')
      );
    if (/^#[a-f\d]{3}$/i.test(text)) return '#' + text.slice(1).replace(/./g, '$&$&').toLowerCase();
    if (/^#[a-f\d]{6}$/i.test(text)) return text.toLowerCase();
  }
  return text;
}

function attributes(out: Format, attrs: JSONContent['attrs'], prefix: string) {
  if (!attrs) return;
  for (const key of Object.keys(attrs)) {
    if (!Object.hasOwn(labels, key)) continue;
    const value = attrs[key];
    if (value == null || value === '' || value === false) continue;
    if ((key === 'colspan' || key === 'rowspan') && value === 1) continue;
    const shown = describe(value, key);
    if (shown === '0' && /^(?:indent|firstLineIndent|rightIndent|spaceBefore|spaceAfter|letterSpacing)$/.test(key))
      continue;
    if (shown) out[prefix + labels[key]] = shown;
  }
  if (!attrs.rowSplit && attrs.wordRowSplit)
    out[prefix + labels.rowSplit] = describe(attrs.wordRowSplit, 'rowSplit');
}
export function nodeFormat(node: JSONContent, scope: Format = {}, depth = 0) {
  const type = node.type ?? '';
  const out: Format = { ...scope };
  const display = element[type] ?? '본문';
  const prefix = (depth > 1 ? '안쪽 ' + (depth - 1) + ' ' : '') + display + ' · ';
  if (type === 'tableHeader') out[prefix + '제목 줄'] = '사용';
  if (['heading', 'paragraph', 'codeBlock'].includes(type)) out['문단 종류'] = display;
  if (['orderedList', 'bulletList', 'blockquote', 'documentTextBox'].includes(type)) out['문단 묶음'] = display;
  attributes(out, node.attrs, prefix);
  return out;
}

// Track independent runs per property. A link or bold edit must not appear
// to split an unrelated font or colour into two different changes.
export function paragraphFormat(node: JSONContent, scope: Format, rangeEnds: number[]) {
  const out = nodeFormat(node, scope);
  type Span = { start: number; end: number; value: string };
  const spans = new Map<string, Span[]>();
  let start = 0;
  for (const [i, part] of (node.content ?? []).entries()) {
    const end = rangeEnds[i];
    if (part.type === 'deletedText') continue;
    const props: Format = {};
    const prefix = part.type === 'inlineImage' ? '그림 · ' : '글자 · ';
    attributes(props, part.attrs, prefix);
    for (const m of part.marks ?? []) {
      if (m.type === 'insertion' || m.type === 'commentAnchor') continue;
      if (Object.hasOwn(markNames, m.type)) props[prefix + markNames[m.type]] = '사용';
      attributes(props, m.attrs, prefix);
    }
    for (const [name, value] of Object.entries(props)) {
      let ranges = spans.get(name);
      if (!ranges) spans.set(name, (ranges = []));
      const prev = ranges.at(-1);
      if (prev && prev.end === start && prev.value === value) prev.end = end;
      else ranges.push({ start, end, value });
    }
    start = end;
  }
  for (const [name, ranges] of spans) {
    out[name] = ranges
      .map((r) =>
        r.start === 0 && r.end === start
          ? r.value
          : (r.end === r.start
              ? '위치 ' + (r.start + 1)
              : r.start + 1 + (r.end === r.start + 1 ? '' : '–' + r.end) + '자') +
            ' · ' +
            r.value,
      )
      .join(' / ');
  }
  return encodeFormat(out);
}
export function encodeFormat(settings: Format) {
  return JSON.stringify(settings, Object.keys(settings).sort());
}
export function paperFormat(p: PageSettings) {
  const margins = basePageMargins(p);
  const result: Format = {
    '용지 크기': paperSize(p).map(rounded).join(' × ') + ' mm',
    '용지 방향': p.orientation === 'landscape' ? '가로' : '세로',
    '위쪽 여백': rounded(margins.top) + ' mm',
    '아래쪽 여백': rounded(margins.bottom) + ' mm',
    '왼쪽 여백': rounded(margins.left) + ' mm',
    '오른쪽 여백': rounded(margins.right) + ' mm',
    머리글: p.header || '',
    바닥글: p.footer || '',
    '쪽 번호': p.pageNumbers ? '표시' : '숨김',
    '단 수': String(p.columns?.count ?? 1),
    '구역 나누기': {
      nextPage: '다음 쪽',
      continuous: '이어서',
      evenPage: '짝수 쪽',
      oddPage: '홀수 쪽',
      nextColumn: '다음 단',
    }[p.breakType ?? 'nextPage'],
  };
  if (p.pageNumberStart != null) result['쪽 번호 시작'] = String(p.pageNumberStart);
  if (p.gutter) result[p.gutterTop ? '위쪽 제본 여백' : '제본 여백'] = p.gutter + ' mm';
  if (p.headerDistance != null) result['머리글 위치'] = p.headerDistance + ' mm';
  if (p.footerDistance != null) result['바닥글 위치'] = p.footerDistance + ' mm';
  if (p.differentFirstPage) {
    result['첫 쪽 머리글'] = p.firstHeader || '';
    result['첫 쪽 바닥글'] = p.firstFooter || '';
    result['첫 쪽 번호'] = p.firstPageNumbers ? '표시' : '숨김';
  }
  if (p.differentOddEven) {
    result['짝수 쪽 머리글'] = p.evenHeader || '';
    result['짝수 쪽 바닥글'] = p.evenFooter || '';
    result['짝수 쪽 번호'] = p.evenPageNumbers ? '표시' : '숨김';
  }
  if (p.columns && p.columns.count > 1) {
    result['단 간격'] = String(rounded(p.columns.space));
    if (p.columns.widths) result['단 너비'] = p.columns.widths.map(rounded).join(', ');
    if (p.columns.balance === false) result['단 높이 맞춤'] = '해제';
  }
  return encodeFormat(result);
}
export function formatDifferences(before: string, after: string) {
  const left: Format = before ? JSON.parse(before) : {},
    right: Format = after ? JSON.parse(after) : {};
  const keys = new Set([...Object.keys(left), ...Object.keys(right)]);
  return [...keys]
    .filter((k) => left[k] !== right[k])
    .map((label) => ({ label, values: [left[label], right[label]] }));
}

import { test, expect } from '@playwright/test';
import {
  Document,
  ExternalHyperlink,
  TextRun,
  PageOrientation,
  Paragraph,
  Packer,
  Table,
  TableCell,
  TableRow,
} from 'docx';
import { compareParagraphs, snapshotParagraphs, inlineDifferences } from '../src/document-diff';
import { formatDifferences } from '../src/comparison-format';
import { defaultPage, type StudioDocument } from '../src/types';

const row = (text: string) => ({ label: '문단', kind: 'paragraph', text, format: '' });

test('long documents retain common anchors after a new paragraph, a replacement and a deleted line', () => {
  const before = Array.from({ length: 25000 }, (_, i) => row(i % 5 ? '문단 ' + i : '공통'));
  const after = before.slice();
  after[117] = row('변경한 문단');
  after.splice(21536, 1);
  after.splice(1, 0, row('새로 쓴 문단'));
  const result = compareParagraphs(before, after, true);
  expect(result.changes.map((r) => r.kind)).toEqual(['insert', 'replace', 'delete']);
  expect(result.equal).toBe(24998);
  const [a, b] = inlineDifferences('오늘은 맑음🌞', '오늘은 흐림🌦');
  expect(
    a
      .filter((g) => g.changed)
      .map((g) => g.text)
      .join(''),
  ).toBe('맑음🌞');
  expect(
    b
      .filter((g) => g.changed)
      .map((g) => g.text)
      .join(''),
  ).toBe('흐림🌦');
});

test('equal lines never hide a different hyperlink, cell padding or page direction in formatting mode', () => {
  const doc = (newer: boolean): StudioDocument => ({
    format: 'word-studio',
    version: 1,
    title: 'form',
    comments: [],
    updatedAt: '2026-01-01',
    page: { ...defaultPage, orientation: newer ? 'landscape' : 'portrait' },
    content: {
      type: 'doc',
      content: [
        {
          type: 'paragraph',
          content: [
            {
              type: 'text',
              text: 'Site',
              marks: [{ type: 'link', attrs: { href: newer ? 'https://two.test' : 'https://one.test' } }],
            },
          ],
        },
        {
          type: 'table',
          content: [
            {
              type: 'tableRow',
              content: [
                {
                  type: 'tableCell',
                  attrs: { paddingLeft: newer ? '12px' : '6px' },
                  content: [{ type: 'paragraph' }],
                },
              ],
            },
          ],
        },
      ],
    },
  });
  const left = snapshotParagraphs(doc(false)),
    right = snapshotParagraphs(doc(true));
  expect(compareParagraphs(left, right, false).changes).toEqual([]);
  expect(compareParagraphs(left, right, true).changes.map((r) => r.kind)).toEqual(['format', 'format', 'format']);
});

test('compare two local Word files, highlight only a cell edit, recover from a damaged selection and preserve editor', async ({
  page,
}) => {
  const remote: string[] = [];
  page.on('request', (r) => {
    if (/^https?:/.test(r.url()) && !['localhost', '127.0.0.1'].includes(new URL(r.url()).hostname))
      remote.push(r.url());
  });
  await page.goto('/');
  const editor = page.getByLabel('문서 편집 영역', { exact: true });
  await editor.fill('열려 있는 편집본');
  await page.locator('[data-ribbon-tab="검토"]').click();
  await page.getByRole('button', { name: '문서 비교', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: '두 문서 비교' });
  const file = async (text: string) => ({
    name: text + '.docx',
    mimeType: 'application/octet-stream',
    buffer: await Packer.toBuffer(
      new Document({
        sections: [
          {
            children: [
              new Paragraph('같은 문장'),
              new Table({
                rows: [new TableRow({ children: [new TableCell({ children: [new Paragraph('시설 ' + text)] })] })],
              }),
              new Paragraph('같은 꼬리'),
            ],
          },
        ],
      }),
    ),
  });
  await dialog.getByLabel('기준 문서', { exact: true }).setInputFiles(await file('영업'));
  const second = dialog.getByLabel('비교 문서', { exact: true });
  await second.setInputFiles({
    name: 'bad.docx',
    mimeType: 'application/octet-stream',
    buffer: Buffer.from('bad'),
  });
  await dialog.getByText('비교하기').click();
  await expect(dialog.getByRole('alert')).toBeVisible();
  await second.setInputFiles(await file('휴업'));
  await dialog.getByText('비교하기').click();
  await expect(dialog.getByText('차이 1건')).toBeVisible();
  await expect(dialog.locator('article')).toContainText('1행 1열');
  await expect(dialog.locator('del')).toHaveText('영');
  await expect(dialog.locator('ins')).toHaveText('휴');
  await dialog.getByText('닫기', { exact: true }).click();
  await expect(editor).toHaveText('열려 있는 편집본');
  expect(remote).toEqual([]);
});

const sheet = (blocks: StudioDocument['content']['content']): StudioDocument => ({
  format: 'word-studio',
  version: 1,
  title: 'diff',
  comments: [],
  updatedAt: '2026-01-01',
  page: defaultPage,
  content: { type: 'doc', content: blocks },
});

test('reports the changed range only, merging adjacent equivalent styles and ignoring deleted review text', () => {
  const run = (text: string, pt = false, italic = false) => ({
    type: 'text',
    text,
    marks: [
      { type: 'textStyle', attrs: { fontSize: pt ? '12pt' : '16px', color: pt ? '#FFF' : 'rgb(255, 255, 255)' } },
      ...(italic ? [{ type: 'italic' }] : []),
    ],
  });
  const left = snapshotParagraphs(
    sheet([{ type: 'paragraph', content: [run('😀예시'), { type: 'deletedText', attrs: { text: '숨김' } }] }]),
  );
  const right = snapshotParagraphs(
    sheet([
      { type: 'paragraph', attrs: { indent: 0 }, content: [run('😀', true), run('예', true, true), run('시')] },
    ]),
  );
  const changes = compareParagraphs(left, right, true).changes;
  expect(changes).toHaveLength(1);
  expect(changes[0].kind).toBe('format');
  expect(formatDifferences(left[1].format, right[1].format)).toEqual([
    { label: '글자 · 기울임꼴', values: [undefined, '2자 · 사용'] },
  ]);
  expect(JSON.stringify(changes)).not.toContain('숨김');
});

test('handles row and column spans when naming a changed cell, and distinguishes header rows and diagonal edges', () => {
  const cell = (text: string, attrs = {}, type = 'tableCell') => ({
    type,
    attrs,
    content: [{ type: 'paragraph', content: [{ type: 'text', text }] }],
  });
  const form = (changed: boolean) =>
    sheet([
      {
        type: 'table',
        content: [
          {
            type: 'tableRow',
            content: [
              cell('merged', { rowspan: 2, colspan: 2 }),
              cell('head', {}, changed ? 'tableHeader' : 'tableCell'),
            ],
          },
          { type: 'tableRow', content: [cell('tail', changed ? { tl2br: '8 0022cc' } : {})] },
        ],
      },
    ]);
  const changes = compareParagraphs(snapshotParagraphs(form(false)), snapshotParagraphs(form(true)), true).changes;
  expect(changes.map((c) => c.after!.label)).toEqual(['표 1 · 1행 3열 문단 2', '표 1 · 2행 3열 문단 3']);
  expect(formatDifferences(changes[1].before!.format, changes[1].after!.format)[0].label).toContain('대각선');
});

test('different pictures with identical labels count as edits even without comparing styles', () => {
  const pic = (src: string) =>
    snapshotParagraphs(
      sheet([
        {
          type: 'paragraph',
          content: [{ type: 'inlineImage', attrs: { alt: '사진', src, width: 18, height: 18 } }],
        },
      ]),
      false,
    );
  const first = pic('data:image/png;base64,quJD'),
    second = pic('data:image/png;base64,quJE');
  expect(compareParagraphs(first, first, false).changes).toHaveLength(0);
  expect(compareParagraphs(first, second, false).changes).toMatchObject([
    { kind: 'replace', picturesChanged: true },
  ]);
  expect(first[1].text).not.toContain('base64');
  expect(first[1].format).toBe('');
});

test('style comparison names section orientation and passive hyperlink targets without following either link', async ({
  page,
}) => {
  const requests: string[] = [];
  page.on('request', (r) => {
    if (r.url().includes('diff.test')) requests.push(r.url());
  });
  await page.goto('/');
  await page.locator('[data-ribbon-tab="검토"]').click();
  await page.getByRole('button', { name: '문서 비교', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: '두 문서 비교' });
  const file = async (changed: boolean) => ({
    name: (changed ? 'new' : 'old') + '.docx',
    mimeType: 'application/octet-stream',
    buffer: await Packer.toBuffer(
      new Document({
        sections: [
          {
            properties: {
              page: { size: { orientation: changed ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT } },
            },
            children: [
              new Paragraph({
                children: [
                  new ExternalHyperlink({
                    link: 'https://diff.test/' + (changed ? 'new' : 'old'),
                    children: [new TextRun('설명서')],
                  }),
                ],
              }),
            ],
          },
        ],
      }),
    ),
  });
  await dialog.getByLabel('기준 문서', { exact: true }).setInputFiles(await file(false));
  await dialog.getByLabel('비교 문서', { exact: true }).setInputFiles(await file(true));
  await dialog.getByRole('checkbox').check();
  await dialog.getByText('비교하기').click();
  await expect(dialog.getByText('차이 2건')).toBeVisible();
  const changes = dialog.locator('article[data-diff="format"]');
  await expect(changes).toHaveCount(2);
  await expect(changes.first()).toContainText('용지 방향');
  await expect(changes.first()).toContainText('세로');
  await expect(changes.first()).toContainText('가로');
  await expect(changes.last()).toContainText('링크 주소');
  await expect(changes.last().locator('dd')).toContainText(['https://diff.test/old', 'https://diff.test/new']);
  await expect(dialog.getByRole('link')).toHaveCount(0);
  expect(requests).toHaveLength(0);
});

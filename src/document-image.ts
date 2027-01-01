import { picturePosition, inlinePositionAttribute } from './inline-picture-position';
import type { Editor } from '@tiptap/core';
import { NodeSelection } from '@tiptap/pm/state';
import Image from '@tiptap/extension-image';
import { mergeAttributes } from '@tiptap/core';
import { imageFloating, floatingCss } from './image-floating';

// Retain the block node for existing .wordstudio files and inserted images.
export const BlockImage = Image.extend({
  parseHTML: () => [{ tag: 'img[src]:not([data-inline-image])' }],
});
export const InlineImage = Image.extend({
  name: 'inlineImage',
  addCommands: () => ({}),
  addInputRules: () => [],
  addAttributes() { return { ...this.parent?.(), inlinePosition: {
    default: null,
    parseHTML: el => el.hasAttribute('data-image-floating') ? null : picturePosition(el.getAttribute(inlinePositionAttribute)),
    renderHTML: attrs => !attrs.floating && picturePosition(attrs.inlinePosition)
      ? { [inlinePositionAttribute]: attrs.inlinePosition, style: 'vertical-align:' + picturePosition(attrs.inlinePosition)! / 2 + 'pt' }
      : {},
  }, floating: { default: null, parseHTML: el => imageFloating(el.getAttribute('data-image-floating')) ? el.getAttribute('data-image-floating') : null,
    renderHTML: attrs => attrs.floating ? { 'data-image-floating': attrs.floating } : {} } }; },
  parseHTML: () => [{ tag: 'img[data-inline-image][src]' }],
  renderHTML({ HTMLAttributes }) {
    const width = Number(HTMLAttributes.width), height = Number(HTMLAttributes.height);
    return ['img', mergeAttributes(HTMLAttributes, { 'data-inline-image': 'true',
      ...(width > 0 && height > 0 ? { style: `width:${width}px;aspect-ratio:${width}/${height};${floatingCss(HTMLAttributes['data-image-floating'], width)}` } : {}),
    })];
  },
}).configure({ inline: true, allowBase64: true });

export const pictureFlows = [
  { key: 'inline', label: '글자처럼 취급' },
  { key: 'square', label: '어울림 (양쪽)' },
  { key: 'left', label: '어울림 (왼쪽만)' },
  { key: 'right', label: '어울림 (오른쪽만)' },
  { key: 'largest', label: '어울림 (넓은 쪽)' },
  { key: 'stack', label: '자리 차지 (위아래)' },
  { key: 'behind', label: '글 뒤로' },
  { key: 'front', label: '글 앞으로' },
] as const;

export function applyPictureFlow(editor: Editor, mode: typeof pictureFlows[number]['key']) {
  const { selection, tr, schema } = editor.state;
  if (!editor.isEditable || !(selection instanceof NodeSelection) ||
      !['image', 'inlineImage'].includes(selection.node.type.name)) return '배치할 그림을 먼저 선택하세요.';
  const { from, node, $from } = selection;
  const previous = imageFloating(node.attrs.floating);
  if (previous?.hwpCellRasterFill || previous?.drawingGroup) return '그룹이나 셀 배경은 개별 그림처럼 배치할 수 없습니다.';
  const el = editor.view.nodeDOM(from);
  const width = Number(node.attrs.width) || (el instanceof HTMLImageElement && el.offsetWidth);
  const height = Number(node.attrs.height) || (el instanceof HTMLImageElement && el.offsetHeight);
  if (!width || !height) return '그림이 로드된 뒤 다시 시도하세요.';
  const type = mode === 'stack' ? 3 : mode === 'front' || mode === 'behind' ? 0 : 1;
  const floating = mode === 'inline' ? null : JSON.stringify({
    horizontalPosition: previous?.horizontalPosition ?? { relative: 'column', offset: 0 },
    verticalPosition: previous?.verticalPosition ?? { relative: 'paragraph', offset: 0 },
    allowOverlap: !type || !!previous?.allowOverlap,
    layoutInCell: previous?.layoutInCell ?? true,
    behindDocument: mode === 'behind',
    margins: previous?.margins ?? { left: 76200, right: 76200, top: 0, bottom: 0 },
    wrap: type === 1 ? { type, side: mode === 'square' ? 'bothSides' : mode } : { type },
    hwpRasterPictureBrightness: previous?.hwpRasterPictureBrightness,
  });
  const attrs = { ...node.attrs, width, height, floating, inlinePosition: floating ? null : node.attrs.inlinePosition };
  if (node.isInline) {
    tr.setNodeMarkup(from, undefined, attrs, node.marks);
  } else {
    if (!$from.parent.canReplaceWith($from.index(), $from.index() + 1, schema.nodes.paragraph)) return '이 위치에는 그림 문단을 넣을 수 없습니다.';
    const inline = schema.nodes.inlineImage.create(attrs, null, node.marks);
    tr.replaceWith(from, selection.to, schema.nodes.paragraph.create(null, inline));
  }
  tr.setSelection(NodeSelection.create(tr.doc, node.isInline ? from : from + 1));
  editor.view.dispatch(tr.setMeta('studioStructure', true).scrollIntoView());
  editor.view.focus();
}

import { parseReference, type ReferenceCode } from '../reference-data';
import { hancomLinkTarget } from './hyperlinks';

// Both native writers let a field have its own unique serial number.
// Binary HWP retains this id but drops the HWPX field name. Keep REF
// controls in separate id ranges from ordinary links, including links
// whose label is identical to an entire heading. Never use an id to
// obtain a target or text: both must still exist in the live document.
const range = 0x100000;
const first = 0x57500000;
export function referenceId(ref: ReferenceCode, ordinal: number) {
  if (ordinal >= range) throw Error('문서에 상호 참조가 너무 많습니다.');
  const page = ref.kind === 'PAGEREF';
  const jump = /\\h\b/i.test(ref.switches);
  return first + ((page ? 2 : 0) + Number(jump)) * range + ordinal;
}
export function nativeReferenceCode(
  field: { fieldType?: string; fieldId?: string; fieldArgument?: string; fieldName?: string },
  destinations: ReadonlyMap<string, number>,
) {
  const id = Number(field.fieldId);
  const group = Number.isSafeInteger(id) ? Math.floor((id - first) / range) : -1;
  const kind = group === 0 || group === 1 ? 'REF' : group === 2 || group === 3 ? 'PAGEREF' : undefined;
  if (field.fieldType === 'CROSSREF') {
    const name = /^\?([^;\u0000-\u001f]{1,100});6;0;1;0;$/.exec(field.fieldArgument || '')?.[1];
    if (!name || destinations.get(name) !== 1) return;
    return parseReference('PAGEREF ' + name + (group === 2 ? '' : ' \\h'))?.code;
  }
  if (
    !kind ||
    field.fieldType !== 'HYPERLINK' ||
    !field.fieldId ||
    (field.fieldName !== undefined && field.fieldName !== 'WordStudio_' + kind)
  )
    return;
  const href = hancomLinkTarget('#', field.fieldArgument);
  if (!href?.startsWith('#') || destinations.get(href.slice(1)) !== 1) return;
  return parseReference(kind + ' ' + href.slice(1) + (group % 2 ? ' \\h' : ''))?.code;
}

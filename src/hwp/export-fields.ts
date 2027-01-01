import { referenceId } from './native-references';
import { parseReference } from '../reference-data';
import { entities } from './cell-content';
import { hancomLinkStart } from './hyperlinks';
import type { HwpDocument } from '@rhwp/core';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import documentLimits from '../../electron/document-limits.json';

/** The HTML bridge flattens fields and the native field insertion API handles
 * only body text. Restore fields in the engine's own HWPX before either final
 * writer, so nested cells retain the same live control and character style. */
export function stageHwpFields(html: string) {
  const prefix = `WORDSTUDIO-FIELD-${crypto.randomUUID()}-`;
  const fields = new Map<string, string>();
  const marker = (control: string) => {
    const token = prefix + fields.size + '-END';
    fields.set(token, control);
    return token;
  };
  let skippedLinks = 0;
  // Word REF labels are ordinary navigable text in Hancom. For page
  // references use its native bookmark page command, retaining cached ink.
  const targets=new Set([...html.matchAll(/<span\b[^>]*\sdata-docx-bookmark="([^"]+)"/g)].map(match=>entities(match[1])));
  const staged = html.replace(/<span\b[^>]*\sdata-word-reference="([^"]+)"[^>]*>([^<]*)<\/span>/g,
    (tag,code:string,label:string)=>{
      const ref=parseReference(entities(code));
      if(!ref || ref.kind==='SEQ' || !targets.has(ref.target) || !label.trim())return tag;
      const id=referenceId(ref, fields.size);
      const control=ref.kind==='PAGEREF' && /^\d{1,8}$/.test(label)?
        '<hp:fieldBegin id="'+id+'" fieldid="'+id+'" type="CROSSREF" name="" editable="0" dirty="0">'+
        '<hp:parameters cnt="1" name=""><hp:stringParam name="Command">?'+ref.target+
        ';6;0;1;0;</hp:stringParam></hp:parameters></hp:fieldBegin>':hancomLinkStart('#'+ref.target,id)?.replace(' name=""', ' name="WordStudio_'+ref.kind+'"');
      if(!control)return tag;
      return marker(control)+label+marker('<hp:fieldEnd beginIDRef="'+id+'"/>');
    }).replace(/<span\b[^>]*\bdata-page-number=["'](PAGE|NUMPAGES)["'][^>]*>[^<]*<\/span>/g, (tag, kind: string) => {
    const type = kind === 'PAGE' ? 'PAGE' : 'TOTAL_PAGE';
    const token = marker('<hp:autoNum num="0" numType="' + type + '"><hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar="" supscript="0"/></hp:autoNum>');
    return tag.replace(/>[^<]*<\/span>$/, '>' + token + '</span>');
  }).replace(/<a\b([^>]*)>([\s\S]*?)<\/a>/gi, (_, attributes: string, label: string) => {
    const href = entities(/(?:^|\s)href=(["'])(.*?)\1/i.exec(attributes)?.[2] ?? '');
    const id = 100000000 + fields.size;
    const start = hancomLinkStart(href, id);
    if (!start || /<(?:img|br|svg)\b/i.test(label) || !label.replace(/<[^>]*>/g, '').trim()) {
      skippedLinks++;
      return label;
    }
    return marker(start) + label + marker('<hp:fieldEnd beginIDRef="' + id + '"/>');
  });
  return { html: staged, skippedLinks, restore(Core: typeof HwpDocument, doc: HwpDocument): HwpDocument {
    if (!fields.size) return doc;
    let size = 0, restored = 0;
    const files = unzipSync(doc.exportHwpx(), { filter: file => {
      if ((size += file.originalSize) > documentLimits.documentInflatedBytes) throw Error('한글 필드 변환 데이터가 너무 큽니다.');
      return true;
    } });
    for (const name of Object.keys(files)) {
      if (!/^Contents\/section\d+\.xml$/.test(name)) continue;
      const xml = strFromU8(files[name]).replace(/<hp:t\b[^>]*>([\s\S]*?)<\/hp:t>/g, (tag: string) => tag.replace(new RegExp(prefix + '\\d+-END', 'g'), token => {
        const type = fields.get(token); if (!type) throw Error('저장할 한글 필드 정보가 올바르지 않습니다.');
        restored++;
        return '</hp:t><hp:ctrl>' + type + '</hp:ctrl><hp:t>';
      })).replace(/<hp:linesegarray\b[^>]*>[\s\S]*?<\/hp:linesegarray>/g, '');
      files[name] = strToU8(xml);
    }
    if (restored !== fields.size) throw Error('일부 한글 필드를 저장하지 못했습니다.');
    return new Core(zipSync(files, { level: 1 }));
  } };
}

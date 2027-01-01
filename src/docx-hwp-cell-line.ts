import { ImportedXmlComponent, Paragraph, type IParagraphOptions } from 'docx';
import { projectedFlowKey } from './hwp-flow-line';
import { hwpCellLineNamespace } from './hwp-cell-line';
import { hwpBodyLineNamespace } from './hwp-body-line';
import { hwpSourceSpacesNamespace, parseHwpSourceWrap } from './hwp-text-advances';
import { paragraphTextAlignment } from './paragraph-text-alignment';
import { wordReflectionXmlAttributes } from './word-reflection';

/** Standard spacing carries the current measured single/multi-line geometry.
 * Ignorable metadata retains the original live HWP spacing policy locally. */
export class HwpCellParagraph extends Paragraph {
  private readonly keepWords: boolean;
  constructor(options: IParagraphOptions & { wordBreak?: unknown }, private readonly policy?: string, private readonly bodyPolicy?: string,
    private readonly autoSpacing?: { de?: unknown; dn?: unknown }, private readonly textAlignment?: unknown,
    private readonly paragraphReflection?: unknown, private readonly sourceSpaces = false, private readonly sourceWrap?: unknown,
    private readonly inlineTableSpaces: boolean | 'after' = false,
    private readonly revisionBreak?: {serial:number;author:string;date:string;deleted:boolean},
    private readonly columnLines?:string, private readonly flowLine?:string) {
    // docx 9.x emits w:wordWrap=0 for its true option and omits false.
    // Word uses 0 for Korean character breaks, 1 for word boundaries.
    const { wordBreak, ...rest } = options;
    super(wordBreak === 'normal' || wordBreak === 'keep-all' ? { ...rest, wordWrap: true } : rest);
    this.keepWords = wordBreak === 'keep-all';
  }
  prepForXml(context: Parameters<Paragraph['prepForXml']>[0]) {
    const result = super.prepForXml(context), children = result?.['w:p'];
    // docx 9.x emits wordWrap before tabs. CT_PPr requires tabs first;
    // readers accepting the wrong order do not make the package valid OOXML.
    let properties = Array.isArray(children) && children.find((entry: any) => Array.isArray(entry?.['w:pPr']))?.['w:pPr'];
    if (Array.isArray(properties)) {
      const wrap = properties.findIndex((entry: any) => entry && 'w:wordWrap' in entry);
      const tabs = properties.findIndex((entry: any) => entry && 'w:tabs' in entry);
      if (wrap >= 0 && this.keepWords) properties[wrap]['w:wordWrap'] = [{ _attr: { 'w:val': '1' } }];
      if (wrap >= 0 && tabs > wrap) properties.splice(wrap, 0, properties.splice(tabs, 1)[0]);
    }
    const automatic = [['w:autoSpaceDE', this.autoSpacing?.de], ['w:autoSpaceDN', this.autoSpacing?.dn]]
      .filter(([, value]) => typeof value === 'boolean');
    if (automatic.length && Array.isArray(children)) {
      if (!Array.isArray(properties)) { properties = []; children.splice(children[0]?._attr ? 1 : 0, 0, { 'w:pPr': properties }); }
      for (const [name] of automatic) { const at = properties.findIndex((p: any) => p && (name as string) in p); if (at >= 0) properties.splice(at, 1); }
      // CT_PPr places these after wordWrap and before bidi/spacing/indent.
      const later = new Set(['bidi','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing','mirrorIndents','suppressOverlap','jc','textDirection','textAlignment','textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange'].map(n => 'w:' + n));
      const at = properties.findIndex((p: any) => p && Object.keys(p).some(n => later.has(n)));
      properties.splice(at < 0 ? properties.length : at, 0, ...automatic.map(([name, value]) => ({ [name as string]: [{ _attr: { 'w:val': String(value) } }] })));
    }
    const vertical = paragraphTextAlignment(this.textAlignment);
    if (vertical && Array.isArray(children)) {
      if (!Array.isArray(properties)) { properties = []; children.splice(children[0]?._attr ? 1 : 0, 0, { 'w:pPr': properties }); }
      const previous = properties.findIndex((p: any) => p && 'w:textAlignment' in p);
      if (previous >= 0) properties.splice(previous, 1);
      const later = new Set(['textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange'].map(n => 'w:' + n));
      const at = properties.findIndex((p: any) => p && Object.keys(p).some(n => later.has(n)));
      properties.splice(at < 0 ? properties.length : at, 0, { 'w:textAlignment': [{ _attr: { 'w:val': vertical } }] });
    }
    const reflection = wordReflectionXmlAttributes(this.paragraphReflection);
    if ((reflection || this.revisionBreak) && Array.isArray(children)) {
      if (!Array.isArray(properties)) { properties = []; children.splice(children[0]?._attr ? 1 : 0, 0, { 'w:pPr': properties }); }
      let run = properties.find((entry: any) => Array.isArray(entry?.['w:rPr']))?.['w:rPr'];
      if (!run) {
        run = [];
        const next = properties.findIndex((entry: any) => entry && ('w:sectPr' in entry || 'w:pPrChange' in entry));
        properties.splice(next < 0 ? properties.length : next, 0, { 'w:rPr': run });
      }
      if (this.revisionBreak) {
        const { serial, author, date, deleted } = this.revisionBreak;
        run.unshift({[deleted?'w:del':'w:ins']:[{_attr:{'w:id':serial,'w:author':author,...(date?{'w:date':date}:{})}}]});
      }
      if (reflection)run.push(new ImportedXmlComponent('w14:reflection', reflection).prepForXml(context));
    }
    const sourceWrap = parseHwpSourceWrap(this.sourceWrap);
    const wrap = sourceWrap && (this.sourceSpaces || sourceWrap.nestedMeasure || sourceWrap.fixedCell || sourceWrap.ends.length === 1 || sourceWrap.nestedHanging || sourceWrap.scaledCellLine ||
      sourceWrap.columnWidth !== undefined || sourceWrap.columnCellHeight !== undefined || sourceWrap.expandedRowHeight !== undefined ||
      sourceWrap.authoredCellFace || sourceWrap.cellInk || sourceWrap.cellTopLeading || sourceWrap.cellWidthFallback || sourceWrap.inlineTextBox || sourceWrap.noteTerminal || sourceWrap.floatingTextBox)
      ? sourceWrap : sourceWrap?.authoredBodyLines &&
        { fingerprint: sourceWrap.fingerprint, ends: sourceWrap.ends, authoredBodyLines: sourceWrap.authoredBodyLines };
    if ((this.policy || this.bodyPolicy || this.inlineTableSpaces || this.sourceSpaces || this.columnLines || this.flowLine || wrap) && Array.isArray(children)) {
      const flowKey=this.flowLine ? projectedFlowKey((tag,key)=>{
        const prop=Array.isArray(properties)?properties.find((v:any)=>v?.['w:'+tag])?.['w:'+tag]:undefined;
        const container=Array.isArray(prop)?prop.find((v:any)=>v?._attr):prop;
        return container?._attr?.['w:'+key];
      }):'';
      let attributes = children.find((entry: any) => entry && '_attr' in entry)?.['_attr'];
      if (!attributes) { attributes = {}; children.unshift({ _attr: attributes }); }
      Object.assign(attributes, {
        'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
        'mc:Ignorable': [this.policy && 'wsh', (this.bodyPolicy || this.inlineTableSpaces) && 'wsb',
          (this.sourceSpaces || this.columnLines || this.flowLine || wrap) && 'wsa'].filter(Boolean).join(' '),
        'mc:PreserveAttributes': [this.policy && 'wsh:cellLine', this.bodyPolicy && 'wsb:bodyLine',
          this.inlineTableSpaces && 'wsb:inlineTableSpaces', this.sourceSpaces && 'wsa:fixed', this.columnLines && 'wsa:columnLines', this.flowLine && 'wsa:flowLine', wrap && 'wsa:wrap'].filter(Boolean).join(' '),
        ...(this.policy ? { 'xmlns:wsh': hwpCellLineNamespace, 'wsh:cellLine': this.policy } : {}),
        ...(this.bodyPolicy || this.inlineTableSpaces ? { 'xmlns:wsb': hwpBodyLineNamespace } : {}),
        ...(this.bodyPolicy ? { 'wsb:bodyLine': this.bodyPolicy } : {}),
        ...(this.inlineTableSpaces ? { 'wsb:inlineTableSpaces': this.inlineTableSpaces === 'after' ? '2' : '1' } : {}),
        ...(this.sourceSpaces || this.columnLines || this.flowLine || wrap ? { 'xmlns:wsa': hwpSourceSpacesNamespace } : {}),
        ...(this.sourceSpaces ? { 'wsa:fixed': '1' } : {}),
        ...(this.columnLines ? { 'wsa:columnLines': this.columnLines } : {}),
        ...(this.flowLine ? { 'wsa:flowLine': flowKey+'.'+this.flowLine } : {}),
        ...(wrap ? { 'wsa:wrap': JSON.stringify(wrap) } : {}),
      });
    }
    return result;
  }
}

/** Only the otherwise empty break carrier gets the optional extension.
 * Word sees the same w:br even when a different editor drops the guide. */
export class MeasuredPageBreak extends Paragraph {
  constructor(options: IParagraphOptions, private readonly key: string) {
    super(options);
  }
  prepForXml(context: Parameters<Paragraph['prepForXml']>[0]) {
    const result = super.prepForXml(context);
    const children = result?.['w:p'];
    if (Array.isArray(children)) {
      let attrs = children.find((item: any) => item && '_attr' in item)?._attr;
      if (!attrs) { attrs = {}; children.unshift({ _attr: attrs }); }
      Object.assign(attrs, {
        'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
        'xmlns:wsa': hwpSourceSpacesNamespace, 'mc:Ignorable': 'wsa',
        'mc:PreserveAttributes': 'wsa:measuredCut', 'wsa:measuredCut': this.key,
      });
    }
    return result;
  }
}

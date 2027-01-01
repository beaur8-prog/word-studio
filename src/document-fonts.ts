import type { Editor } from '@tiptap/core';
import { Fragment, type Node as DocumentNode, type Attrs } from '@tiptap/pm/model';
import { Selection } from '@tiptap/pm/state';
import type { PageSettings } from './types';
import { activeHwpLatinFont, hwpLatinFont, hwpLatinFontAttribute } from './hwp-latin-font';

const aliases: Record<string,string> = {
  '맑은 고딕':'Malgun Gothic', '바탕':'Batang', '바탕체':'BatangChe', '돋움':'Dotum',
  '돋움체':'DotumChe', '굴림':'Gulim', '굴림체':'GulimChe', '궁서':'Gungsuh', '궁서체':'GungsuhChe',
};
const generic = /^(?:initial|inherit|unset|revert|default|system-ui|ui-(?:serif|sans-serif|monospace|rounded)|serif|sans-serif|monospace|math|cursive|emoji|fantasy)$/i;
const stories = ['headerHtml','footerHtml','firstHeaderHtml','firstFooterHtml','evenHeaderHtml','evenFooterHtml'] as const;
const maxFamilies = 256;
const installed = new Map<string, Promise<boolean>>();
export const replacementChoices = ['Noto Sans KR','Noto Serif KR','Malgun Gothic','Batang','Dotum','Apple SD Gothic Neo',
  'AppleMyungjo','Arial','Times New Roman','Courier New','Calibri','Cambria','Verdana','Georgia'];
export const recommendedFont = (name: string) =>
  /mono|courier|consolas|고정폭/i.test(name) ? 'Noto Sans KR' :
  /serif|명조|바탕|궁서|신명|batang|myeongjo|times|cambria|books?|georgia/i.test(name) ? 'Noto Serif KR' : 'Noto Sans KR';

function primary(value: unknown) {
  if (typeof value !== 'string' || value.length > 1024) return '';
  const name = value.split(',')[0].trim().replace(/^(["'])(.*)\1$/,'$2').trim().normalize('NFC');
  return name && name.length <= 128 && !generic.test(name) && !/["'()\\;{}<>\x00-\x1f\x7f]/.test(name) ? name : '';
}
function key(value: unknown) {
  const name = primary(value);
  return (Object.hasOwn(aliases, name) ? aliases[name] : name).toLowerCase();
}
export function safeFontName(input: string) {
  return !!input && input === primary(input) && !/[,:]/.test(input);
}
function probeLocal(name: string): Promise<boolean> {
  const id = key(name);
  if (!id) return Promise.resolve(false);
  if (installed.has(id)) return installed.get(id)!;
  const candidates = [name, name.replace(/\s/g,''), name + ' Regular', name.replace(/\s/g,'') + '-Regular'];
  for (const [ko,en] of Object.entries(aliases)) if (id === en.toLowerCase()) candidates.push(ko,en,en.replace(/\s/g,''));
  const probe = (async () => {
    if (typeof FontFace === 'undefined') return false;
    try {
      // document.fonts.check alone is true for arbitrary nonexistent names,
      // and CSS aliases can hide an absent original. Probe local() only.
      const src = [...new Set(candidates)].map(c => 'local(' + JSON.stringify(c) + ')').join(',');
      const face = new FontFace('WordStudioLocalProbe', src);
      await face.load();
      return true;
    } catch { return false; }
  })();
  if (installed.size >= 512) installed.clear();
  installed.set(id, probe);
  return probe;
}
export function bundledFont(name: string) {
  return [...document.fonts].some(face => key(face.family) === key(name) && face.status !== 'error' && !/^U\+0$/i.test(face.unicodeRange));
}
export async function availableReplacement(name: string) {
  return safeFontName(name) && (bundledFont(name) || await probeLocal(name));
}
export interface MissingFont { key: string; name: string; count: number; compatible: boolean; }
export interface FontAudit { missing: MissingFont[]; total: number; limited: boolean; }

function pageOf(node: DocumentNode) {
  if (!['sectionBreak','sectionContent'].includes(node.type.name) || !node.attrs.page) return;
  try { return JSON.parse(node.attrs.page) as PageSettings; } catch { return; }
}
function mapStories<T extends Partial<PageSettings>>(page: T, transform: (family: string) => string | undefined) {
  let output = page;
  for (const area of stories) {
    const html = page[area];
    if (!html || !/font-family|data-hwp-latin-font/i.test(html)) continue;
    // An inert template never fetches images or external CSS from a story.
    const template = document.createElement('template');
    template.innerHTML = html;
    let changed = false;
    for (const el of template.content.querySelectorAll<HTMLElement>('[style]')) {
      const old = el.style?.fontFamily;
      if (!old) continue;
      const latin = activeHwpLatinFont(el.getAttribute(hwpLatinFontAttribute), old);
      const next = transform(old);
      const other = latin && transform(latin);
      if (!next && !other) continue;
      if (next) el.style.fontFamily = JSON.stringify(next);
      if (latin) {
        const split = hwpLatinFont(next || old, other || latin);
        if (split) el.setAttribute(hwpLatinFontAttribute,split); else el.removeAttribute(hwpLatinFontAttribute);
      }
      changed = true;
    }
    if (changed) output = { ...output, [area]:template.innerHTML };
  }
  return output;
}

export async function auditDocumentFonts(doc: DocumentNode, page: PageSettings, signal?: AbortSignal): Promise<FontAudit> {
  const used = new Map<string, MissingFont>();
  let limited = false;
  const add = (font: unknown) => {
    const id = key(font);
    if (!id) return;
    const found = used.get(id);
    if (found) found.count++;
    else if (used.size < maxFamilies) used.set(id, {key:id, name:primary(font), count:1, compatible:false});
    else limited = true;
  };
  const seenStories = new Set<string>();
  const scan = (p: PageSettings) => {
    for (const area of stories) {
      const html = p[area];
      if (!html || seenStories.has(html)) continue;
      seenStories.add(html); mapStories({[area]:html}, face => {add(face); return undefined;});
    }
  };
  scan(page);
  doc.descendants(node => {
    const p = pageOf(node);
    if (p) scan(p);
    add(node.attrs.paragraphFont); add(node.attrs.fontFamily);
    for (const mark of node.marks) if (mark.type.name === 'textStyle') {
      add(mark.attrs.fontFamily); add(activeHwpLatinFont(mark.attrs.hwpLatinFont, mark.attrs.fontFamily));
    }
  });
  const entries = [...used.values()], missing: MissingFont[] = [];
  for (let i = 0; i < entries.length; i += 6) {
    signal?.throwIfAborted();
    const result = await Promise.all(entries.slice(i,i+6).map(async entry => {
      if (await probeLocal(entry.name)) return;
      const compatible = bundledFont(entry.name);
      if (compatible && /^noto (sans|serif) kr$/i.test(entry.name)) return;
      return { ...entry, compatible };
    }));
    for (const item of result) if (item) missing.push(item);
  }
  return {missing:missing.sort((a,b)=>b.count-a.count), total:entries.length, limited};
}

export interface FontFitOptions {
  measure: boolean;
  width: number;
  leading: number;
}
const clamp = (v: number, min: number, max: number) => Number.isFinite(v) ? Math.min(max, Math.max(min, v)) : 0;
const cssPixels = (value: unknown, fallback: number) => {
  if (typeof value !== 'string' || !/^-?[\d.]+(pt|px)$/.test(value)) return fallback;
  const n = parseFloat(value) * (value.endsWith('pt') ? 4/3 : 1);
  return Number.isFinite(n) ? n : fallback;
};

/** Preserve the advance of the installed substitute as seen immediately
 * before the change. Prefer the declared physical pitch over a font strut.
 * Write tracking in whole DOCX twips so saves don't re-fit or round it again. */
type TextMeasure = {width:number; height:number};
function fontMetrics() {
  // Canvas and DOM can disagree about fallback spaces, kerning and face
  // metrics. Batch all reads after insertion, without a reflow per run.
  const cache = new Map<string, TextMeasure>();
  const pending = new Map<string, {el:HTMLSpanElement; count:number}>();
  const root = document.createElement('div');
  root.className = 'tiptap';
  root.style.cssText = 'position:fixed;left:-100000px;top:0;width:1px;height:1px;min-height:0;overflow:hidden;contain:strict;pointer-events:none;visibility:hidden';
  root.setAttribute('aria-hidden','true');
  let active = false;
  function measure(face: string, text: string, style: string, size: number) {
    const sample = Array.from(text.slice(0,256)).slice(0,128);
    if (!sample.length) return;
    const id = [face,size,style,sample.join('')].join('\n');
    if (active) return cache.get(id);
    if (pending.size >= 1024) flush(false);
    if (!pending.has(id) && !cache.has(id) && cache.size < 16384) {
      const el = document.createElement('span');
      el.style.cssText = 'display:block;white-space:pre;width:max-content;margin:0;padding:0;line-height:normal;letter-spacing:normal';
      el.style.fontFamily = JSON.stringify(face);
      el.style.fontSize = size + 'px';
      [el.style.fontStyle,el.style.fontWeight] = style.split(' ');
      el.textContent = sample.join('');
      root.append(el);
      pending.set(id, { el, count:sample.length });
    }
  }
  function flush(done = true) {
    active = done;
    if (!pending.size) return;
    document.body.append(root);
    try {
      for (const [id,{el,count}] of pending) {
        const box = el.getBoundingClientRect();
        if (box.width > 0 && box.height > 0) cache.set(id,{width:box.width/count, height:box.height});
      }
    } finally { root.remove(); pending.clear(); }
  }
  return {measure,flush};
}

export function replaceDocumentFonts(editor: Editor, page: PageSettings, replacements: Map<string,string>, fit: FontFitOptions) {
  const { state } = editor, { schema } = state;
  const names = new Map<string,string>();
  for (const [name, target] of replacements) {
    if (!primary(name) || !safeFontName(target)) throw Error('올바른 글꼴 이름을 입력하세요.');
    if (key(name) !== key(target)) names.set(key(name),target);
  }
  const change = (value: unknown) => names.get(key(value));
  const {measure,flush} = fontMetrics();
  const storyCache = new Map<string, PageSettings>();
  const withStory = (p: PageSettings) => {
    const id = JSON.stringify(p);
    if (!storyCache.has(id)) storyCache.set(id, mapStories(p,change));
    return storyCache.get(id)!;
  };
  let runs = 0, widths = 0, lines = 0;
  const width = clamp(fit.width, -10, 10)/100;
  const leading = clamp(fit.leading, -10, 10)/100;
  // Rebuild only affected branches. A single replacement avoids quadratic
  // step mapping on books with tens of thousands of text runs.
  let preparing = fit.measure || width !== 0;
  function visit(node: DocumentNode, inherited = '', size = 11*4/3, pitch?: { before:number; after:number; touched:boolean }): DocumentNode {
    let attrs: Attrs = node.attrs;
    const assign = (patch: Attrs) => { attrs = {...attrs, ...patch}; };
    const section = preparing ? undefined : pageOf(node);
    if (section && stories.some(area=>section[area])) {
      const next = withStory(section);
      if (JSON.stringify(next) !== JSON.stringify(section)) assign({page:JSON.stringify(next)});
    }
    for (const prop of ['paragraphFont','fontFamily']) {
      const target = change(node.attrs[prop]);
      if (target) assign({[prop]:target});
    }
    const original = primary(node.attrs.paragraphFont) || primary(node.attrs.fontFamily) || inherited;
    size = cssPixels(node.attrs.paragraphSize || node.attrs.fontSize, size);
    if (node.isText) {
      const style = schema.marks.textStyle.isInSet(node.marks);
      const old = style?.attrs || {};
      const base = primary(old.fontFamily) || original;
      const latin = activeHwpLatinFont(old.hwpLatinFont, old.fontFamily);
      const target = change(base), latinTarget = latin && change(latin);
      const runSize = clamp(cssPixels(old.fontSize, size), 1, 512);
      if (!target && !latinTarget) {
        if (pitch) {
          pitch.before = Math.max(pitch.before, runSize);
          pitch.after = Math.max(pitch.after, runSize);
        }
        return node;
      }
      const family = target || base;
      const next: Record<string,unknown> = {...old, fontFamily:family};
      if (latin) next.hwpLatinFont = hwpLatinFont(family,latinTarget || latin) ?? null;
      const text = node.text || '';
      const useLatin = !!latin && !/[^\x00-\x7f]/.test(text);
      const flags = (node.marks.some(m=>m.type.name==='italic') ? 'italic' : 'normal') +
        (node.marks.some(m=>m.type.name==='bold') ? ' 700' : ' 400');
      const before = fit.measure && measure(useLatin ? latin! : base, text, flags, runSize);
      const after = (fit.measure || width !== 0) && measure(useLatin ? latinTarget || latin! : family, text, flags, runSize);
      if (preparing) return node;
      if (pitch) {
        pitch.touched = true;
        pitch.before = Math.max(pitch.before, before ? before.height : runSize);
        pitch.after = Math.max(pitch.after, after && before ? after.height : runSize);
      }
      // Preserve explicit character scaling, fixed advances and complex
      // shaping. Negative kerning on combining text can overlap glyphs.
      if (after && (before || width) && !old.hwpWordSpace && !old.hwpSourceTracking && !old.characterScale &&
          !/[\p{Mark}\u200c\u200d\t\u0590-\u0dff]/u.test(text) &&
          (!old.letterSpacing || /^-?[\d.]+(?:px|pt)$/.test(old.letterSpacing))) {
        const correction = clamp((before ? before.width : after.width)*(1+width) - after.width, -runSize*.12, runSize*.12);
        const twips = Math.round((cssPixels(old.letterSpacing,0)+correction)*15);
        if (Math.abs(correction) >= 1/30) {
          next.letterSpacing = twips ? (twips/20) + 'pt' : null;
          widths++;
        }
      }
      runs++;
      return node.mark(schema.marks.textStyle.create(next).addToSet(node.marks));
    }
    const line = node.isTextblock ? {before:0,after:0,touched:false} : undefined;
    let changed = false;
    const children: DocumentNode[] = [];
    node.forEach(child => {
      const updated = visit(child,original,size,line);
      if (updated !== child) changed = true;
      children.push(updated);
    });
    if (preparing) return node;
    if (line?.touched && !attrs.hwpBodyLine && !attrs.hwpCellLine && !attrs.hwpSourceWrap) {
      const old = attrs.lineSpacing;
      const auto = attrs.wordLineRule === 'auto' || old === 'normal';
      const ratio = auto && fit.measure && line.after ? clamp(line.before/line.after,.94,1.06) : 1;
      // CSS unitless leading is independent of the font strut. Only
      // compensate automatic Word lines or an explicit manual adjustment.
      if (leading || ratio !== 1) {
        const factor = ratio*(1+leading);
        if (typeof old === 'string' && /(?:px|pt)$/.test(old) && leading) {
          assign({lineSpacing:Math.round(cssPixels(old,0)*factor*15)/20 + 'pt'}); lines++;
        } else if (!old || old === 'normal' || /^[\d.]+%?$/.test(old)) {
          const value = old === 'normal' ? 1 : old ? parseFloat(old)/(String(old).endsWith('%') ? 100 : 1) : 1.65;
          if (value > 0) { assign({lineSpacing:String(Math.round(value*factor*240)/240)}); lines++; }
        }
      }
    }
    if (!changed && attrs === node.attrs) return node;
    if (attrs.hwpFlowGrid) assign({ hwpFlowGrid: null });
    if (attrs.hwpFlowLine) assign({ hwpFlowLine: null });
    if (attrs.hwpColumnLines) assign({ hwpColumnLines: null });
    return node.type.createChecked(attrs, changed ? Fragment.fromArray(children) : node.content, node.marks);
  }
  if (preparing) {
    visit(state.doc);
    flush();
    preparing = false;
  }
  const doc = visit(state.doc);
  const tr = state.tr.setMeta('studioStructure',true);
  if (doc !== state.doc) {
    tr.replaceWith(0, state.doc.content.size, doc.content);
    tr.setSelection(Selection.fromJSON(tr.doc, state.selection.toJSON()));
    if (state.storedMarks) tr.setStoredMarks(state.storedMarks);
  }
  const updated = withStory(page);
  return { tr, page:JSON.stringify(updated) === JSON.stringify(page) ? page : updated, runs, widths, lines };
}

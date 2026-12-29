/** The original installed face always wins. Optional fallback faces are view
 * resources: requested font names, source point sizes and DOCX stay unchanged. */
export type FontFallbackFamily = {
  family: string;
  wordBodyStrut?: true;
  unicodeRange?: string;
  faces: readonly {
    names: readonly string[]; weight: string; style: string; url: string;
    ascent: string; descent: string;
  }[];
};

// Unmodified TeX Gyre Adventor 2.501, GFL/LPPL. Advance widths were compared
// against real Word Century Gothic output, including a separate four-face
// probe. CSS overrides reproduce its hhea strut, not a page-count multiplier:
// regular/italic 1989/2048, bold 2032/2048, bold italic 2060/2048; descent 451/2048.
// See electron/licenses/TeXGyreAdventor-README.txt for scope and known differences.
const families: readonly FontFallbackFamily[] = [{
  family: 'Century Gothic',
  wordBodyStrut: true,
  faces: [
    { names: ['Century Gothic', 'CenturyGothic'], weight: '400', style: 'normal',
      url: new URL('./assets/fonts/texgyreadventor-regular.otf', import.meta.url).href,
      ascent: '97.119140625%', descent: '22.021484375%' },
    { names: ['Century Gothic Bold', 'CenturyGothic-Bold'], weight: '700', style: 'normal',
      url: new URL('./assets/fonts/texgyreadventor-bold.otf', import.meta.url).href,
      ascent: '99.21875%', descent: '22.021484375%' },
    { names: ['Century Gothic Italic', 'CenturyGothic-Italic'], weight: '400', style: 'italic',
      url: new URL('./assets/fonts/texgyreadventor-italic.otf', import.meta.url).href,
      ascent: '97.119140625%', descent: '22.021484375%' },
    { names: ['Century Gothic Bold Italic', 'CenturyGothic-BoldItalic'], weight: '700', style: 'italic',
      url: new URL('./assets/fonts/texgyreadventor-bolditalic.otf', import.meta.url).href,
      ascent: '100.5859375%', descent: '22.021484375%' },
  ],
}];

function isCompatRenderer() {
  if (window.wordDesktop) return ['darwin', 'linux'].includes(window.wordDesktop.platform);
  return /^(Mac|Linux)/.test(navigator.platform) || /\bAndroid\b/i.test(navigator.userAgent);
}

// These aliases are for display and print only. Each cut probes its own
// full and PostScript names before falling back to a bundled Latin subset.
function officeLatinProfiles(): FontFallbackFamily[] {
  const asset = (name: string) => new URL('latin/' + name + '.woff2', document.baseURI).href;
  const regular = asset('studio-plain-400-normal');
  const bold = asset('studio-plain-700-normal');
  const italic = asset('studio-plain-400-italic');
  const boldItalic = asset('studio-plain-700-italic');
  // The two upright Leaf cuts and regular Book have adjusted advances.
  // Reuse Studio Plain for other cuts without measured spacing.
  const profile = (family: string, normalUrl: string, boldUrl: string): FontFallbackFamily => {
    const ps = family.replace(/ /g, '');
    const regularNames = [...new Set([family, ps, family.replace(' ', '-'), family + ' Regular', ps + '-Regular'])];
    return {
      family, wordBodyStrut: true, unicodeRange: 'U+20-024F,U+2000-206F,U+20AC',
      faces: [
        { names: regularNames, weight: '400', style: 'normal', url: normalUrl },
        { names: [family + ' Bold', ps + '-Bold'], weight: '700', style: 'normal', url: boldUrl },
        { names: [family + ' Italic', ps + '-Italic'], weight: '400', style: 'italic', url: italic },
        { names: [family + ' Bold Italic', ps + '-BoldItalic'], weight: '700', style: 'italic', url: boldItalic },
      ].map(face => ({ ...face, ascent: '95.21484375%', descent: '26.85546875%' })),
    };
  };
  return [
    profile('Calibri', regular, bold),
    profile('Calibri Light', asset('studio-book-regular'), bold),
    profile('Candara', asset('studio-leaf-regular'), asset('studio-leaf-bold')),
  ];
}

/** A partial family maps only measured regular/italic Latin faces. Other
 * weights retain the browser's installed fallback, instead of synthesizing
 * bold from our regular face. An original installed face disables this alias. */
export type RegularFontFallbackFamily = {
  family: string;
  nativeNames: readonly string[];
  faces: readonly { style: 'normal'|'italic'; source: string; ascent: string; descent: string; unicodeRange: string }[];
};
const gillSans: RegularFontFallbackFamily = {
  family: 'Gill Sans MT',
  nativeNames: ['Gill Sans MT', 'GillSansMT', 'Gill Sans MT Bold', 'GillSansMT-Bold',
    'Gill Sans MT Italic', 'GillSansMT-Italic', 'Gill Sans MT Bold Italic', 'GillSansMT-BoldItalic'],
  // Keep the native MT probes on every platform. On a Mac without MT the
  // local Gill Sans pair leaves bold table runs in Times. Skip that partial
  // alias and use all four Studio Humanist cuts together instead.
  faces: typeof window !== 'undefined' && import.meta.env.STUDIO_COMPAT_FONTS && isCompatRenderer() ? [] : [
    { style: 'normal', source: 'local("GillSans")', ascent: '92.919921875%', descent: '23.046875%', unicodeRange: 'U+20-024F,U+2000-206F' },
    { style: 'italic', source: 'local("GillSans-Italic")', ascent: '92.919921875%', descent: '23.046875%', unicodeRange: 'U+20-024F,U+2000-206F' },
  ],
};
const registeredRegularFamilies = new Map<string, FontFace[]>();

// Only our measured fallback faces opt into fractional Word line metrics.
// Native faces and unrelated web fonts keep their existing normal line boxes.
const metricFaces = new Map<FontFace, { family: string; weight: string; style: string; ratio: number; bodyRatio?: number }>();
export const wordFontMetricsChanged = 'studio-word-font-metrics-changed';

// The print WebView receives HTML, not the editor's FontFaceSet. Only record
// built-in profiles, never document fonts, caller-provided URLs or probe faces.
let printSources: Map<FontFace, string> | undefined;

export function enableAndroidPrintFonts() {
  printSources ??= new Map();
}

export function androidPrintFontCSS() {
  if (!printSources) return '';
  const rules = [];
  for (const [face, source] of printSources) {
    if (!document.fonts.has(face) || face.status === 'error') continue;
    rules.push(`@font-face{font-family:${JSON.stringify(face.family.replace(/["']/g, ''))};src:${source};` +
      `font-weight:${face.weight};font-style:${face.style};unicode-range:${face.unicodeRange};` +
      `ascent-override:${face.ascentOverride};descent-override:${face.descentOverride};line-gap-override:${face.lineGapOverride}}`);
  }
  return rules.join('\n').replaceAll('<', '%3C');
}

let calibriSpaceProbe: CanvasRenderingContext2D | null = null;
// The local-face probe outranks a system alias returned for a missing family.
export function usesCalibriSpaceFallback() { return calibriSpaceProbe !== null; }
const calibriSpaceRatios = new Map<string, number | null>();
const calibriNormalBoxes = new Map<string, number>();
const appleRegularProbeFamily = 'Studio Apple Gothic space probe';
const calibriRegularSpaceEm = 463 / 2048;

async function initializeCalibriSpaceProbe(changed: () => void) {
  const findLocal = (family: string, names: string[]) =>
    new FontFace(family, names.map(name => `local(${JSON.stringify(name)})`).join(',')).load();
  try {
    await findLocal('Studio Calibri presence probe', ['Calibri', 'Calibri Regular', 'Calibri-Regular']);
    return;
  } catch { /* Proceed only when the original regular face is unavailable. */ }
  try {
    const apple = await findLocal(appleRegularProbeFamily, ['AppleSDGothicNeo-Regular']);
    calibriSpaceProbe = document.createElement('canvas').getContext('2d');
    if (!calibriSpaceProbe) return;
    document.fonts.add(apple);
    document.fonts.addEventListener('loadingdone', () => calibriSpaceRatios.clear());
    changed();
  } catch { /* Other fallback faces retain their own spacing. */ }
}

/** The retained Word PDFs use the regular Calibri U+0020 design advance
 * 463/2048 em. Keep the chosen fallback's characters and compensate only
 * for ordinary spaces after verifying the active face's measured advances. */
export function wordFallbackSpaceAdjustment(paragraph: HTMLElement, css: CSSStyleDeclaration) {
  const probe = calibriSpaceProbe;
  if (!probe || css.fontWeight !== '400' || css.fontStyle !== 'normal' ||
      css.fontFamily.split(',')[0].replace(/["']/g, '').trim().toLowerCase() !== 'calibri') return null;
  if ([...document.fonts].some(face => face.family.replace(/["']/g, '').toLowerCase() === 'calibri')) return null;
  const apple = JSON.stringify(appleRegularProbeFamily);
  const lang = (paragraph.closest('[lang]') as HTMLElement | null)?.lang ?? '';
  const key = JSON.stringify([css.fontFamily, lang]);
  if (!calibriSpaceRatios.has(key)) {
    // A disconnected canvas resolves a missing name using its own locale.
    // Match the browser's DOM fallback in the paragraph's actual language.
    const sample = document.createElement('span');
    sample.lang = lang;
    sample.style.cssText = 'position:fixed;visibility:hidden;left:-10000px;white-space:pre;font:64px serif';
    document.body.append(sample);
    const widths = (family: string) => {
      sample.style.fontFamily = family;
      return ['Wm', 'i', '0', ' '].map(text => {
        sample.textContent = text;
        return sample.getBoundingClientRect().width;
      });
    };
    const actual = widths(css.fontFamily), expected = widths(apple);
    sample.remove();
    probe.font = `64px ${apple}`;
    const ratio = actual[3] > 0 && actual.every((width, i) => width === expected[i]) ? probe.measureText(' ').width / 64 : null;
    if (calibriSpaceRatios.size >= 64) calibriSpaceRatios.clear();
    calibriSpaceRatios.set(key, ratio);
  }
  const ratio = calibriSpaceRatios.get(key);
  if (ratio == null) return null;
  const adjustment = parseFloat(css.fontSize) * (calibriRegularSpaceEm - ratio);
  return Number.isFinite(adjustment) && adjustment < 0 ? adjustment : null;
}

export function wordFallbackCanvasStrut(paragraph: HTMLElement, css: CSSStyleDeclaration) {
  if (wordFallbackSpaceAdjustment(paragraph, css) === null) return null;
  const probe = calibriSpaceProbe;
  if (!probe) return null;
  const cached = calibriNormalBoxes.get(css.fontSize);
  if (cached !== undefined) return cached;
  probe.font = `${css.fontSize} ${JSON.stringify(appleRegularProbeFamily)}`;
  const box = probe.measureText('Ag');
  const height = box.fontBoundingBoxAscent + box.fontBoundingBoxDescent;
  if (!Number.isFinite(height) || height <= 0) return null;
  if (calibriNormalBoxes.size >= 64) calibriNormalBoxes.clear();
  calibriNormalBoxes.set(css.fontSize, height);
  return height;
}

export function wordFallbackLineHeight(css: CSSStyleDeclaration, text: string, bodyStrut = false) {
  if (!/^[\u0020-\u024f\u2000-\u206f]*$/.test(text)) return null;
  const family = css.fontFamily.split(',')[0].replace(/["']/g, '').trim().toLowerCase();
  for (const [face, metric] of metricFaces) {
    if (metric.family === family && metric.weight === css.fontWeight && metric.style === css.fontStyle &&
      face.status === 'loaded' && document.fonts.has(face)) {
      const ratio = bodyStrut ? metric.bodyRatio : metric.ratio;
      return ratio === undefined ? null : parseFloat(css.fontSize) * ratio;
    }
  }
  return null;
}

export async function initializeRegularFontFallback(profile: RegularFontFallbackFamily, changed?: () => void): Promise<'original'|'fallback'|'unavailable'> {
  const key = profile.family.toLowerCase();
  const previous = registeredRegularFamilies.get(key);
  if (previous?.every(face => document.fonts.has(face))) return 'fallback';
  if (previous) for (const face of previous) { document.fonts.delete(face); metricFaces.delete(face); }
  if ([...document.fonts].some(face => face.family.replace(/["']/g, '').toLowerCase() === key)) return 'original';
  const originals = await Promise.all(profile.nativeNames.map(async name => {
    try { await new FontFace('Studio native face check', `local(${JSON.stringify(name)})`).load(); return true; }
    catch { return false; }
  }));
  if (originals.some(Boolean)) return 'original';
  // Both measured styles must be usable before anything shadows the family.
  if (profile.faces.length !== 2 || !['normal','italic'].every(style => profile.faces.some(face => face.style === style))) return 'unavailable';
  const candidates = await Promise.all(profile.faces.map(async data => {
    try {
      const face = new FontFace(profile.family, data.source, { weight: '400', style: data.style,
        ascentOverride: data.ascent, descentOverride: data.descent, lineGapOverride: '0%', unicodeRange: data.unicodeRange });
      await face.load(); return { data, face };
    } catch { return undefined; }
  }));
  if (candidates.some(face => !face)) return 'unavailable';
  const faces = candidates.filter((face): face is NonNullable<typeof face> => !!face);
  const guards: FontFace[] = [];
  try {
    // CSS matches weight first, then its character map. A selected face with
    // no character proceeds to the next family, not another weight. The
    // NUL-only guards keep400 from becoming an unmeasured synthetic700 face.
    for (const { data } of faces) for (const weight of ['1 399','401 1000'])
      guards.push(new FontFace(profile.family, data.source, { weight, style: data.style, unicodeRange: 'U+0' }));
  } catch { return 'unavailable'; }
  const registered = [...faces.map(item => item.face), ...guards];
  for (const face of registered) document.fonts.add(face);
  for (const { face, data } of faces) metricFaces.set(face, { family: key, weight: '400', style: data.style,
    ratio: (parseFloat(data.ascent) + parseFloat(data.descent)) / 100 });
  registeredRegularFamilies.set(key, registered);
  if (changed) changed(); else document.dispatchEvent(new Event(wordFontMetricsChanged));
  return 'fallback';
}

// Use a complete set of OFL Latin substitutes only when neither the native
// family nor the local regular/italic pair is available. Register atomically
// so a late or unavailable cut cannot leave the paragraph at a different width.
async function initializeGillSans(changed: () => void) {
  const profile = gillSans;
  if (await initializeRegularFontFallback(profile, changed) !== 'unavailable') return;
  const family = profile.family;
  const descriptor = { ascentOverride: '92.919921875%', descentOverride: '23.046875%',
    lineGapOverride: '0%', unicodeRange: 'U+20-024F,U+2000-206F,U+20AC' };
  const sources = [
    ['400', 'normal', new URL('./assets/fonts/studio-humanist-regular.ttf', import.meta.url).href],
    ['400', 'italic', new URL('./assets/fonts/studio-humanist-italic.ttf', import.meta.url).href],
    ['700', 'normal', new URL('./assets/fonts/studio-humanist-bold.ttf', import.meta.url).href],
    ['700', 'italic', new URL('./assets/fonts/studio-humanist-bolditalic.ttf', import.meta.url).href],
  ] as const;
  try {
    const faces = await Promise.all(sources.map(([weight, style, url]) =>
      new FontFace(family, `url(${JSON.stringify(url)})`, { ...descriptor, weight, style }).load()));
    const key = family.toLowerCase();
    if ([...document.fonts].some(f => f.family.replace(/["']/g, '').toLowerCase() === key)) return;
    for (const face of faces) {
      document.fonts.add(face);
      metricFaces.set(face, { family: key, weight: face.weight, style: face.style, ratio: 2375 / 2048 });
    }
    if (import.meta.env.STUDIO_COMPAT_FONTS && printSources) {
      faces.forEach((face, i) => printSources?.set(face, `url(${JSON.stringify(sources[i][2])})`));
    }
    registeredRegularFamilies.set(key, faces);
    changed();
  } catch { /* A missing optional font does not prevent opening a document. */ }
}

/** Activate the bundled Gothic only where the measured narrow CoreText face
 * is available. Requested installed faces remain first in the CSS stack. */
export async function initializeNarrowKoreanGothic(changed?: () => void): Promise<boolean> {
  let available = false;
  try {
    await new FontFace('Studio narrow Korean Gothic probe', 'local("AppleSDGothicNeo-Regular")').load();
    available = true;
  } catch { /* Other native font environments retain their existing selection. */ }
  const root = document.documentElement, before = root.classList.contains('narrow-korean-gothic');
  root.classList.toggle('narrow-korean-gothic', available);
  if (before !== available) {
    if (changed) changed(); else document.dispatchEvent(new Event(wordFontMetricsChanged));
  }
  return available;
}

// CSS family lookup can resolve an unavailable Windows name through a
// platform fontconfig alias. A local-only face probe admits actual installed
// Korean serif faces; Linux otherwise reaches the bundled Noto face directly.
async function initializeNativeKoreanSerif(changed: () => void) {
  // Batang has proportional Latin punctuation. Preserve its real installed
  // face on Windows before considering any Apple-only substitution.
  try {
    const native = new FontFace('Studio Korean Serif', 'local("Batang"),local("바탕")');
    await native.load(); document.fonts.add(native); changed(); return;
  } catch { /* Probe the Mac face separately; Linux keeps the bundled Noto. */ }
  try {
    // AppleMyungjo gives these five punctuation characters a full-em advance;
    // real Word Batang uses proportional serif advances. A 15pt curly quote
    // measures14.985pt vs4.38pt in the retained same-DOCX PDFs. This can add
    // whole lines and pages. Keep every CJK glyph and authored font/size, and
    // use the installed proportional serif only for the measured characters.
    const body = new FontFace('Studio Korean Serif', 'local("AppleMyungjo")', {
      unicodeRange: 'U+0-B6,U+B8-2017,U+201A-201B,U+201E-10FFFF',
    });
    const punctuation = new FontFace('Studio Korean Serif', 'local("Times New Roman")', {
      unicodeRange: 'U+B7,U+2018-2019,U+201C-201D',
    });
    await Promise.all([body.load(), punctuation.load()]);
    // Register atomically: a missing punctuation face must never leave holes.
    document.fonts.add(body); document.fonts.add(punctuation); changed();
  } catch {
    try {
      const complete = new FontFace('Studio Korean Serif', 'local("AppleMyungjo")');
      await complete.load(); document.fonts.add(complete); changed();
    } catch { /* No native serif: the CSS chain uses bundled Noto Serif KR. */ }
  }
}

export async function initializeWordFontFallbacks(profiles: readonly FontFallbackFamily[] = families) {
  let released = false;
  const changed = () => { if (released) document.dispatchEvent(new Event(wordFontMetricsChanged)); };
  const compat = import.meta.env.STUDIO_COMPAT_FONTS && profiles === families && (printSources !== undefined || isCompatRenderer());
  const initialized = Promise.all([...(compat ? profiles.concat(officeLatinProfiles()) : profiles).flatMap(profile => profile.faces.map(async face => {
    const descriptor = { weight: face.weight, style: face.style };
    try {
      // FontFaceSet.check() also succeeds for a missing system family. Loading
      // a local-only probe really tests availability without OS font permission.
      const native = new FontFace(profile.family,
        face.names.map(name => `local(${JSON.stringify(name)})`).join(','), descriptor);
      await native.load();
      // A CSS family with only a missing bold face would otherwise shadow its
      // installed regular sibling. Register the unchanged native face too.
      document.fonts.add(native); changed();
      if (import.meta.env.STUDIO_COMPAT_FONTS && compat && printSources)
        printSources.set(native, face.names.map(name => `local(${JSON.stringify(name)})`).join(','));
    } catch {
      try {
        const fallback = new FontFace(profile.family, `url(${JSON.stringify(face.url)})`, {
          ...descriptor, display: 'swap', ascentOverride: face.ascent,
          descentOverride: face.descent, lineGapOverride: '0%',
        });
        if (import.meta.env.STUDIO_COMPAT_FONTS && profile.unicodeRange) fallback.unicodeRange = profile.unicodeRange;
        // Register before the editor mounts, but download only if used. The
        // existing loadingdone handlers remeasure lines and page furniture.
        metricFaces.set(fallback, { family: profile.family.toLowerCase(), weight: face.weight, style: face.style,
          ratio: (parseFloat(face.ascent) + parseFloat(face.descent)) / 100,
          // The retained Word same-DOCX probes use a shared Latin line strut
          // across all four cuts. Use this only for the bundled profile.
          bodyRatio: profile.wordBodyStrut ? Math.max(...profile.faces.map(f => (parseFloat(f.ascent) + parseFloat(f.descent)) / 100)) : undefined });
        document.fonts.add(fallback); changed();
        if (import.meta.env.STUDIO_COMPAT_FONTS && compat && printSources)
          printSources.set(fallback, `url(${JSON.stringify(face.url)})`);
      } catch { /* An optional font cannot prevent opening or recovering documents. */ }
    }
  })), ...(profiles === families ? [initializeNativeKoreanSerif(changed), initializeNarrowKoreanGothic(changed),
    compat ? undefined : initializeCalibriSpaceProbe(changed), initializeGillSans(changed)] : [])]);
  // A stalled optional local-font probe must not leave the startup window
  // blank. Late results still register and notify the measurement owners.
  let timer: ReturnType<typeof setTimeout> | undefined;
  try { await Promise.race([initialized, new Promise<void>(resolve => { timer = setTimeout(resolve, 1500); })]); }
  finally { clearTimeout(timer); released = true; }
}

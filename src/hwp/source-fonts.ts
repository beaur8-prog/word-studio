export const sourceFaces: Record<string, readonly string[]> = {
  'malgun gothic': ['Malgun Gothic', 'MalgunGothic', '맑은 고딕'],
  '한양중고딕': ['한양중고딕'],
  '휴먼명조': ['휴먼명조'],
  '돋움': ['돋움', 'Dotum'],
  '돋움체': ['돋움체', 'DotumChe'],
};
export const familyName = (value: string) => {
  const family = value.split(',')[0].trim().replace(/^["']|["']$/g, '').toLowerCase();
  return family === '맑은 고딕' ? 'malgun gothic' : family === 'dotum' ? '돋움' : family === 'dotumche' ? '돋움체' : family === 'gulimche' ? '굴림체' : family;
};
const knownFaces = new Map<string, Promise<boolean>>();

export function fontUnavailable(family: string, aliases: readonly string[] = sourceFaces[family]) {
  if ([...document.fonts].some(font => font.status === 'loaded' && familyName(font.family) === family))
    return Promise.resolve(false);
  const present = knownFaces.get(family);
  if (present) return present;
  const probe = new FontFace('Studio HWP source face check', aliases.map(name =>
    `local(${JSON.stringify(name)})`).join(','));
  const missing = probe.load().then(() => false, () => true);
  knownFaces.set(family, missing);
  return missing;
}

export function missingHwpSourceFace(family: string) {
  return fontUnavailable(family, sourceFaces[family] ?? [family]);
}

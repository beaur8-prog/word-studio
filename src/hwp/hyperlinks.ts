// Shared by the DOM editor and the isolated Hancom worker. Field commands are
// data, never executable HTML. Only the explicitly supported link kinds cross.
function kind(href: string) {
  if (href.length > 4096 || /[\u0000-\u001f\u007f<>"\\]/.test(href)) return;
  if (href.startsWith('#') && href.length > 1) return 0;
  if (/\s/.test(href)) return;
  if (/^mailto:[^@?]+@[^@?]+/i.test(href)) return 2;
  if (/^tel:\+?[\d().-]+$/i.test(href)) return 1;
  if (/^https?:\/\//i.test(href)) {
    try {
      const url = new URL(href);
      if (url.hostname && !url.username && !url.password) return 1;
    } catch { /* malformed */ }
  }
}

export function hancomLinkTarget(label: string, command?: string) {
  if (!label.trim() || !command) return;
  const parts = /^(.+);([012]);0;0;?$/.exec(command);
  if (!parts) return;
  const value = parts[1].replace(/\\([:;?&=])/g, '$1');
  const href = parts[2] === '0' && value.startsWith('?') ? '#' + value.slice(1) : value;
  if (kind(href) !== Number(parts[2])) return;
  // A displayed URI must agree with the actual target. Ordinary labelled
  // links ("홈페이지", for instance) are allowed to differ from their URL.
  const display = label.trim();
  if (/^(?:[a-z][a-z0-9+.-]*:|www\.)/i.test(display) && display !== href) {
    // Word often shows www.example.org without the URL scheme. Keep the
    // entire host, port, path and query check exact even for this spelling.
    if (!/^www\./i.test(display) || !/^https?:\/\//i.test(href) || href.slice(href.indexOf('://') + 3) !== display) return;
  }
  return href;
}

export const xmlText = (text: string) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;')
  .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');

export function hancomLinkStart(href: string, id: number) {
  const type = kind(href);
  if (type === undefined) return;
  const path = type === 0 ? '?' + href.slice(1) : href;
  const command = path.replace(/[:;?]/g, char => '\\' + char) + ';' + type + ';0;0;';
  const params = [
    ['Command', command], ['Path', path], ['Category', 'HWPHYPERLINK_TYPE_' + ['HWP', 'URL', 'EMAIL'][type]],
    ['TargetType', 'HWPHYPERLINK_TARGET_BOOKMARK'], ['DocOpenType', 'HWPHYPERLINK_JUMP_CURRENTTAB'],
  ];
  return '<hp:fieldBegin id="' + id + '" fieldid="' + id + '" type="HYPERLINK" name="" editable="0" dirty="1">' +
    '<hp:parameters cnt="6" name=""><hp:integerParam name="Prop">0</hp:integerParam>' +
    params.map(([name, value]) => '<hp:stringParam name="' + name + '">' + xmlText(value) + '</hp:stringParam>').join('') +
    '</hp:parameters></hp:fieldBegin>';
}

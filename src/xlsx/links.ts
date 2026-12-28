/** Only addresses a click may open: web, mail, phone, and in-workbook. */
export function safeUrl(url: string): boolean {
  // oxlint-disable-next-line no-control-regex
  const clean = url.replace(/[\u0000-\u0020\u00A0\u200B-\u200F]/g, '');
  if (clean.startsWith('#')) return true;
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(clean)?.[1]?.toLowerCase();
  return scheme ? /^(https?|mailto|tel)$/.test(scheme) : !/^[\\/]{2}/.test(clean);
}

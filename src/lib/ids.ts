const ALPHABET = '0123456789abcdefghijklmnopqrstuvwxyz';

/** A short random ID for a record. */
export function newId(length = 14): string {
  // Bytes above 251 would make the first letters more likely.
  let id = '';
  while (id.length < length)
    for (const byte of crypto.getRandomValues(new Uint8Array(length)))
      if (byte < 252 && id.length < length) id += ALPHABET[byte % 36];
  return id;
}

/** 128 random bits for a link that can't be guessed. */
export function newToken(): string {
  const bytes = crypto.getRandomValues(new Uint8Array(16));
  return btoa(String.fromCharCode(...bytes))
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/, '');
}

/**
 * An ID a browser gives to a workbook it makes. The last part comes from the
 * person, so nobody can ask for the ID of somebody else's workbook and learn
 * from the answer that it exists.
 */
export async function newOwnId(userId: string): Promise<string> {
  const id = newId();
  return `${id}-${await ownerMark(id, userId)}`;
}
export async function isOwnId(id: string, userId: string): Promise<boolean> {
  const [random = '', mark, ...rest] = id.split('-');
  return (
    /^[0-9a-z]{14}$/.test(random) &&
    !rest.length &&
    mark === (await ownerMark(random, userId))
  );
}
async function ownerMark(id: string, userId: string): Promise<string> {
  const hash = await crypto.subtle.digest(
    'SHA-256',
    new TextEncoder().encode(`${id} ${userId}`)
  );
  return Array.from(new Uint8Array(hash, 0, 8), (b) =>
    b.toString(16).padStart(2, '0')
  ).join('');
}

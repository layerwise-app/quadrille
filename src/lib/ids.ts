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

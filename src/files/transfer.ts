import { uploadToStorage } from '~/lib/storage';

/** The connection failed, so it's worth trying again. */
export class OfflineError extends Error {}

export const isOffline = (error: unknown) =>
  error instanceof OfflineError ||
  !navigator.onLine ||
  // What browsers throw when a request never got an answer
  error instanceof TypeError ||
  (error instanceof DOMException && error.name === 'TimeoutError');

export const download = (url: string): Promise<Uint8Array> =>
  again(async () => {
    const response = await fetch(url, {
      credentials: 'same-origin',
      signal: AbortSignal.timeout(90_000)
    });
    if (response.status >= 500) throw new OfflineError();
    if (!response.ok) throw new Error('This workbook couldn’t be read.');
    return new Uint8Array(await response.arrayBuffer());
  });

/** A stalled connection never fails by itself: 8 seconds, plus 20 KB a second. */
const patience = (bytes: number) => 
  AbortSignal.timeout(8000 + Math.ceil(bytes / 20));

const RETRY_AFTER = [300, 1000, 2500];

/** Runs a request again when the connection broke; safe for GET and PUT. */
async function again<T>(run: (tries: number) => Promise<T>): Promise<T> {
  for (let tries = 0; ; tries++) {
    try {
      return await run(tries);
    } catch (error) {
      const pause = RETRY_AFTER[tries];
      if (!isOffline(error) || !navigator.onLine || pause === undefined)
        throw error;
      await new Promise((resolve) => setTimeout(resolve, pause));
    }
  }
}

/** Sends 1 file. The server checks what arrived when the upload is finished. */
export const send = (
  upload: { url: string; headers: Record<string, string> },
  bytes: Uint8Array
): Promise<void> =>
  again(async (tries) => {
    try {
      await uploadToStorage(
        upload,
        new Blob([bytes as BlobPart], { type: 'application/octet-stream' }),
        patience(bytes.length)
      );
    } catch (error) {
      const status = error instanceof Error ? /status (\d+)$/.exec(error.message)?.[1] : null;
      // An upload never replaces a file. After a lost connection this means
      // that an earlier try did arrive and only its answer got lost.
      if (status === '412' && tries > 0) return;
      if (status?.startsWith('5')) throw new OfflineError();
      throw error;
    }
  });

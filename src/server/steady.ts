import { getStorageErrorCode } from '~/lib/storage';
import type { Context } from './context';

const PAUSES = [150, 500, 1200];

/** Runs something again when the connection failed, and not when it said no. */
export async function steady<T>(
  run: () => Promise<T>,
  pauses: number[] = PAUSES
): Promise<T> {
  for (let tries = 0; ; tries++) {
    try {
      return await run();
    } catch (error) {
      const pause = pauses[tries];
      if (getStorageErrorCode(error) || pause === undefined) throw error;
      await new Promise((resolve) => setTimeout(resolve, pause));
    }
  }
}

/** Storage that gets over a dropped connection. */
export const steadyStorage = (
  storage: Context['storage'],
  pauses?: number[]
): Context['storage'] => ({
  createUpload: (input) =>
    steady(
      // An attempt whose answer was lost may have reserved the key.
      () => storage.createUpload({ ...input, overwrite: true }),
      pauses
    ),
  completeUpload: (id) => steady(() => storage.completeUpload(id), pauses),
  get: (key, options) => steady(() => storage.get(key, options), pauses),
  delete: (keys) => steady(() => storage.delete(keys), pauses),
  list: (options) => steady(() => storage.list(options), pauses),
  usage: () => steady(() => storage.usage(), pauses)
});

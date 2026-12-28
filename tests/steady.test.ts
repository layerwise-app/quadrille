import { afterEach, expect, it, vi } from 'vitest';
import { send } from '~/files/transfer';
import { steady } from '~/server/steady';

it('tries again after a dropped connection, and not after a refusal', async () => {
  let tries = 0;
  const flaky = async () => {
    if (++tries < 3) throw new Error('Network connection failed');
    return 'done';
  };
  expect(await steady(flaky, [0, 0, 0])).toBe('done');
  tries = -10;
  await expect(steady(flaky, [0, 0])).rejects.toThrow('Network');
  let asked = 0;
  await expect(
    steady(async () => {
      asked++;
      throw new Error('StorageQuotaExceededError: full');
    }, [0, 0])
  ).rejects.toThrow('full');
  expect(asked).toBe(1);
});

afterEach(() => vi.unstubAllGlobals());

it('takes a file as sent when only the answer got lost', async () => {
  const upload = { url: 'https://storage.example/file', headers: {} };
  const answers = (...list: (number | 'lost')[]) => {
    const fetched = vi.fn(async () => {
      const next = list.shift();
      if (next === 'lost' || next === undefined) throw new TypeError('Failed to fetch');
      return new Response(null, { status: next });
    });
    vi.stubGlobal('navigator', { onLine: true });
    vi.stubGlobal('fetch', fetched);
    return fetched;
  };
  let fetched = answers('lost', 412);
  await send(upload, new Uint8Array(3));
  expect(fetched).toHaveBeenCalledTimes(2);
  fetched = answers(503, 200);
  await send(upload, new Uint8Array(3));
  expect(fetched).toHaveBeenCalledTimes(2);
  // The first try can't meet its own file, so this is a real refusal.
  fetched = answers(412);
  await expect(send(upload, new Uint8Array(3))).rejects.toThrow('412');
  expect(fetched).toHaveBeenCalledTimes(1);
});

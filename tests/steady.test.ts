import { expect, it } from 'vitest';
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

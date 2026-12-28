import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { config } from '~/quadrille.config';

const css = readFileSync(new URL('../src/styles/design-system.css', import.meta.url), 'utf8');
const NAMES = { paper: 'paper', desk: 'desk', ink: 'ink', inkSoft: 'ink-soft', line: 'line', lineStrong: 'line-strong', margin: 'margin', pen: 'pen', penWash: 'pen-wash' } as const;

const valueIn = (block: string, name: string) => new RegExp(`--${name}:\\s*(#[0-9a-f]{6})`).exec(block)?.[1] ?? '';
const light = css.slice(css.indexOf(':root'), css.indexOf('.dark {'));
const dark = css.slice(css.indexOf('.dark {'));

const luminance = (hex: string) => {
  const [r, g, b] = [1, 3, 5].map((i) => {
    const c = Number.parseInt(hex.slice(i, i + 2), 16) / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  }) as [number, number, number];
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
};
const contrast = (a: string, b: string) => {
  const [x, y] = [luminance(a), luminance(b)].sort((m, n) => n - m) as [number, number];
  return (x + 0.05) / (y + 0.05);
};

it.each([['light', light], ['dark', dark]] as const)('the pages and the grid use the same %s colors', (theme, block) => {
  for (const [key, name] of Object.entries(NAMES))
    expect(`${name} ${valueIn(block, name)}`).toBe(`${name} ${config.colors[theme][key as keyof typeof NAMES]}`);
});

it.each([['light', light], ['dark', dark]] as const)('%s text is easy to read on every background', (_, block) => {
  const color = (name: string) => valueIn(block, name);
  for (const back of ['paper', 'desk', 'pen-wash', 'popover'])
    for (const front of ['ink', 'ink-soft', 'pen', 'stamp', 'stamp-old'])
      expect(contrast(color(front), color(back)), `${front} on ${back}`).toBeGreaterThanOrEqual(4.5);
  expect(contrast(color('primary-foreground') || '#fbfcff', color('primary'))).toBeGreaterThanOrEqual(4.5);
});

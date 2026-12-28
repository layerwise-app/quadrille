import { ICanvasColorService } from '@univerjs/preset-sheets-core';
import { config } from '~/quadrille.config';
import type { Univer } from './mount';
import { editorTheme } from './theme';

type Rgb = [number, number, number];

const parse = (hex: string): Rgb => [
  parseInt(hex.slice(1, 3), 16),
  parseInt(hex.slice(3, 5), 16),
  parseInt(hex.slice(5, 7), 16)
];

const PAPER = parse(config.colors.dark.paper);
const INK = parse(config.colors.dark.ink);
const OWN = new Set(
  [
    ...Object.values(config.colors.dark),
    config.colors.light.margin,
    '#7f8de0'
  ].map((c) => parse(c).join())
);

/**
 * The dark theme's reading of a color in a file: white becomes ink-dark paper,
 * black becomes pale ink, and other colors keep their hue at a lightness that
 * reads as well as it did on white.
 */
export function darkInk(color: Rgb): Rgb {
  if (OWN.has(color.join())) return color;
  const [r, g, b] = color.map((c) => c / 255) as Rgb;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const light = (max + min) / 2;
  const chroma = max - min;
  // Paper at 1 and ink at 0, on a straight line between the 2.
  const base = PAPER.map((p, i) => INK[i]! + (p - INK[i]!) * light) as Rgb;
  if (chroma < 0.02) return base.map(Math.round) as Rgb;
  const mean = (r + g + b) / 3;
  const strength = 150 * Math.min(1, 0.55 + chroma * 0.45);
  return [r, g, b].map((c, i) =>
    Math.round(
      Math.min(255, Math.max(0, base[i]! + (c - mean) * strength))
    )
  ) as Rgb;
}

/** Makes Univer's dark mode draw with this app's paper and ink. */
export function applyDarkInk(univer: Univer['univer']): void {
  const service = univer.__getInjector().get(ICanvasColorService) as unknown as {
    _invertAlgo: (color: Rgb) => Rgb;
    _darkModeCache: Map<string, string>;
    _cacheThemeColors: (theme: unknown) => void;
  };
  service._invertAlgo = darkInk;
  // The canvas names theme colors and then turns them dark itself, so it has
  // to start from the light ones.
  const cache = service._cacheThemeColors.bind(service);
  service._cacheThemeColors = () => cache(editorTheme(false));
  cache(editorTheme(false));
  service._darkModeCache.clear();
}

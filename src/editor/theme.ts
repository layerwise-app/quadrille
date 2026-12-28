import { defaultTheme } from '@univerjs/presets';
import { config } from '~/quadrille.config';

type Theme = typeof defaultTheme;

const PEN = {
  50: '#f2f4fc',
  100: '#e4e8f8',
  200: '#cdd4f1',
  300: '#a9b1de',
  400: '#6a78cf',
  500: '#4557bd',
  600: '#3444a4',
  700: '#2b388a',
  800: '#232c5e',
  900: '#1a2142'
};

/** Univer's chrome in paper and ink. Dark surfaces come from 700 to 900. */
export function editorTheme(dark: boolean): Theme {
  const c = config.colors[dark ? 'dark' : 'light'];
  return {
    ...defaultTheme,
    primary: dark
      ? { ...PEN, 500: c.pen, 600: c.pen, 700: c.pen, 400: '#7f8de0' }
      : PEN,
    gray: dark
      ? {
          0: c.ink,
          50: '#cfd6f3',
          100: '#c3cbec',
          200: c.inkSoft,
          300: c.inkSoft,
          400: '#8a93bb',
          500: '#626c9f',
          600: '#39426d',
          700: c.penWash,
          800: '#171c33',
          // Paper, but 1 step off: Univer writes with this color in the formula
          // bar and turns it pale, which it wouldn't do with paper itself.
          900: '#14182b',
          1000: c.desk
        }
      : {
          0: c.paper,
          50: '#f6f8fd',
          100: c.desk,
          200: c.line,
          300: c.lineStrong,
          400: '#6d759a',
          500: c.inkSoft,
          600: '#3b4267',
          700: '#2b3259',
          800: '#222a4d',
          900: c.ink,
          1000: '#0e1330'
        }
  } as Theme;
}

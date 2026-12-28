import { config } from '~/quadrille.config';

/** The canvas doesn't draw again when a font arrives late. */
export const loadSheetFonts = () =>
  Promise.race([
    Promise.all(
      [
        `12px '${config.fonts.interface}'`,
        ...['', 'bold ', 'italic '].map((s) => `${s}12px ${config.fonts.cells}`)
      ].map((font) => document.fonts?.load(font))
    ).catch(() => {}),
    new Promise((resolve) => setTimeout(resolve, 3000))
  ]);

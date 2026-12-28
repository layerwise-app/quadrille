import { useTheme } from 'next-themes';
import { useEffect, useRef } from 'react';
import { config } from '~/quadrille.config';

export type GridShape = {
  /** Width of the column with row numbers */
  left: number;
  /** Height of the row with column letters */
  top: number;
  widths: number[];
  defaultWidth: number;
  rowHeight: number;
};

/** Univer's sizes, so that the drawn grid and the real one line up. */
export const SHEET_SHAPE: GridShape = {
  left: 46,
  top: 20,
  widths: [],
  defaultWidth: 80,
  rowHeight: 20
};

export const MOVE_MS = 420;

export const reducedMotion = () =>
  window.matchMedia('(prefers-reduced-motion: reduce)').matches;

function lines(shape: GridShape, length: number, axis: 'x' | 'y'): number[] {
  const out: number[] = [];
  let at = axis === 'x' ? shape.left : shape.top;
  for (let i = 0; i < 400 && at < length + 400; i++) {
    at +=
      axis === 'x' ? (shape.widths[i] ?? shape.defaultWidth) : shape.rowHeight;
    out.push(at);
  }
  return out;
}

const letters = (n: number): string =>
  n < 26
    ? String.fromCharCode(65 + n)
    : letters(Math.floor(n / 26) - 1) + letters(n % 26);

/**
 * Quadrille paper on a canvas. When its shape changes, each line slides to its
 * new place, so a page's own grid turns into the columns of a file.
 */
export function PaperGrid({
  shape,
  from,
  headers = true,
  className
}: {
  shape: GridShape;
  /** Where the lines come from the first time */
  from?: GridShape;
  headers?: boolean;
  className?: string;
}) {
  const ref = useRef<HTMLCanvasElement>(null);
  const shown = useRef<{ x: number[]; y: number[]; left: number; top: number } | null>(null);
  const { resolvedTheme } = useTheme();
  const key = JSON.stringify(shape);

  useEffect(() => {
    const canvas = ref.current;
    if (!canvas) return;
    const target = JSON.parse(key) as GridShape;
    const colors = config.colors[resolvedTheme === 'dark' ? 'dark' : 'light'];
    let frame = 0;

    const draw = (state: NonNullable<typeof shown.current>, ink: number) => {
      const { clientWidth: w, clientHeight: h } = canvas;
      const ratio = window.devicePixelRatio || 1;
      if (
        canvas.width !== Math.round(w * ratio) ||
        canvas.height !== Math.round(h * ratio)
      ) {
        canvas.width = Math.round(w * ratio);
        canvas.height = Math.round(h * ratio);
      }
      const ctx = canvas.getContext('2d')!;
      ctx.setTransform(ratio, 0, 0, ratio, 0, 0);
      ctx.fillStyle = colors.paper;
      ctx.fillRect(0, 0, w, h);
      if (headers) {
        ctx.globalAlpha = ink;
        ctx.fillStyle = colors.desk;
        ctx.fillRect(0, 0, w, state.top);
        ctx.fillRect(0, 0, state.left, h);
        ctx.globalAlpha = 1;
      }
      const px = 1 / ratio;
      ctx.fillStyle = colors.line;
      for (const x of state.x)
        if (x < w) ctx.fillRect(Math.round(x * ratio) / ratio, 0, px, h);
      state.y.forEach((y, i) => {
        if (y >= h) return;
        ctx.fillStyle =
          (i + 1) % config.strongLineEvery === 0
            ? colors.lineStrong
            : colors.line;
        ctx.fillRect(0, Math.round(y * ratio) / ratio, w, px);
      });
      if (headers && ink > 0) {
        ctx.globalAlpha = ink;
        ctx.fillStyle = colors.inkSoft;
        ctx.font = `12px '${config.fonts.interface}', Arial`;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        let start = state.left;
        state.x.forEach((x, i) => {
          if (start < w && x - start > 14)
            ctx.fillText(letters(i), (start + x) / 2, state.top / 2 + 1);
          start = x;
        });
        start = state.top;
        state.y.forEach((y, i) => {
          if (start < h)
            ctx.fillText(String(i + 1), state.left / 2, (start + y) / 2 + 1);
          start = y;
        });
        ctx.globalAlpha = 1;
      }
      ctx.fillStyle = colors.margin;
      ctx.fillRect(state.left - 1.5, 0, 1.5, h);
    };

    const goal = () => ({
      x: lines(target, canvas.clientWidth, 'x'),
      y: lines(target, canvas.clientHeight, 'y'),
      left: target.left,
      top: target.top
    });

    const start =
      shown.current ??
      (from && {
        x: lines(from, canvas.clientWidth, 'x'),
        y: lines(from, canvas.clientHeight, 'y'),
        left: from.left,
        top: from.top
      });
    if (!start || reducedMotion()) {
      shown.current = goal();
      draw(shown.current, 1);
    } else {
      const end = goal();
      const began = performance.now();
      const step = (now: number) => {
        const t = Math.min(1, Math.max(0, (now - began) / MOVE_MS));
        const e = 1 - (1 - t) ** 4;
        const mix = (a: number[], b: number[]) =>
          b.map((to, i) => {
            const at = a[i] ?? a.at(-1)! + (i - a.length + 1) * 40;
            return at + (to - at) * e;
          });
        const state = {
          x: mix(start.x, end.x),
          y: mix(start.y, end.y),
          left: start.left + (end.left - start.left) * e,
          top: start.top + (end.top - start.top) * e
        };
        shown.current = state;
        draw(state, t);
        if (t < 1) frame = requestAnimationFrame(step);
      };
      draw(start, 0);
      frame = requestAnimationFrame(step);
    }
    let first = true;
    const watch = new ResizeObserver(() => {
      if (first) first = false;
      else {
        cancelAnimationFrame(frame);
        shown.current = goal();
        draw(shown.current, 1);
      }
    });
    watch.observe(canvas);
    return () => {
      cancelAnimationFrame(frame);
      watch.disconnect();
    };
  }, [key, from, headers, resolvedTheme]);

  return <canvas ref={ref} aria-hidden className={className} />;
}

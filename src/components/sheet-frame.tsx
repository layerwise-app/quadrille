import type { ReactNode } from 'react';
import { config } from '~/quadrille.config';
import { cn } from '~/lib/utils';
import { FOOT_ICONS, FORMULA_ICONS, TOOLS } from './frame-bars';
import { SHEET_SHAPE } from './paper-grid';

/** The part of a sheet that's in view, as far as the frame shows it */
export type FrameSheet = {
  row: number;
  column: number;
  heights: number[];
  widths: number[];
  gridLines: boolean;
};

const html = (__html: string) => ({ __html });

/**
 * The editor's bars and paper as plain HTML. The server sends it, so the page
 * is a spreadsheet before any script runs, and the editor loads into it.
 */
export function SheetFrame({
  tools = true,
  sheet,
  isNew = false,
  isOff = false,
  children
}: {
  /** The toolbar, which people who only look don't get */
  tools?: boolean;
  sheet?: FrameSheet | null;
  /** An empty workbook, whose first cell is selected and has 1 sheet */
  isNew?: boolean;
  /** There is no workbook, so the bars stay faint */
  isOff?: boolean;
  /** On the paper, from its top left corner */
  children?: ReactNode;
}) {
  return (
    <div data-frame className='absolute inset-0 flex flex-col bg-paper select-none'>
      <div className={isOff ? 'opacity-35' : undefined}>
        <FrameBars tools={tools} isNew={isNew} />
      </div>
      <div data-paper className='relative min-h-0 flex-1 overflow-hidden'>
        <FramePaper sheet={sheet} isNew={isNew} />
        {children}
      </div>
      <div className={isOff ? 'opacity-35' : undefined}>
        <FrameFoot isNew={isNew} />
      </div>
    </div>
  );
}

export function FrameBars({
  tools = true,
  isNew = false
}: {
  tools?: boolean;
  isNew?: boolean;
}) {
  return (
    <div aria-hidden className='shrink-0 bg-(--bar) text-ink'>
      {tools ? (
        <div className='h-10 border-b border-(--bar-line) pt-[5.5px] pr-[158px] pl-[18px] max-md:hidden'>
          {/* What doesn't fit wraps out of sight. */}
          <div
            className='frame-tools flex h-7 flex-wrap overflow-hidden'
            dangerouslySetInnerHTML={html(TOOLS)}
          />
        </div>
      ) : null}
      <div className='frame-tools relative h-7 border-b border-(--bar-line)'>
        <span
          data-name-box
          suppressHydrationWarning
          className={cn(
            'absolute top-1.5 left-1.5 text-[13px] leading-[15px]',
            isNew && 'frame-start'
          )}
        >
          {isNew ? 'A1' : null}
        </span>
        <span className='absolute top-1.5 left-0 h-[15px] w-24 border-r border-(--bar-line)' />
        <span className='absolute top-1.5 left-24 h-[15px] w-20 border-r border-(--bar-line)' />
        <span
          className='absolute top-[5.5px] left-0'
          dangerouslySetInnerHTML={html(FORMULA_ICONS)}
        />
        <span className='absolute top-[11px] right-1.5 border-x-4 border-t-[5px] border-x-transparent border-t-current' />
      </div>
    </div>
  );
}

/** Enough for a large screen; the paper goes on without them. */
const COLUMNS = 48;
const ROWS = 108;

const letters = (n: number): string =>
  n < 26
    ? String.fromCharCode(65 + n)
    : letters(Math.floor(n / 26) - 1) + letters(n % 26);

function FramePaper({
  sheet,
  isNew
}: {
  sheet?: FrameSheet | null;
  isNew: boolean;
}) {
  const { left, top, defaultWidth, rowHeight } = SHEET_SHAPE;
  const lay = (sizes: number[] | undefined, count: number, start: number, size: number) => {
    let at = start;
    return Array.from({ length: count }, (_, i) => {
      const from = at;
      at += sizes?.[i] ?? size;
      return { from, to: at };
    }).filter((line) => line.to > line.from);
  };
  const columns = lay(sheet?.widths, COLUMNS, left, defaultWidth);
  const rows = lay(sheet?.heights, ROWS, top, rowHeight);
  const firstColumn = sheet?.column ?? 0;
  const firstRow = sheet?.row ?? 0;
  const isStrong = (i: number) => (firstRow + i + 1) % config.strongLineEvery === 0;
  const lines = sheet?.gridLines ?? true;
  return (
    <svg
      aria-hidden
      className='absolute inset-0 h-full w-full bg-(--sheet)'
      shapeRendering='crispEdges'
    >
      {lines ? (
        <>
          {columns.map(({ to }) => (
            <rect key={to} x={to} width='1' height='100%' fill='var(--line)' />
          ))}
          {rows.map(({ to }, i) => (
            <rect
              key={to}
              y={to}
              width='100%'
              height='1'
              fill={isStrong(i) ? 'var(--line-strong)' : 'var(--line)'}
            />
          ))}
        </>
      ) : null}
      <rect width='100%' height={top} fill='var(--head)' />
      <rect width={left} height='100%' fill='var(--head)' />
      {isNew ? (
        <g className='frame-start' fill='var(--head-on)'>
          <rect x={left} width={defaultWidth} height={top} />
          <rect y={top + 1} width={left} height={rowHeight - 1} />
        </g>
      ) : null}
      {columns.map(({ to }) => (
        <rect key={to} x={to} width='1' height={top} fill='var(--line)' />
      ))}
      {rows.map(({ to }) => (
        <rect key={to} y={to} width={left} height='1' fill='var(--line)' />
      ))}
      <rect y={top} width='100%' height='1' fill='var(--line)' />
      <rect x={left - 3} width='3' height={top} fill='var(--corner)' />
      <rect y={top - 3} width={left} height='3' fill='var(--corner)' />
      <rect
        x={left - 1.5}
        y={top}
        width='1.5'
        height='100%'
        fill='var(--margin)'
        shapeRendering='auto'
      />
      <g
        fill='var(--ink)'
        fontSize='13'
        textAnchor='middle'
        shapeRendering='auto'
        className='font-sans'
      >
        {columns.map(({ from, to }, i) =>
          to - from > 14 ? (
            <text key={to} x={(from + to) / 2 + 0.5} y={top / 2 + 5.5}>
              {letters(firstColumn + i)}
            </text>
          ) : null
        )}
        {rows.map(({ from, to }, i) => (
          <text key={to} x={left / 2 + 0.5} y={(from + to) / 2 + 5.5}>
            {firstRow + i + 1}
          </text>
        ))}
      </g>
    </svg>
  );
}

export function FrameFoot({ isNew = false }: { isNew?: boolean }) {
  const icon = (svg: string, className: string) => (
    <span className={cn('absolute', className)} dangerouslySetInnerHTML={html(svg)} />
  );
  return (
    <div
      aria-hidden
      className='relative h-[37px] shrink-0 border-t border-(--bar-line) bg-paper'
    >
      {icon(FOOT_ICONS.add, 'top-2.5 left-[27px]')}
      {icon(FOOT_ICONS.list, 'top-[8.5px] left-[65px]')}
      {isNew ? (
        <span className='frame-start absolute top-1 left-[98px] flex h-7 w-[55px] items-center justify-center text-xs font-medium shadow-[inset_0_3px_var(--ink),inset_0_0_0_1px_var(--ink-soft)] [-webkit-text-stroke:0.45px_currentColor]'>
          Sheet1
        </span>
      ) : null}
      <div className='absolute inset-y-0 right-0 text-soft max-md:hidden md:right-(--foot-end)'>
        <span className='absolute top-1.5 right-[278px] size-6 rounded-[3px] bg-line' />
        {icon(FOOT_ICONS.lines, 'top-2.5 right-[282px] text-ink')}
        {icon(FOOT_ICONS.less, 'top-2.5 right-[250px]')}
        <span className='absolute top-[15px] right-[130px] h-1.5 w-[104px] rounded-full bg-line' />
        <span className='absolute top-[15px] right-[182px] h-1.5 w-[52px] rounded-l-full bg-pen' />
        <span className='absolute top-[11px] right-[175px] size-3.5 rounded-full border border-line bg-paper' />
        {icon(FOOT_ICONS.more, 'top-2.5 right-[98px]')}
        <span className='absolute top-1.5 right-5 flex h-6 w-[68px] items-center rounded-[3px] border border-line pl-[9px] text-xs text-ink'>
          100%
        </span>
        {icon(FOOT_ICONS.open, 'top-2.5 right-[21px]')}
      </div>
    </div>
  );
}

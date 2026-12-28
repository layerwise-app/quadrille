import { useId, type ReactNode } from 'react';
import type { Chart, ChartSeries } from '~/xlsx/types';

const W = 480;
const H = 260;
const COLORS = [
  'var(--chart-1)',
  'var(--chart-2)',
  'var(--chart-3)',
  'var(--chart-4)',
  'var(--chart-5)'
];

/**
 * The color a series has in the file, pulled toward the ink so that it shows
 * on light and dark paper.
 */
const colorOf = (series: ChartSeries, index: number) =>
  series.color && /^#[0-9a-f]{6}$/i.test(series.color)
    ? `color-mix(in oklab, ${series.color} 78%, var(--ink))`
    : COLORS[index % COLORS.length]!;

function ticks(min: number, max: number): number[] {
  const span = max - min || 1;
  const rough = span / 4;
  const power = 10 ** Math.floor(Math.log10(rough));
  const step =
    [1, 2, 2.5, 5, 10].map((n) => n * power).find((n) => n >= rough) ?? rough;
  const list = [];
  for (let t = Math.floor(min / step) * step; t < max + step * 0.999; t += step)
    list.push(Number(t.toPrecision(12)));
  return list;
}

const shorten = (text: string, length: number) =>
  text.length > length ? `${text.slice(0, length - 1).trimEnd()}…` : text;

const compact = new Intl.NumberFormat('en-US', {
  notation: 'compact',
  maximumFractionDigits: 1
});

function range(series: ChartSeries[], stacked: boolean, zero: boolean) {
  let min = zero ? 0 : Infinity;
  let max = zero ? 0 : -Infinity;
  const count = Math.max(0, ...series.map((s) => s.values.length));
  for (let i = 0; i < count; i++) {
    let up = 0;
    let down = 0;
    for (const s of series) {
      const v = s.values[i] ?? 0;
      if (stacked) {
        if (v > 0) up += v;
        else down += v;
      } else {
        up = Math.max(up, v);
        down = Math.min(down, v);
        if (!zero && s.values[i] != null) min = Math.min(min, v);
      }
    }
    max = Math.max(max, up);
    min = Math.min(min, zero || stacked ? down : min);
  }
  if (!Number.isFinite(min) || !Number.isFinite(max)) return { min: 0, max: 1 };
  return { min, max: max === min ? min + 1 : max };
}

function Pie({ series, hole }: { series: ChartSeries; hole: boolean }) {
  const values = series.values.map((v) => Math.max(0, v ?? 0));
  const total = values.reduce((a, b) => a + b, 0) || 1;
  let angle = -Math.PI / 2;
  const cx = 130;
  const cy = H / 2;
  const r = 96;
  return (
    <>
      {values.map((v, i) => {
        const start = angle;
        angle += (v / total) * Math.PI * 2;
        const point = (a: number) =>
          `${cx + r * Math.cos(a)} ${cy + r * Math.sin(a)}`;
        const fill = COLORS[i % COLORS.length];
        const shade = i >= COLORS.length ? 0.55 : 1;
        return v / total > 0.999 ? (
          <circle key={i} cx={cx} cy={cy} r={r} fill={fill} />
        ) : (
          <path
            key={i}
            d={`M${cx} ${cy}L${point(start)}A${r} ${r} 0 ${angle - start > Math.PI ? 1 : 0} 1 ${point(angle)}Z`}
            fill={fill}
            fillOpacity={shade}
            stroke='var(--paper)'
            strokeWidth={1.5}
          />
        );
      })}
      {hole ? <circle cx={cx} cy={cy} r={r * 0.55} fill='var(--paper)' /> : null}
      {series.labels.slice(0, 10).map((label, i) => (
        <g key={i} transform={`translate(262 ${34 + i * 21})`}>
          <rect
            width={9}
            height={9}
            y={-8}
            fill={COLORS[i % COLORS.length]}
            fillOpacity={i >= COLORS.length ? 0.55 : 1}
          />
          <text x={16} fill='var(--ink)'>
            {shorten(label, 26)}
          </text>
        </g>
      ))}
    </>
  );
}

function Plot({
  chart,
  series
}: {
  chart: Chart;
  series: ChartSeries[];
}): ReactNode {
  const clip = useId();
  const sideways = series.every((s) => s.kind === 'barHorizontal');
  const scatter = series.every((s) => s.kind === 'scatter');
  const bars = series.filter(
    (s) => s.kind === 'bar' || s.kind === 'barHorizontal'
  );
  const zero = bars.length > 0 || series.some((s) => s.kind === 'area');
  const scale = range(series, chart.stacked, zero);
  const marks = ticks(scale.min, scale.max);
  const low = marks[0]!;
  const high = marks.at(-1)!;
  const labels = series[0]?.labels ?? [];
  const count = Math.max(1, ...series.map((s) => s.values.length));
  const legend = series.length > 1;
  const box = {
    x: sideways ? 104 : 44,
    y: legend ? 30 : 12,
    w: W - (sideways ? 104 : 44) - 10,
    h: H - (legend ? 30 : 12) - 26
  };
  const along = sideways ? box.w : box.h;
  const at = (v: number) => ((v - low) / (high - low || 1)) * along;
  const slot = (sideways ? box.h : box.w) / count;
  const stackUp = Array.from({ length: count }, () => 0);
  const stackDown = Array.from({ length: count }, () => 0);
  const xs = scatter
    ? series.flatMap((s) => (s.xValues ?? []).filter((x) => x !== null))
    : [];
  const xTicks = ticks(Math.min(0, ...xs), Math.max(1e-9, ...xs));
  const xLow = xTicks[0]!;
  const xHigh = xTicks.at(-1)!;
  // Labels are skipped rather than cut off.
  const longest = Math.min(14, Math.max(1, ...labels.map((l) => l.length)));
  const every = sideways
    ? Math.ceil(count / 12)
    : Math.max(1, Math.ceil((longest * 6 + 8) / slot));
  return (
    <>
      <clipPath id={clip}>
        <rect x={box.x} y={box.y - 4} width={box.w} height={box.h + 8} />
      </clipPath>
      {marks.map((t) =>
        sideways ? (
          <g key={t}>
            <line
              x1={box.x + at(t)}
              x2={box.x + at(t)}
              y1={box.y}
              y2={box.y + box.h}
              stroke={t === 0 ? 'var(--ink-soft)' : 'var(--line)'}
            />
            <text
              x={box.x + at(t)}
              y={box.y + box.h + 16}
              textAnchor='middle'
            >
              {compact.format(t)}
            </text>
          </g>
        ) : (
          <g key={t}>
            <line
              x1={box.x}
              x2={box.x + box.w}
              y1={box.y + box.h - at(t)}
              y2={box.y + box.h - at(t)}
              stroke={t === 0 ? 'var(--ink-soft)' : 'var(--line)'}
            />
            <text
              x={box.x - 7}
              y={box.y + box.h - at(t) + 4}
              textAnchor='end'
            >
              {compact.format(t)}
            </text>
          </g>
        )
      )}
      {scatter
        ? xTicks.map((t) => (
            <text
              key={t}
              x={box.x + ((t - xLow) / (xHigh - xLow)) * box.w}
              y={box.y + box.h + 18}
              textAnchor='middle'
            >
              {compact.format(t)}
            </text>
          ))
        : labels.map((label, i) =>
            i % every ? null : (
              <text
                key={i}
                {...(sideways
                  ? {
                      x: box.x - 7,
                      y: box.y + slot * (i + 0.5) + 4,
                      textAnchor: 'end' as const
                    }
                  : {
                      x: box.x + slot * (i + 0.5),
                      y: box.y + box.h + 18,
                      textAnchor: 'middle' as const
                    })}
              >
                {shorten(label, sideways ? 16 : 14)}
              </text>
            )
          )}
      <g clipPath={`url(#${clip})`}>
        {series.map((s, index) => {
          const color = colorOf(s, index);
          if (s.kind === 'scatter')
            return s.values.map((v, i) => {
              const x = s.xValues?.[i];
              return v === null || x == null ? null : (
                <circle
                  key={`${index}-${i}`}
                  cx={box.x + ((x - xLow) / (xHigh - xLow)) * box.w}
                  cy={box.y + box.h - at(v)}
                  r={3}
                  fill={color}
                />
              );
            });
          const barIndex = bars.indexOf(s);
          if (barIndex >= 0)
            return s.values.map((v, i) => {
              const value = v ?? 0;
              const stack = value < 0 ? stackDown : stackUp;
              const from = chart.stacked ? stack[i]! : 0;
              if (chart.stacked) stack[i] = from + value;
              const a = at(from);
              const b = at(from + value);
              const thick = chart.stacked
                ? slot * 0.64
                : (slot * 0.72) / bars.length;
              const offset =
                slot * i +
                (chart.stacked ? slot * 0.18 : slot * 0.14 + thick * barIndex);
              return (
                <rect
                  key={`${index}-${i}`}
                  fill={color}
                  {...(sideways
                    ? {
                        x: box.x + Math.min(a, b),
                        width: Math.abs(b - a),
                        y: box.y + offset,
                        height: Math.max(1, thick - 1)
                      }
                    : {
                        y: box.y + box.h - Math.max(a, b),
                        height: Math.abs(b - a),
                        x: box.x + offset,
                        width: Math.max(1, thick - 1)
                      })}
                />
              );
            });
          const points = s.values.flatMap((v, i) =>
            v === null
              ? []
              : [
                  `${(box.x + slot * (i + 0.5)).toFixed(1)} ${(box.y + box.h - at(v)).toFixed(1)}`
                ]
          );
          return (
            <g key={index}>
              {s.kind === 'area' && points.length ? (
                <path
                  d={`M${points[0]!.split(' ')[0]} ${box.y + box.h - at(0)}L${points.join('L')}L${points.at(-1)!.split(' ')[0]} ${box.y + box.h - at(0)}Z`}
                  fill={color}
                  fillOpacity={0.18}
                />
              ) : null}
              <path
                d={points.length ? `M${points.join('L')}` : ''}
                fill='none'
                stroke={color}
                strokeWidth={2}
                strokeLinejoin='round'
              />
            </g>
          );
        })}
      </g>
      {legend
        ? series.slice(0, 5).map((s, i) => (
            <g key={i} transform={`translate(${box.x + i * 86} 14)`}>
              <rect width={9} height={9} y={-8} fill={colorOf(s, i)} />
              <text x={14}>{shorten(s.name, 12)}</text>
            </g>
          ))
        : null}
    </>
  );
}

/** A plain drawing of a chart's own data, with a line that says so. */
export function ChartDrawing({
  chart,
  series
}: {
  chart: Chart;
  series: ChartSeries[];
}) {
  const round = chart.kind === 'pie' || chart.kind === 'doughnut';
  const title = chart.title || 'Chart';
  return (
    <figure className='flex h-full w-full flex-col overflow-hidden rounded-[2px] border border-[var(--line-strong)] bg-[var(--paper)] font-sans text-[var(--ink)] select-none'>
      <p className='truncate px-3 pt-2 text-[13px] leading-5 font-semibold'>
        {title}
      </p>
      <svg
        viewBox={`0 0 ${W} ${H}`}
        className='min-h-0 w-full flex-1 px-1 text-[11px] tabular-nums'
        fill='var(--ink-soft)'
        role='img'
        aria-label={`${title}. Picture of a chart that stays in the file.`}
      >
        {series.length === 0 ? (
          <text x={W / 2} y={H / 2} textAnchor='middle'>
            This kind of chart can’t be drawn here.
          </text>
        ) : round ? (
          <Pie series={series[0]!} hole={chart.kind === 'doughnut'} />
        ) : (
          <Plot chart={chart} series={series} />
        )}
      </svg>
      <figcaption className='truncate border-t border-[var(--line)] px-3 py-1 text-[11px] leading-4 text-[var(--ink-soft)]'>
        Picture of a chart. The real one stays in the file.
      </figcaption>
    </figure>
  );
}

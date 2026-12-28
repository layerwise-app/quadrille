import { refRange, tokenize } from './refs';
import type { Range } from './refs';
import type { ChartKind, ChartSeries } from './types';
import type { XmlNode } from './xml';

export type ChartData = {
  title: string;
  kind: ChartKind;
  stacked: boolean;
  series: ChartSeries[];
};

/** Reads the cells behind a chart reference, or null when it can't. */
export type RangeReader = (
  sheet: string,
  range: Range
) => (string | number | null)[] | null;

const KINDS: Record<string, ChartKind> = {
  barChart: 'bar',
  bar3DChart: 'bar',
  lineChart: 'line',
  line3DChart: 'line',
  stockChart: 'line',
  areaChart: 'area',
  area3DChart: 'area',
  pieChart: 'pie',
  pie3DChart: 'pie',
  ofPieChart: 'pie',
  doughnutChart: 'doughnut',
  scatterChart: 'scatter',
  bubbleChart: 'scatter',
  radarChart: 'line'
};

const SCHEME: Record<string, number> = {
  lt1: 0,
  bg1: 0,
  dk1: 1,
  tx1: 1,
  lt2: 2,
  bg2: 2,
  dk2: 3,
  tx2: 3,
  accent1: 4,
  accent2: 5,
  accent3: 6,
  accent4: 7,
  accent5: 8,
  accent6: 9
};

function cached(node: XmlNode | undefined): (string | null)[] {
  const cache =
    node?.child('strCache') ??
    node?.child('numCache') ??
    node?.child('strLit') ??
    node?.child('numLit') ??
    node?.path('multiLvlStrCache', 'lvl');
  if (!cache) return [];
  const count = Math.min(Number(cache.child('ptCount')?.get('val') ?? 0), 5000);
  const out: (string | null)[] = Array.from({ length: count }, () => null);
  for (const pt of cache.elements('pt')) {
    const index = Number(pt.get('idx'));
    if (index < 5000) out[index] = pt.child('v')?.text ?? null;
  }
  return out;
}

function data(
  node: XmlNode | undefined,
  read: RangeReader
): { values: (string | number | null)[]; ref?: string } {
  if (!node) return { values: [] };
  const source =
    node.child('numRef') ??
    node.child('strRef') ??
    node.child('multiLvlStrRef') ??
    node;
  const ref = source.child('f')?.text;
  if (ref) {
    const tokens = tokenize(ref).filter((t) => t.kind === 'ref');
    const values = tokens.flatMap((t) =>
      t.kind === 'ref' && t.sheet && !t.external
        ? (read(t.sheet, refRange(t)) ?? [])
        : []
    );
    if (values.some((v) => v !== null)) return { values, ref };
  }
  return { values: cached(source), ref };
}

const number = (value: string | number | null) =>
  value === null || value === '' || Number.isNaN(Number(value))
    ? null
    : Number(value);

export function readChart(
  root: XmlNode,
  theme: string[],
  read: RangeReader
): ChartData {
  const chart = root.child('chart');
  const area = chart?.child('plotArea');
  const series: ChartSeries[] = [];
  let kind: ChartKind = 'other';
  let stacked = false;
  for (const group of area?.elements() ?? []) {
    let type = KINDS[group.local];
    if (!type) continue;
    if (type === 'bar' && group.child('barDir')?.get('val') === 'bar')
      type = 'barHorizontal';
    if (kind === 'other') kind = type;
    if (/stacked/i.test(group.child('grouping')?.get('val') ?? ''))
      stacked = true;
    for (const node of group.elements('ser')) {
      const name = node.child('tx');
      const values = data(node.child('val') ?? node.child('yVal'), read);
      const labels = data(node.child('cat') ?? node.child('xVal'), read);
      const fill =
        node.path('spPr', 'solidFill') ?? node.path('spPr', 'ln', 'solidFill');
      const rgb = fill?.child('srgbClr')?.get('val');
      const scheme = SCHEME[fill?.child('schemeClr')?.get('val') ?? ''];
      series.push({
        kind: type,
        name:
          (name?.child('strRef')
            ? String(data(name, read).values[0] ?? '')
            : name?.child('v')?.text) || `Series ${series.length + 1}`,
        values: values.values.map(number),
        labels: labels.values.map((v) => (v === null ? '' : String(v))),
        ...(type === 'scatter' ? { xValues: labels.values.map(number) } : {}),
        ...(rgb
          ? { color: `#${rgb}` }
          : scheme !== undefined
            ? { color: `#${theme[scheme]}` }
            : {}),
        valuesRef: values.ref,
        labelsRef: labels.ref
      });
    }
  }
  const title = chart?.child('title');
  let text = '';
  if (title) {
    for (const t of title.descendants('t')) text += t.text;
    if (!text) text = String(data(title.child('tx'), read).values[0] ?? '');
    if (!text && series.length === 1) text = series[0]!.name;
  }
  return { title: text.trim(), kind, stacked, series };
}

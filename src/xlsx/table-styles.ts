import type { Range } from './refs';
import { applyTint, type StyleTable } from './styles';
import type { BorderSide, CellStyle, Snapshot, Table } from './types';
import type { XmlNode } from './xml';

/** Parts of a table style, from the weakest to the strongest. */
const ELEMENTS = [
  'wholeTable',
  'firstColumnStripe',
  'secondColumnStripe',
  'firstRowStripe',
  'secondRowStripe',
  'lastColumn',
  'firstColumn',
  'headerRow',
  'totalRow',
  'firstHeaderCell',
  'lastHeaderCell',
  'firstTotalCell',
  'lastTotalCell'
] as const;
type ElementName = (typeof ELEMENTS)[number];

type Side = 't' | 'r' | 'b' | 'l' | 'v' | 'h';
type Look = {
  font?: Pick<CellStyle, 'cl' | 'bl' | 'it' | 'ul' | 'st'>;
  fill?: string;
  /** v and h are the lines between cells */
  lines?: Partial<Record<Side, BorderSide>>;
  /** Rows or columns in a stripe */
  size?: number;
};
export type TableStyle = Partial<Record<ElementName, Look>>;
export type TableFlags = {
  firstColumn: boolean;
  lastColumn: boolean;
  rowStripes: boolean;
  columnStripes: boolean;
};

/** What a workbook's tables look like; kept beside the snapshot's cells. */
export type TableLooks = {
  theme: string[];
  /** Styles this file defines itself, by name */
  custom: Record<string, TableStyle>;
  /** Which parts of its style each table in the file shows */
  flags: Record<string, TableFlags>;
};

/** Thin rules and bold headings. New tables get it without its gray stripes. */
export const NEW_TABLE_STYLE = 'TableStyleLight1';
/** A table that has no style, which isn't the same as a new one */
export const NO_TABLE_STYLE = 'none';

/** Colors of a workbook made here: white, black, 2 softer ones, 6 accents, links */
export const PAPER_THEME =
  'FFFFFF 000000 EEF0F8 1B2446 3B4BA3 C8404F 7A83B8 B98A2E 4E8296 6B6F80 2F46B0 6A4C93'.split(
    ' '
  );

/** The name to write for a table, with the editor's own names left out. */
export function writtenStyle(id: string | undefined): string {
  if (id === NO_TABLE_STYLE) return '';
  return id && !/^table-(default|style)/.test(id) ? id : NEW_TABLE_STYLE;
}

export function tableFlags(
  looks: TableLooks,
  id: string,
  styleName: string
): TableFlags {
  return (
    looks.flags[id] ?? {
      firstColumn: false,
      lastColumn: false,
      rowStripes: styleName !== NEW_TABLE_STYLE,
      columnStripes: false
    }
  );
}

/** A workbook without any was made here, or saved before they were kept. */
export function tableLooksOf(snapshot: Snapshot): TableLooks {
  return (
    (snapshot.custom?.tableLooks as TableLooks | undefined) ?? {
      theme: PAPER_THEME,
      custom: {},
      flags: {}
    }
  );
}

// Excel's own styles ----------------------------------------------------------

const P80 = 0.79998168889431442;
const P60 = 0.59999389629810485;
const P40 = 0.39997558519241921;
const M15 = -0.14999847407452621;
const M25 = -0.249977111117893;
const M35 = -0.34998626667073579;
const M50 = -0.499984740745262;
const THIN = 1;
const DOUBLE = 7;
const MEDIUM = 8;
const THICK = 13;

/**
 * One of Excel's 60 built-in styles. Each family repeats 1 pattern for black
 * and for the theme's 6 accent colors, so the patterns are kept and not the
 * list.
 */
export function builtInTableStyle(
  name: string,
  theme: string[]
): TableStyle | undefined {
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(name);
  if (!m) return undefined;
  const n = Number(m[2]);
  if (n < 1 || n > { Light: 21, Medium: 28, Dark: 11 }[m[1] as 'Light'])
    return undefined;
  const color = (index: number, tint = 0) =>
    `#${applyTint(theme[index] ?? PAPER_THEME[index]!, tint)}`;
  const text = (index: number, bold = false, tint = 0): Look['font'] => ({
    cl: { rgb: color(index, tint) },
    ...(bold ? { bl: 1 } : {})
  });
  const lines = (sides: string, s: number, rgb: string): Look['lines'] =>
    Object.fromEntries([...sides].map((side) => [side, { s, cl: { rgb } }]));
  const white = color(0);
  const black = color(1);

  if (m[1] === 'Dark') {
    if (n >= 8) {
      const plain = n === 8;
      const base = plain ? 0 : 4 + (n - 9) * 2;
      return {
        wholeTable: { fill: color(base, plain ? M15 : P80) },
        headerRow: { font: text(0), fill: color(plain ? 1 : base + 1) },
        totalRow: { font: text(1, true), lines: lines('t', DOUBLE, black) },
        firstColumn: { font: text(1, true) },
        lastColumn: { font: text(1, true) },
        ...stripes(color(base, plain ? M35 : P60))
      };
    }
    const plain = n === 1;
    const base = plain ? 1 : n + 2;
    const side = color(base, plain ? 0.249977111117893 : M25);
    return {
      wholeTable: { font: text(0), fill: color(base, plain ? 0.449995422223579 : 0) },
      headerRow: { font: text(0, true), fill: black, lines: lines('b', MEDIUM, white) },
      totalRow: {
        font: text(0, true),
        fill: color(base, plain ? 0.14999847407452621 : M50),
        lines: lines('t', MEDIUM, white)
      },
      firstColumn: { font: text(0, true), fill: side, lines: lines('r', MEDIUM, white) },
      lastColumn: { font: text(0, true), fill: side, lines: lines('l', MEDIUM, white) },
      ...stripes(side)
    };
  }

  const place = (n - 1) % 7;
  const family = (n - 1 - place) / 7;
  const plain = place === 0;
  const base = plain ? 1 : place + 3;
  const main = color(base);
  const pale = plain ? color(0, M15) : color(base, P80);
  const deeper = plain ? color(0, M35) : color(base, P60);
  const soft = plain ? main : color(base, P40);
  const filled: Look = { font: text(0, true), fill: main };
  const strong: Look = { font: text(1, true) };

  if (m[1] === 'Light') {
    if (family === 0) {
      const ink = plain ? 0 : M25;
      const own: Look = { font: text(base, true, ink) };
      return {
        wholeTable: { font: text(base, false, ink), lines: lines('tb', THIN, main) },
        headerRow: { ...own, lines: lines('b', THIN, main) },
        totalRow: { ...own, lines: lines('t', THIN, main) },
        firstColumn: own,
        lastColumn: own,
        ...stripes(pale)
      };
    }
    if (family === 1) {
      const top: Look = { lines: lines('t', THIN, main) };
      const left: Look = { lines: lines('l', THIN, main) };
      return {
        wholeTable: { font: text(1), lines: lines('lrtb', THIN, main) },
        headerRow: filled,
        totalRow: { ...strong, lines: lines('t', DOUBLE, main) },
        firstColumn: strong,
        lastColumn: strong,
        firstRowStripe: top,
        secondRowStripe: top,
        firstColumnStripe: left,
        secondColumnStripe: left
      };
    }
    return {
      wholeTable: { font: text(1), lines: lines('lrtbvh', THIN, main) },
      headerRow: { ...strong, lines: lines('b', MEDIUM, main) },
      totalRow: { ...strong, lines: lines('t', DOUBLE, main) },
      firstColumn: strong,
      lastColumn: strong,
      ...stripes(pale)
    };
  }
  if (family === 0)
    return {
      wholeTable: { font: text(1), lines: lines('lrtbh', THIN, soft) },
      headerRow: filled,
      totalRow: { ...strong, lines: lines('t', DOUBLE, main) },
      firstColumn: strong,
      lastColumn: strong,
      ...stripes(pale)
    };
  if (family === 1)
    return {
      wholeTable: { font: text(1), fill: pale, lines: lines('vh', THIN, white) },
      headerRow: { ...filled, lines: lines('b', THICK, white) },
      totalRow: { ...filled, lines: lines('t', THICK, white) },
      firstColumn: filled,
      lastColumn: filled,
      ...stripes(deeper)
    };
  if (family === 2)
    return {
      wholeTable: {
        font: text(1),
        lines: {
          ...lines('tb', MEDIUM, black),
          ...(plain ? lines('lrvh', THIN, black) : {})
        }
      },
      headerRow: { ...filled, lines: lines('b', MEDIUM, black) },
      totalRow: { lines: lines('t', DOUBLE, black) },
      firstColumn: filled,
      lastColumn: filled,
      ...stripes(color(0, M15))
    };
  return {
    wholeTable: { font: text(1), fill: pale, lines: lines('lrtbvh', THIN, soft) },
    headerRow: strong,
    totalRow: { ...strong, lines: lines('t', MEDIUM, main) },
    firstColumn: strong,
    lastColumn: strong,
    ...stripes(deeper)
  };
}

const stripes = (fill: string): TableStyle => ({
  firstRowStripe: { fill },
  firstColumnStripe: { fill }
});

/** Table styles a file defines itself. */
export function readTableStyles(
  root: XmlNode | undefined,
  styles: StyleTable
): Record<string, TableStyle> {
  const out: Record<string, TableStyle> = {};
  const formats = root?.child('dxfs')?.elements('dxf') ?? [];
  for (const node of root?.child('tableStyles')?.elements('tableStyle') ?? []) {
    const style: TableStyle = {};
    for (const part of node.elements('tableStyleElement')) {
      const name = part.get('type') as ElementName;
      const dxf = formats[Number(part.get('dxfId') ?? -1)];
      if (!ELEMENTS.includes(name)) continue;
      const { bg, bd, cl, bl, it, ul, st } = dxf ? styles.dxf(dxf) : ({} as CellStyle);
      const font = Object.fromEntries(
        Object.entries({ cl, bl, it, ul, st }).filter(([, v]) => v)
      );
      const inner = dxf && styles.innerLines(dxf);
      style[name] = {
        ...(Object.keys(font).length ? { font } : {}),
        ...(bg?.rgb ? { fill: bg.rgb } : {}),
        ...(bd || inner
          ? { lines: { ...bd, ...inner } as Look['lines'] }
          : {}),
        ...(part.get('size') ? { size: Math.max(1, Number(part.get('size'))) } : {})
      };
    }
    out[node.get('name') ?? ''] = style;
  }
  return out;
}

export function readTableFlags(info: XmlNode | undefined): TableFlags {
  const on = (name: string) => /^(1|true)$/.test(info?.get(name) ?? '');
  return {
    firstColumn: on('showFirstColumn'),
    lastColumn: on('showLastColumn'),
    rowStripes: on('showRowStripes'),
    columnStripes: on('showColumnStripes')
  };
}

export const tableStyle = (
  name: string | undefined,
  looks: TableLooks
): TableStyle | undefined =>
  name ? (looks.custom[name] ?? builtInTableStyle(name, looks.theme)) : undefined;

// Drawing ----------------------------------------------------------------------

/** What a table gives 1 of its cells, under the cell's own formatting. */
export type TableCellLook = Pick<CellStyle, 'cl' | 'bl' | 'it' | 'ul' | 'st'> & {
  fill?: string;
  bd?: Partial<Record<'t' | 'r' | 'b' | 'l', BorderSide>>;
};

export type DrawnTable = {
  range: Range;
  header: boolean;
  totals: boolean;
  style: TableStyle;
  flags: TableFlags;
  isRowShown: (row: number) => boolean;
  isColumnShown: (column: number) => boolean;
};

type Line = { kind: string; first: boolean; next?: string };

/** Works out each cell's look once for each kind of row and column. */
export function tableCellLooks(
  table: DrawnTable
): (row: number, column: number) => TableCellLook | undefined {
  const { range, header, totals, style, flags } = table;
  const band = (name: 'Row' | 'Column') =>
    [style[`first${name}Stripe`]?.size ?? 1, style[`second${name}Stripe`]?.size ?? 1] as const;
  /** Hidden rows don't count, so stripes stay even in a filtered table. */
  const layOut = (
    start: number,
    end: number,
    shown: (i: number) => boolean,
    kindOf: (i: number, seen: number) => string
  ) => {
    const lines = new Map<number, Line>();
    let previous: Line | undefined;
    let seen = 0;
    for (let i = start; i <= end; i++) {
      if (!shown(i)) continue;
      const kind = kindOf(i, seen);
      if (!/^[HT]$/.test(kind)) seen++;
      const line: Line = { kind, first: !previous };
      if (previous) previous.next = kind;
      lines.set(i, line);
      previous = line;
    }
    return lines;
  };
  const [r1, r2] = band('Row');
  const [c1, c2] = band('Column');
  const rows = layOut(range.startRow, range.endRow, table.isRowShown, (r, seen) =>
    header && r === range.startRow
      ? 'H'
      : totals && r === range.endRow
        ? 'T'
        : String(seen % (r1 + r2))
  );
  const columns = layOut(
    range.startColumn,
    range.endColumn,
    table.isColumnShown,
    (c, seen) =>
      `${seen % (c1 + c2)}${c === range.startColumn ? 'F' : ''}${c === range.endColumn ? 'L' : ''}`
  );

  /** Parts of the style that cover a cell, the strongest last. */
  const covering = (row: string, column: string) => {
    const isFirst = column.includes('F');
    const isLast = column.includes('L');
    const isData = row !== 'H' && row !== 'T';
    const inRow = isData ? Number(row) : 0;
    const inColumn = parseInt(column, 10);
    const covers: Record<ElementName, boolean> = {
      wholeTable: true,
      firstColumnStripe: isData && flags.columnStripes && inColumn < c1,
      secondColumnStripe: isData && flags.columnStripes && inColumn >= c1,
      firstRowStripe: isData && flags.rowStripes && inRow < r1,
      secondRowStripe: isData && flags.rowStripes && inRow >= r1,
      lastColumn: flags.lastColumn && isLast,
      firstColumn: flags.firstColumn && isFirst,
      headerRow: row === 'H',
      totalRow: row === 'T',
      firstHeaderCell: row === 'H' && flags.firstColumn && isFirst,
      lastHeaderCell: row === 'H' && flags.lastColumn && isLast,
      firstTotalCell: row === 'T' && flags.firstColumn && isFirst,
      lastTotalCell: row === 'T' && flags.lastColumn && isLast
    };
    return ELEMENTS.filter((name) => covers[name] && style[name]);
  };
  /** Whether 2 cells side by side lie in the same piece of a part. */
  const together = (
    name: ElementName,
    axis: 'row' | 'column',
    from: string,
    to: string | undefined
  ): boolean => {
    if (to === undefined) return false;
    if (name === 'wholeTable') return true;
    if (axis === 'row') {
      if (/^(firstColumn|lastColumn)$/.test(name)) return true;
      if (name.endsWith('ColumnStripe')) return !/[HT]/.test(from + to);
      if (!name.endsWith('RowStripe') || /[HT]/.test(from + to)) return false;
      const isFirst = name === 'firstRowStripe';
      return Number(from) < r1 === isFirst && Number(to) < r1 === isFirst && Number(to) > Number(from);
    }
    if (/^(headerRow|totalRow|firstRowStripe|secondRowStripe)$/.test(name)) return true;
    if (!name.endsWith('ColumnStripe')) return false;
    const [a, b] = [parseInt(from, 10), parseInt(to, 10)];
    const isFirst = name === 'firstColumnStripe';
    return a < c1 === isFirst && b < c1 === isFirst && b > a;
  };

  const cache = new Map<string, TableCellLook>();
  return (r, c) => {
    const row = rows.get(r);
    const column = columns.get(c);
    if (!row || !column) return undefined;
    const key = `${row.kind},${row.next},${row.first}|${column.kind},${column.next},${column.first}`;
    let look = cache.get(key);
    if (look) return look;
    look = {};
    const here = covering(row.kind, column.kind);
    for (const name of here) {
      const { font, fill } = style[name]!;
      Object.assign(look, font);
      if (fill) look.fill = fill;
    }
    const rank = (name: ElementName) => ELEMENTS.indexOf(name);
    /** The line after this cell, chosen from both cells that share it. */
    const edge = (
      axis: 'row' | 'column',
      after: string | undefined,
      beyond: ElementName[]
    ): BorderSide | undefined => {
      const kind = axis === 'row' ? row.kind : column.kind;
      const [end, start, inner] =
        axis === 'row' ? (['b', 't', 'h'] as const) : (['r', 'l', 'v'] as const);
      let best: BorderSide | undefined;
      let strength = -1;
      const offer = (name: ElementName, side: Side) => {
        const line = style[name]!.lines?.[side];
        if (line && rank(name) >= strength) {
          best = line;
          strength = rank(name);
        }
      };
      for (const name of here)
        offer(name, together(name, axis, kind, after) ? inner : end);
      for (const name of beyond)
        offer(name, together(name, axis, kind, after) ? inner : start);
      return best;
    };
    const own = (side: 't' | 'l') =>
      here.reduce<BorderSide | undefined>(
        (line, name) => style[name]!.lines?.[side] ?? line,
        undefined
      );
    const bd = {
      t: row.first ? own('t') : undefined,
      l: column.first ? own('l') : undefined,
      b: edge('row', row.next, row.next ? covering(row.next, column.kind) : []),
      r: edge('column', column.next, column.next ? covering(row.kind, column.next) : [])
    };
    const drawn = Object.entries(bd).filter(([, line]) => line);
    if (drawn.length) look.bd = Object.fromEntries(drawn);
    cache.set(key, look);
    return look;
  };
}

const isAutomatic = (rgb: string | null | undefined, normal: string | undefined) =>
  !rgb || /^#?000000$/.test(rgb) || rgb.toLowerCase() === normal?.toLowerCase();

/**
 * A cell's own formatting over its table's. What equals the workbook's normal
 * style counts as not formatted, as in Excel.
 */
export function overTable(
  own: CellStyle | undefined,
  look: TableCellLook,
  normal: CellStyle | undefined
): CellStyle {
  const { fill, bd, cl, bl, it, ul, st } = look;
  const out: CellStyle = { ...own };
  if (fill && !own?.bg?.rgb) out.bg = { rgb: fill };
  if (cl && isAutomatic(own?.cl?.rgb, normal?.cl?.rgb ?? undefined)) out.cl = cl;
  if (bl && !own?.bl) out.bl = bl;
  if (it && !own?.it) out.it = it;
  if (ul && !own?.ul?.s) out.ul = ul;
  if (st && !own?.st?.s) out.st = st;
  if (bd) {
    const sides = Object.entries(own?.bd ?? {}).filter(([, line]) => line?.s);
    out.bd = { ...bd, ...Object.fromEntries(sides) };
  }
  return out;
}

/** A table as the snapshot holds it, ready to draw; undefined without a style. */
export function drawnTable(
  table: Pick<Table, 'id' | 'range' | 'options'>,
  looks: TableLooks,
  shown: Pick<DrawnTable, 'isRowShown' | 'isColumnShown'>
): DrawnTable | undefined {
  const name = writtenStyle(table.options?.tableStyleId);
  const style = tableStyle(name, looks);
  return (
    style && {
      range: table.range,
      header: table.options?.showHeader !== false,
      totals: !!table.options?.showFooter,
      style,
      flags: tableFlags(looks, table.id, name),
      ...shown
    }
  );
}

import { safeUrl } from './links';
import { readChart, type ChartData, type RangeReader } from './charts';
import {
  anchorAt,
  anchorBox,
  anchorPoint,
  EMU,
  pointsToPixels,
  widthToPixels
} from './geometry';
import { OfficePackage, sheetParts, type SheetPart } from './package';
import {
  displayFormula,
  offsetFormula,
  parseCell,
  parseRange,
  parseSqref,
  tokenize,
  refRange,
  type Range
} from './refs';
import { readCfRule, readDvRule } from './rules';
import { attribute, innerElement, parseCells, SheetData } from './sheet-data';
import { readThemeColors, StyleTable } from './styles';
import {
  NO_TABLE_STYLE,
  readTableFlags,
  readTableStyles,
  tableStyle,
  type TableLooks
} from './table-styles';
import {
  RESOURCE,
  type Anchor,
  type Cell,
  type CellStyle,
  type CfRule,
  type Chart,
  type DefinedName,
  type Drawing,
  type Drawings,
  type DvRule,
  type FileReport,
  type Filter,
  type FilterColumn,
  type Notes,
  type OpenedFile,
  type Pivot,
  type RichText,
  type Sheet,
  type Snapshot,
  type Table,
  type TableFilter,
  type Tables,
  type TextRun,
  writeResource
} from './types';
import { decodeExcelText, decodeXml, parseXml, type XmlNode } from './xml';
import { FileRefusedError } from './zip';

export type ReadLimits = { maxCells: number; maxMerges: number };

export type Layout = {
  sheetName: string;
  widths: number[];
  defaultWidth: number;
  rowHeight: number;
};

export type ReadOptions = {
  name: string;
  limits?: ReadLimits;
  ids?: ReadonlyMap<string, string>;
  /** Called with the column widths of the first sheet, before any values. */
  onLayout?: (layout: Layout) => void;
  onProgress?: (done: number, label: string) => void;
};

export const isOn = (value: string | undefined) => /^(1|true)$/.test(value ?? '');
const NO_LIMITS: ReadLimits = { maxCells: Infinity, maxMerges: Infinity };

/** Values a style must state so that column styles don't show through. */
const STATED: CellStyle = {
  bg: null,
  bd: null,
  n: null,
  ht: null,
  vt: null,
  tb: null,
  pd: null
};

export function richText(
  runs: { text: string; style: CellStyle }[],
  link?: { id: string; url: string }
): RichText {
  let text = '';
  const textRuns: TextRun[] = [];
  for (const run of runs) {
    const t = run.text.replace(/\r?\n/g, '\r');
    if (t && Object.keys(run.style).length)
      textRuns.push({
        st: text.length,
        ed: text.length + t.length,
        ts: run.style
      });
    text += t;
  }
  const paragraphs = [];
  for (let i = 0; i <= text.length; i++)
    if (i === text.length || text[i] === '\r')
      paragraphs.push({ startIndex: i });
  return {
    id: 'd',
    documentStyle: {},
    body: {
      dataStream: `${text}\r\n`,
      textRuns,
      paragraphs,
      ...(link && text.length
        ? {
            customRanges: [
              {
                startIndex: 0,
                endIndex: text.length - 1,
                rangeType: 0,
                rangeId: link.id,
                properties: { url: link.url }
              }
            ]
          }
        : {})
    }
  };
}

type SharedString = {
  text: string;
  runs?: { text: string; style: CellStyle }[];
};

function readString(node: XmlNode, styles: StyleTable): SharedString {
  const runs = node.elements('r');
  if (!runs.length)
    return { text: decodeExcelText(node.child('t')?.text ?? '') };
  const parts = runs.map((run) => ({
    text: decodeExcelText(run.child('t')?.text ?? ''),
    style: styles.font(run.child('rPr'))
  }));
  return { text: parts.map((p) => p.text).join(''), runs: parts };
}

function isoSerial(text: string): number | string {
  const time = Date.parse(/[zZ]|[+-]\d\d:\d\d$/.test(text) ? text : `${text}Z`);
  return Number.isNaN(time) ? text : time / 86_400_000 + 25_569;
}

/** Excel's 'Sheet 2'!A1 becomes the editor's #gid=…&range=A1. */
export function linkIn(
  location: string,
  sheetId: (name: string) => string | undefined
): string | null {
  const m = /^#?(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(location);
  const id = m && sheetId((m[1] ?? m[2]!).replace(/''/g, "'"));
  return id ? `#gid=${id}&range=${m![3]!.replace(/\$/g, '')}` : null;
}

export function readWorkbook(
  pack: OfficePackage,
  options: ReadOptions
): OpenedFile {
  const limits = options.limits ?? NO_LIMITS;
  const progress = options.onProgress ?? (() => {});
  const workbook = pack.workbookPart;
  if (/macroEnabled/i.test(pack.contentType(workbook) ?? ''))
    throw new FileRefusedError(
      'macro-file',
      'This workbook contains macros, which can’t run or be kept here. In Excel, choose Save As, pick Excel Workbook (.xlsx), and open that copy.'
    );
  const root = pack.doc(workbook).root;
  if (root.local !== 'workbook')
    throw new FileRefusedError(
      'not-a-workbook',
      'This isn’t an Excel workbook. Choose a file that ends in .xlsx or .csv.'
    );
  const rels = pack.rels(workbook);
  const partOf = (type: string) =>
    rels.find((r) => r.type === type && !r.external && pack.has(r.target))
      ?.target;
  const themePart = partOf('theme');
  const stylesPart = partOf('styles');
  const styles = new StyleTable(
    stylesPart ? pack.doc(stylesPart).root : undefined,
    readThemeColors(themePart ? pack.doc(themePart).root : undefined)
  );
  const sheets = sheetParts(pack, options.ids);
  if (!sheets.length)
    throw new FileRefusedError(
      'not-a-workbook',
      'This file has no worksheets to show. Files with only chart sheets can’t be opened here.'
    );
  const idByName = new Map(sheets.map((s) => [s.name.toLowerCase(), s.id]));
  const date1904 = isOn(root.child('workbookPr')?.get('date1904'));

  const snapshot: Snapshot = {
    id: `wb-${crypto.randomUUID()}`,
    name: options.name,
    appVersion: '1.7.0',
    locale: 'enUS',
    styles: {},
    sheetOrder: sheets.map((s) => s.id),
    sheets: {},
    resources: [],
    custom: {}
  };
  const report: FileReport = {
    sheets: [],
    tables: [],
    notes: [],
    links: [],
    images: [],
    names: [],
    validations: [],
    conditionalFormats: [],
    charts: [],
    pivots: [],
    kept: []
  };
  const activeTab = Number(
    root.path('bookViews', 'workbookView')?.get('activeTab') ?? 0
  );
  const activeNode = root.child('sheets')?.elements('sheet')[activeTab];
  const active =
    sheets.find((s) => s.node === activeNode && s.state === 'visible') ??
    sheets.find((s) => s.state === 'visible') ??
    sheets[0]!;

  if (options.onLayout) {
    const layout = readLayout(pack.doc(active.part).root);
    options.onLayout({ sheetName: active.name, ...layout });
  }

  progress(0.05, 'Reading text');
  const strings: SharedString[] = [];
  const stringsPart = partOf('sharedStrings');
  if (stringsPart)
    for (const si of pack.doc(stringsPart).root.elements('si'))
      strings.push(readString(si, styles));

  const context: SheetContext = {
    pack,
    styles,
    strings,
    snapshot,
    report,
    limits,
    date1904,
    cellCount: 0,
    sheetId: (name) => idByName.get(name.toLowerCase()),
    resources: {
      cf: {},
      dv: {},
      notes: {},
      filters: {},
      drawings: {},
      tables: {}
    },
    arrays: {},
    charts: [],
    usedStyles: new Set(),
    tableLooks: {
      theme: styles.theme,
      custom: readTableStyles(
        stylesPart ? pack.doc(stylesPart).root : undefined,
        styles
      ),
      flags: {}
    }
  };
  sheets.forEach((sheet, index) => {
    progress(0.1 + (0.8 * index) / sheets.length, sheet.name);
    readSheet(sheet, context);
  });
  progress(0.92, 'Reading charts and names');

  for (const index of context.usedStyles) {
    const style = styles.formats[index] ?? {};
    snapshot.styles[`x${index}`] = { ...STATED, ...style };
  }

  const readCells: RangeReader = (name, range) => {
    const id = context.sheetId(name);
    const sheet = id ? snapshot.sheets[id] : undefined;
    if (!sheet) return null;
    const out: (string | number | null)[] = [];
    const lastRow = Math.min(range.endRow, range.startRow + 4999);
    for (let r = range.startRow; r <= lastRow; r++)
      for (let c = range.startColumn; c <= range.endColumn; c++) {
        const cell = sheet.cellData[r]?.[c];
        const v = cell?.v;
        out.push(
          v === undefined || v === null || typeof v === 'boolean'
            ? null
            : shownLabel(v, cell, snapshot)
        );
      }
    return out;
  };
  for (const chart of context.charts) {
    const data = chart.read(readCells);
    report.charts.push({ ...chart.place, ...data });
  }

  readNames(root, sheets, snapshot, report, context.sheetId);
  readKept(pack, root, sheets, report);

  const { resources } = context;
  writeResource(snapshot, RESOURCE.conditionalFormats, resources.cf);
  writeResource(snapshot, RESOURCE.validation, resources.dv);
  writeResource(snapshot, RESOURCE.notes, resources.notes);
  writeResource(snapshot, RESOURCE.filters, resources.filters);
  writeResource(snapshot, RESOURCE.drawings, resources.drawings);
  writeResource(snapshot, RESOURCE.tables, resources.tables);
  snapshot.custom = { arrays: context.arrays, tableLooks: context.tableLooks };
  progress(1, 'Done');
  return { snapshot, report, activeSheet: active.id };
}

/** Dates used as chart labels read as dates, not as serial numbers. */
function shownLabel(
  value: string | number,
  cell: Cell | null | undefined,
  snapshot: Snapshot
): string | number {
  if (typeof value !== 'number') return value;
  const style =
    typeof cell?.s === 'string' ? snapshot.styles[cell.s] : cell?.s;
  const pattern = style?.n?.pattern ?? '';
  if (!/[dmy]/i.test(pattern.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '')))
    return value;
  const date = new Date((value - 25_569) * 86_400_000);
  return new Intl.DateTimeFormat('en-US', {
    timeZone: 'UTC',
    ...(/d/i.test(pattern)
      ? { month: 'short', day: 'numeric' }
      : { month: 'short' })
  }).format(date);
}

type SheetContext = {
  pack: OfficePackage;
  styles: StyleTable;
  strings: SharedString[];
  snapshot: Snapshot;
  report: FileReport;
  limits: ReadLimits;
  date1904: boolean;
  cellCount: number;
  sheetId: (name: string) => string | undefined;
  resources: {
    cf: Record<string, CfRule[]>;
    dv: Record<string, DvRule[]>;
    notes: Record<string, Notes>;
    filters: Record<string, Filter>;
    drawings: Record<string, Drawings>;
    tables: Record<string, Tables>;
  };
  /** Spilled values of array formulas, shown until they're recalculated. */
  arrays: Record<
    string,
    { row: number; column: number; range: Range; cells: Cell[][] }[]
  >;
  charts: {
    place: Pick<Chart, 'id' | 'sheetId' | 'from' | 'to' | 'box'>;
    read: (cells: RangeReader) => ChartData;
  }[];
  usedStyles: Set<number>;
  tableLooks: TableLooks;
};

function readLayout(root: XmlNode): Omit<Layout, 'sheetName'> {
  const format = root.child('sheetFormatPr');
  const base = Number(format?.get('baseColWidth') ?? 8);
  const width = Number(format?.get('defaultColWidth') ?? 0);
  const defaultWidth = width
    ? widthToPixels(width)
    : Math.ceil((base * 7 + 5) / 8) * 8;
  const height = Number(format?.get('defaultRowHeight') ?? 15);
  const widths: number[] = Array.from({ length: 40 }, () => defaultWidth);
  for (const col of root.child('cols')?.elements('col') ?? []) {
    const last = Math.min(Number(col.get('max') ?? 0), 40);
    for (let c = Number(col.get('min') ?? 1); c <= last; c++)
      widths[c - 1] = isOn(col.get('hidden'))
        ? 0
        : widthToPixels(Number(col.get('width') ?? 9.14));
  }
  return { widths, defaultWidth, rowHeight: pointsToPixels(height || 15) };
}

function readSheet(part: SheetPart, context: SheetContext): void {
  const { pack, styles, report, resources, limits } = context;
  const { id, name } = part;
  const root = pack.doc(part.part).root;
  const p = root.prefix;
  const layout = readLayout(root);
  const place = (ref: string) => {
    const range = parseSqref(ref)[0];
    return {
      sheetId: id,
      row: range?.startRow ?? 0,
      column: range?.startColumn ?? 0
    };
  };
  const view = root.path('sheetViews', 'sheetView');
  const pane = view?.child('pane');
  const frozen = pane?.get('state')?.startsWith('frozen') ?? false;
  const rows = frozen ? Math.trunc(Number(pane!.get('ySplit') ?? 0)) : 0;
  const columns = frozen ? Math.trunc(Number(pane!.get('xSplit') ?? 0)) : 0;
  const sheet: Sheet = {
    id,
    name,
    tabColor: styles.color(root.path('sheetPr', 'tabColor')) ?? '',
    hidden: part.state === 'visible' ? 0 : 1,
    rowCount: 200,
    columnCount: 26,
    defaultRowHeight: layout.rowHeight,
    defaultColumnWidth: layout.defaultWidth,
    showGridlines: /^(0|false)$/.test(view?.get('showGridLines') ?? '1')
      ? 0
      : 1,
    zoomRatio: Math.min(
      4,
      Math.max(0.1, Number(view?.get('zoomScale') ?? 100) / 100)
    ),
    freeze: {
      xSplit: columns,
      ySplit: rows,
      startRow: rows || -1,
      startColumn: columns || -1
    },
    mergeData: [],
    cellData: {},
    rowData: {},
    columnData: {}
  };
  const normal = styles.formats[0];
  if (normal)
    sheet.defaultStyle = {
      ff: normal.ff,
      fs: normal.fs,
      ...(normal.cl && normal.cl.rgb !== '#000000' ? { cl: normal.cl } : {})
    };
  context.snapshot.sheets[id] = sheet;

  const mergeNodes = root.child('mergeCells')?.elements('mergeCell') ?? [];
  if (mergeNodes.length > limits.maxMerges)
    throw new FileRefusedError(
      'too-many-merges',
      `“${name}” has ${mergeNodes.length.toLocaleString('en-US')} merged ranges. The limit is ${limits.maxMerges.toLocaleString('en-US')}. Unmerge some of them in Excel and try again.`
    );
  sheet.mergeData = mergeNodes.map((n) => parseRange(n.get('ref') ?? 'A1'));

  const stats = { cells: 0, formulas: 0 };
  let maxRow = 0;
  let maxColumn = 0;

  const styledColumns = new Set<number>();
  for (const col of root.child('cols')?.elements('col') ?? []) {
    const last = Math.min(Number(col.get('max') ?? 0), 1000);
    const style = Number(col.get('style') ?? 0);
    const wide = Number(col.get('max') ?? 0) > 200;
    for (let c = Number(col.get('min') ?? 1) - 1; c < last; c++) {
      const info: { w?: number; hd?: number; s?: string } = {};
      if (col.get('width')) info.w = widthToPixels(Number(col.get('width')));
      if (isOn(col.get('hidden'))) info.hd = 1;
      if (style) {
        info.s = `x${style}`;
        context.usedStyles.add(style);
        styledColumns.add(c);
      }
      if (Object.keys(info).length) sheet.columnData![c] = info;
      if (!wide) maxColumn = Math.max(maxColumn, c);
    }
  }

  const links = new Map<string, { url: string; id: string }>();
  let lostLinks = 0;
  for (const link of root.child('hyperlinks')?.elements('hyperlink') ?? []) {
    const range = parseSqref(link.get('ref') ?? 'A1')[0]!;
    const relId = link.getLocal('id');
    const location = link.get('location');
    const target = pack.rel(part.part, relId)?.target;
    const url = target
      ? target + (location ? `#${location}` : '')
      : linkIn(location ?? '', context.sheetId);
    const key = `${range.startRow},${range.startColumn}`;
    if (url && safeUrl(url)) links.set(key, { url, id: `link-${key}` });
    else lostLinks++;
  }

  const tag = { v: `${p}v`, f: `${p}f`, is: `${p}is` };
  const shared = new Map<
    string,
    { formula: string; row: number; column: number }
  >();
  const spills: Range[] = [];
  let dataTables = 0;
  const data = new SheetData(root.child('sheetData')?.raw ?? '', p);
  for (const row of data.rows) {
    const r = row.index;
    const info: NonNullable<Sheet['rowData']>[number] = {};
    const height = attribute(row.attrs, 'ht');
    if (height) {
      const pixels = pointsToPixels(Number(height));
      if (isOn(attribute(row.attrs, 'customHeight'))) {
        info.h = pixels;
        info.ia = 0;
      } else {
        info.h = pixels;
        info.ah = pixels;
        info.ia = 1;
      }
    }
    if (isOn(attribute(row.attrs, 'hidden'))) info.hd = 1;
    const rowStyle = isOn(attribute(row.attrs, 'customFormat'))
      ? Number(attribute(row.attrs, 's') ?? 0)
      : 0;
    if (rowStyle) {
      info.s = `x${rowStyle}`;
      context.usedStyles.add(rowStyle);
    }
    if (Object.keys(info).length) sheet.rowData![r] = info;
    const target: Record<number, Cell> = {};
    let any = false;
    parseCells(row.body, p, (raw) => {
      const c = raw.column;
      const cell: Cell = {};
      const s = Number(attribute(raw.attrs, 's') ?? 0);
      if (s || rowStyle || styledColumns.has(c)) {
        cell.s = `x${s}`;
        context.usedStyles.add(s);
      }
      if (raw.inner) {
        const type = attribute(raw.attrs, 't') ?? 'n';
        const f = raw.inner.includes(`<${tag.f}`)
          ? innerElement(raw.inner, tag.f)
          : null;
        if (f) {
          const kind = attribute(f.attrs, 't');
          const text = decodeXml(f.text);
          if (kind === 'shared') {
            const si = attribute(f.attrs, 'si') ?? '';
            if (text) {
              shared.set(si, { formula: text, row: r, column: c });
              cell.f = `=${displayFormula(text)}`;
            } else {
              const master = shared.get(si);
              if (master)
                cell.f = `=${displayFormula(offsetFormula(master.formula, r - master.row, c - master.column))}`;
            }
          } else if (kind === 'dataTable') dataTables++;
          else if (text) cell.f = `=${displayFormula(text)}`;
          if (kind === 'array' && text) {
            const range = parseRange(attribute(f.attrs, 'ref') ?? 'A1');
            if (
              range.startRow !== range.endRow ||
              range.startColumn !== range.endColumn
            ) {
              spills.push(range);
              (context.arrays[id] ??= []).push({
                row: r,
                column: c,
                range,
                cells: []
              });
            }
          }
          if (cell.f) {
            stats.formulas++;
            report.firstFormula ??= { sheetId: id, row: r, column: c };
          }
        }
        let rich: SharedString['runs'];
        if (type === 'inlineStr') {
          const at = raw.inner.indexOf(`<${tag.is}`);
          if (at >= 0) {
            const string = readInline(raw.inner.slice(at), styles);
            cell.v = string.text;
            cell.t = 1;
            rich = string.runs;
          }
        } else {
          const v = innerElement(raw.inner, tag.v);
          if (v) {
            const text = decodeXml(v.text);
            switch (type) {
              case 's': {
                const string = strings(context, Number(text));
                cell.v = string.text;
                cell.t = 1;
                rich = string.runs;
                break;
              }
              case 'b':
                cell.v = isOn(text) ? 1 : 0;
                cell.t = 3;
                break;
              case 'str':
              case 'e':
                cell.v = decodeExcelText(text);
                cell.t = 1;
                break;
              case 'd': {
                const serial = isoSerial(text);
                cell.v = serial;
                cell.t = typeof serial === 'number' ? 2 : 1;
                break;
              }
              default: {
                const n = Number(text);
                if (text !== '' && !Number.isNaN(n)) {
                  cell.v = n;
                  cell.t = 2;
                }
              }
            }
          }
        }
        const key = `${r},${c}`;
        const link = links.get(key);
        if (rich && !cell.f) cell.p = richText(rich);
        if (link && !cell.f && typeof cell.v === 'string' && cell.v)
          cell.p = richText(rich ?? [{ text: cell.v, style: {} }], link);
        if (link) {
          report.links.push({
            url: link.url,
            place: { sheetId: id, row: r, column: c }
          });
          if (!cell.p) lostLinks++;
          links.delete(key);
        }
        if (cell.f || cell.v !== undefined) {
          stats.cells++;
          if (++context.cellCount > limits.maxCells)
            throw new FileRefusedError(
              'too-many-cells',
              `This workbook has more than ${limits.maxCells.toLocaleString('en-US')} cells with content, which is the limit here. Split it into smaller files in Excel and open those.`
            );
        }
      }
      if (cell.s !== undefined || cell.v !== undefined || cell.f) {
        target[c] = cell;
        any = true;
        if (c > maxColumn) maxColumn = c;
      }
    });
    if (any) sheet.cellData[r] = target;
    if (r > maxRow) maxRow = r;
  }

  // Values an array formula spilled belong to the formula, not to the cells.
  spills.forEach((range, i) => {
    const entry = context.arrays[id]![i]!;
    for (let r = range.startRow; r <= range.endRow; r++) {
      const line: Cell[] = [];
      for (let c = range.startColumn; c <= range.endColumn; c++) {
        const cell = sheet.cellData[r]?.[c];
        line.push(cell ? { v: cell.v, t: cell.t } : {});
        if (cell && (r !== entry.row || c !== entry.column) && !cell.f) {
          delete cell.v;
          delete cell.t;
        }
      }
      entry.cells.push(line);
    }
  });

  for (const merge of sheet.mergeData) {
    maxRow = Math.max(maxRow, Math.min(merge.endRow, maxRow + 1000));
    maxColumn = Math.max(maxColumn, Math.min(merge.endColumn, 1000));
  }
  sheet.rowCount = Math.max(maxRow + 101, 200);
  sheet.columnCount = Math.max(maxColumn + 11, 26);

  report.sheets.push({ id, name, ...stats, hidden: !!sheet.hidden });
  addKept(report, 'What-if data table', dataTables, id);
  addKept(report, 'Link that can’t be shown on its cell', lostLinks, id);

  readRules(root, id, context, place);
  readNotes(part, context);
  readTables(part, context);
  readFilter(root, sheet, resources.filters);
  readDrawings(part, sheet, context);
  readPivots(part, context);
}

function strings(context: SheetContext, index: number): SharedString {
  return context.strings[index] ?? { text: '' };
}

function readInline(fragment: string, styles: StyleTable): SharedString {
  // The fragment starts at <is>; parsing stops where that element closes.
  return readString(parseXml(fragment).root, styles);
}

export function addKept(
  report: FileReport,
  label: string,
  count: number,
  sheetId?: string,
  ref?: string
): void {
  if (!count) return;
  const found = report.kept.find((k) => k.label === label);
  if (found) {
    found.count += count;
    return;
  }
  const [row, column] = ref ? parseCell(ref.split(':')[0]!) : [0, 0];
  report.kept.push({
    label,
    count,
    ...(sheetId ? { place: { sheetId, row, column } } : {})
  });
}

function readRules(
  root: XmlNode,
  id: string,
  context: SheetContext,
  place: (ref: string) => FileReport['images'][number]['place']
): void {
  const { report, resources, styles } = context;
  const rules: { priority: number; rule: CfRule }[] = [];
  let skipped = 0;
  for (const block of root.elements('conditionalFormatting')) {
    const sqref = block.get('sqref') ?? '';
    for (const node of block.elements('cfRule')) {
      const rule = readCfRule(node, sqref, styles);
      if (!rule) {
        skipped++;
        continue;
      }
      rules.push({
        priority: Number(node.get('priority') ?? 0),
        rule: {
          cfId: `cf-${rules.length + 1}`,
          ranges: parseSqref(sqref),
          stopIfTrue: isOn(node.get('stopIfTrue')),
          rule
        }
      });
      report.conditionalFormats.push({ place: place(sqref) });
    }
  }
  if (rules.length)
    resources.cf[id] = rules
      .sort((a, b) => a.priority - b.priority)
      .map((r) => r.rule);

  const validations: DvRule[] = [];
  const add = (node: XmlNode, extended: boolean) => {
    const rule = readDvRule(node, `dv-${validations.length + 1}`, extended);
    if (!rule) return;
    validations.push(rule);
    const range = rule.ranges[0]!;
    report.validations.push({
      place: { sheetId: id, row: range.startRow, column: range.startColumn }
    });
  };
  for (const node of root.child('dataValidations')?.elements() ?? [])
    add(node, false);
  for (const ext of root.child('extLst')?.elements('ext') ?? []) {
    for (const node of ext.child('dataValidations')?.elements() ?? [])
      add(node, true);
    for (const block of ext
      .child('conditionalFormattings')
      ?.elements('conditionalFormatting') ?? [])
      for (const node of block.elements('cfRule'))
        // Extra detail for a rule that's already listed above has no priority.
        if (node.get('priority')) skipped++;
    addKept(
      report,
      'Group of sparklines',
      ext.child('sparklineGroups')?.elements().length ?? 0,
      id
    );
    addKept(
      report,
      'Slicer',
      ext.child('slicerList')?.elements().length ?? 0,
      id
    );
  }
  if (validations.length) resources.dv[id] = validations;
  addKept(report, 'Conditional format of a newer kind', skipped, id);
}

function readNotes(part: SheetPart, context: SheetContext): void {
  const { pack, report, resources } = context;
  const rels = pack.rels(part.part);
  const comments = rels.find((r) => r.type === 'comments');
  if (comments && pack.has(comments.target))
    for (const node of pack
      .doc(comments.target)
      .root.child('commentList')
      ?.elements('comment') ?? []) {
      const [row, col] = parseCell(node.get('ref') ?? 'A1');
      let text = '';
      const body = node.child('text');
      for (const t of body?.descendants('t') ?? [])
        if (t.parent?.local !== 'rPh') text += t.text;
      text = decodeExcelText(text).replace(/\r\n?/g, '\n');
      ((resources.notes[part.id] ??= {})[row] ??= {})[col] = {
        id: `note-${row}-${col}`,
        row,
        col,
        width: 200,
        height: Math.min(260, 48 + 18 * Math.ceil(text.length / 26)),
        note: text,
        show: false
      };
      report.notes.push({
        text,
        place: { sheetId: part.id, row, column: col }
      });
    }
  addKept(
    report,
    'Threaded comment, shown as a note',
    rels
      .filter((r) => r.type === 'threadedComment' && pack.has(r.target))
      .reduce((n, r) => n + pack.doc(r.target).root.elements().length, 0),
    part.id
  );
}

export function readTable(root: XmlNode, sheetId: string): Table {
  const header = root.get('headerRowCount') !== '0';
  const totals = Number(root.get('totalsRowCount') ?? 0) > 0;
  const name = root.get('displayName') ?? root.get('name') ?? 'Table';
  return {
    id: `${sheetId}-table-${root.get('id') ?? name}`,
    name,
    range: parseRange(root.get('ref') ?? 'A1'),
    options: {
      showHeader: header,
      showFooter: totals,
      hasTotalRow: totals,
      showAutoFilter: !!root.child('autoFilter'),
      tableStyleId: root.child('tableStyleInfo')?.get('name') ?? NO_TABLE_STYLE
    },
    filters: { tableColumnFilterList: [] },
    columns: (root.child('tableColumns')?.elements('tableColumn') ?? []).map(
      (c, i) => ({
        id: `column-${c.get('id') ?? i + 1}`,
        displayName: decodeExcelText(c.get('name') ?? '').replace(
          /\r\n?/g,
          '\n'
        ),
        dataType: 'none',
        formula: '',
        ...(c.get('totalsRowLabel')
          ? { totalsRowLabel: c.get('totalsRowLabel') }
          : {}),
        ...(c.get('totalsRowFunction')
          ? { totalsRowFunction: c.get('totalsRowFunction') }
          : {}),
        meta: {},
        style: {}
      })
    ),
    meta: {}
  };
}

const filteredColumns = (table: XmlNode) =>
  (table.child('autoFilter')?.elements('filterColumn') ?? []).filter(
    (column) => column.elements().length
  );

/** A column's chosen values, or null for a kind of filter that's only kept. */
export function chosenValues(column: XmlNode): string[] | null {
  const values = column.child('filters');
  if (!values || values.child('dateGroupItem')) return null;
  return [
    ...values.elements('filter').map((f) => f.get('val') ?? ''),
    ...(isOn(values.get('blank')) ? [''] : [])
  ];
}

/** Takes over a table's filters when all of them can be changed here. */
function readTableFilters(
  root: XmlNode,
  table: Table,
  sheet: Sheet,
  tables: Tables
): boolean {
  const columns = filteredColumns(root);
  if (!columns.length) return true;
  const chosen = columns.map(chosenValues);
  if (chosen.includes(null)) return false;
  const list: (TableFilter | null)[] = table.columns.map(() => null);
  columns.forEach((column, i) => {
    list[Number(column.get('colId') ?? 0)] = {
      filterType: 'manual',
      values: chosen[i]!
    };
  });
  table.filters = { tableColumnFilterList: list };
  // Rows this filter hides are the filter's, not rows somebody hid.
  for (let r = table.range.startRow + 1; r <= table.range.endRow; r++)
    if (sheet.rowData?.[r]?.hd) {
      tables.tableFilteredOutRows.push(r);
      delete sheet.rowData[r]!.hd;
    }
  return true;
}

function readTables(part: SheetPart, context: SheetContext): void {
  const { pack, report, resources } = context;
  for (const rel of pack.rels(part.part)) {
    if (rel.type !== 'table' || !pack.has(rel.target)) continue;
    const root = pack.doc(rel.target).root;
    const table = readTable(root, part.id);
    if (!table.columns.length) continue;
    context.tableLooks.flags[table.id] = readTableFlags(root.child('tableStyleInfo'));
    const style = table.options?.tableStyleId;
    if (style !== NO_TABLE_STYLE && !tableStyle(style, context.tableLooks))
      addKept(report, `Table style that can’t be shown (${style})`, 1, part.id, root.get('ref'));
    (resources.tables[part.id] ??= {
      tables: [],
      tableFilteredOutRows: []
    }).tables.push(table);
    report.tables.push({
      name: table.name,
      place: {
        sheetId: part.id,
        row: table.range.startRow,
        column: table.range.startColumn
      }
    });
    if (readTableFilters(root, table, context.snapshot.sheets[part.id]!, resources.tables[part.id]!))
      continue;
    const filters = filteredColumns(root).length;
    addKept(report, 'Filter set on a table', filters, part.id, root.get('ref'));
  }
}

function readFilter(
  root: XmlNode,
  sheet: Sheet,
  filters: Record<string, Filter>
): void {
  const node = root.child('autoFilter');
  if (!node?.get('ref')) return;
  const ref = parseRange(node.get('ref')!);
  const columns: FilterColumn[] = [];
  for (const column of node.elements('filterColumn')) {
    const colId = Number(column.get('colId') ?? 0);
    const values = column.child('filters');
    const custom = column.child('customFilters');
    if (values && !values.child('dateGroupItem'))
      columns.push({
        colId,
        filters: {
          ...(isOn(values.get('blank')) ? { blank: true } : {}),
          filters: values.elements('filter').map((f) => f.get('val') ?? '')
        }
      });
    else if (custom)
      columns.push({
        colId,
        customFilters: {
          ...(isOn(custom.get('and')) ? { and: 1 } : {}),
          customFilters: custom.elements('customFilter').map((f) => ({
            val: f.get('val') ?? '',
            ...(f.get('operator') ? { operator: f.get('operator') } : {})
          }))
        }
      });
  }
  const filter: Filter = { ref };
  if (columns.length) {
    filter.filterColumns = columns;
    // Rows this filter hides are the filter's, not rows somebody hid.
    filter.cachedFilteredOut = [];
    for (let r = ref.startRow + 1; r <= Math.min(ref.endRow, sheet.rowCount); r++)
      if (sheet.rowData?.[r]?.hd) {
        filter.cachedFilteredOut.push(r);
        delete sheet.rowData[r]!.hd;
      }
  }
  filters[sheet.id] = filter;
}

const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp'
};

export function base64(bytes: Uint8Array): string {
  let text = '';
  for (let i = 0; i < bytes.length; i += 32768)
    text += String.fromCharCode(...bytes.subarray(i, i + 32768));
  return btoa(text);
}

function readAnchor(node: XmlNode | undefined): Anchor {
  const value = (name: string) => Number(node?.child(name)?.text ?? 0);
  return {
    column: value('col'),
    columnOffset: value('colOff') / EMU,
    row: value('row'),
    rowOffset: value('rowOff') / EMU
  };
}

/** Where an anchor sits; 1 cell or fixed anchors get a second corner. */
export function readPlacement(
  anchor: XmlNode,
  sheet: Sheet
): { from: Anchor; to: Anchor } {
  if (anchor.local === 'twoCellAnchor')
    return {
      from: readAnchor(anchor.child('from')),
      to: readAnchor(anchor.child('to'))
    };
  const ext = anchor.child('ext');
  const width = Number(ext?.get('cx') ?? 0) / EMU;
  const height = Number(ext?.get('cy') ?? 0) / EMU;
  const pos = anchor.child('pos');
  const from = pos
    ? anchorAt(
        sheet,
        Number(pos.get('x') ?? 0) / EMU,
        Number(pos.get('y') ?? 0) / EMU
      )
    : readAnchor(anchor.child('from'));
  const point = anchorPoint(sheet, from);
  return {
    from,
    to: anchorAt(sheet, point.left + width, point.top + height)
  };
}

export const drawingId = (part: string, node: XmlNode | undefined, n: number) =>
  `${part.split('/').pop()!.replace('.xml', '')}-${node?.get('id') ?? 'x'}-${n}`;

/** Pictures in a drawing part, with IDs that survive edits to the others. */
export function drawingEntries(part: string, root: XmlNode) {
  const seen = new Map<string, number>();
  return root.elements().flatMap((anchor) => {
    if (!anchor.local.endsWith('Anchor')) return [];
    const pic = anchor.child('pic');
    const props =
      pic?.path('nvPicPr', 'cNvPr') ??
      anchor.path('graphicFrame', 'nvGraphicFramePr', 'cNvPr') ??
      [...anchor.descendants('cNvPr')][0];
    const key = props?.get('id') ?? 'x';
    const n = seen.get(key) ?? 0;
    seen.set(key, n + 1);
    return [{ anchor, pic, props, id: drawingId(part, props, n) }];
  });
}

function readDrawings(
  part: SheetPart,
  sheet: Sheet,
  context: SheetContext
): void {
  const { pack, report, resources, styles } = context;
  const rootRels = pack.rels(part.part);
  for (const rel of rootRels) {
    if (rel.type !== 'drawing' || !pack.has(rel.target)) continue;
    const drawing = pack.doc(rel.target).root;
    const rels = pack.rels(rel.target);
    for (const { anchor, pic, props, id } of drawingEntries(
      rel.target,
      drawing
    )) {
      const { from, to } = readPlacement(anchor, sheet);
      const box = anchorBox(sheet, from, to);
      const place = { sheetId: part.id, row: from.row, column: from.column };
      if (pic) {
        const embed = pic.path('blipFill', 'blip')?.getLocal('embed');
        const target = rels.find((r) => r.id === embed && !r.external)?.target;
        const type = IMAGE_TYPES[target?.split('.').pop()?.toLowerCase() ?? ''];
        if (!target || !type || !pack.has(target)) {
          addKept(report, 'Picture that browsers can’t show', 1, part.id);
          continue;
        }
        const placement = { from, to, angle: 0, flipX: false, flipY: false };
        const image: Drawing = {
          unitId: context.snapshot.id,
          subUnitId: part.id,
          drawingId: id,
          drawingType: 0,
          imageSourceType: 'BASE64',
          source: `data:${type};base64,${base64(pack.zip.bytes(target))}`,
          ...(props?.get('descr') ? { description: props.get('descr') } : {}),
          transform: { ...box, angle: 0, flipX: false, flipY: false },
          sheetTransform: placement,
          axisAlignSheetTransform: placement,
          // Moves and sizes with cells, only moves, or neither
          anchorType:
            anchor.local === 'absoluteAnchor' ||
            anchor.get('editAs') === 'absolute'
              ? '2'
              : anchor.local === 'oneCellAnchor' ||
                  anchor.get('editAs') === 'oneCell'
                ? '0'
                : '1'
        };
        const list = (resources.drawings[part.id] ??= { data: {}, order: [] });
        list.data[id] = image;
        list.order.push(id);
        report.images.push({ place });
        continue;
      }
      const chartNode = [...anchor.descendants('chart')][0];
      const target = rels.find((r) => r.id === chartNode?.getLocal('id'));
      if (chartNode && target && pack.has(target.target)) {
        const chartRoot = pack.doc(target.target).root;
        const newer = target.type !== 'chart';
        context.charts.push({
          place: { id, sheetId: part.id, from, to, box },
          read: (cells) => {
            if (!newer) return readChart(chartRoot, styles.theme, cells);
            let title = '';
            const node = chartRoot.path('chart', 'title');
            for (const t of node?.descendants('t') ?? []) title += t.text;
            return { title, kind: 'other', stacked: false, series: [] };
          }
        });
        continue;
      }
      addKept(report, 'Shape or text box', 1, part.id);
    }
  }
}

function readPivots(part: SheetPart, context: SheetContext): void {
  const { pack, report } = context;
  for (const rel of pack.rels(part.part)) {
    if (rel.type !== 'pivotTable' || !pack.has(rel.target)) continue;
    const root = pack.doc(rel.target).root;
    const pivot: Pivot = {
      name: root.get('name') ?? 'Pivot table',
      sheetId: part.id,
      range: parseRange(root.child('location')?.get('ref') ?? 'A1')
    };
    const pages = Number(root.child('location')?.get('rowPageCount') ?? 0);
    if (pages)
      pivot.range.startRow = Math.max(0, pivot.range.startRow - pages - 1);
    const cache = pack
      .rels(rel.target)
      .find((r) => r.type === 'pivotCacheDefinition');
    if (cache && pack.has(cache.target)) {
      const source = pack
        .doc(cache.target)
        .root.path('cacheSource', 'worksheetSource');
      if (source)
        pivot.source = {
          sheet: source.get('sheet'),
          ...(source.get('ref') ? { range: parseRange(source.get('ref')!) } : {}),
          ...(source.get('name') ? { table: source.get('name') } : {})
        };
    }
    report.pivots.push(pivot);
  }
}

function readNames(
  root: XmlNode,
  sheets: SheetPart[],
  snapshot: Snapshot,
  report: FileReport,
  sheetId: (name: string) => string | undefined
): void {
  const all = root.child('sheets')?.elements('sheet') ?? [];
  const names: Record<string, DefinedName> = {};
  let print = 0;
  for (const node of root.child('definedNames')?.elements('definedName') ??
    []) {
    const name = node.get('name') ?? '';
    if (/^_xlnm\./i.test(name)) {
      if (/Print/i.test(name)) print++;
      continue;
    }
    const local = node.get('localSheetId');
    const owner =
      local === undefined
        ? undefined
        : sheets.find((s) => s.node === all[Number(local)])?.id;
    if (local !== undefined && !owner) continue;
    const hidden = isOn(node.get('hidden'));
    const text = displayFormula(node.text);
    const tokens = tokenize(text);
    const only = tokens.length === 1 ? tokens[0]! : undefined;
    const isRef = only?.kind === 'ref' && !!only.sheet && !only.external;
    const id = `name-${owner ?? 'all'}-${name}`;
    names[id] = {
      id,
      name,
      formulaOrRefString: isRef ? text : `=${text}`,
      localSheetId: owner ?? 'AllDefaultWorkbook',
      comment: node.get('comment') ?? '',
      hidden
    };
    if (hidden) continue;
    const target = isRef ? sheetId(only.sheet!) : undefined;
    const range = isRef ? refRange(only) : undefined;
    report.names.push({
      name,
      ...(target && range
        ? {
            place: {
              sheetId: target,
              row: range.startRow,
              column: range.startColumn
            }
          }
        : {})
    });
  }
  writeResource(snapshot, RESOURCE.names, names);
  addKept(report, 'Print area or print title', print);
}

function readKept(
  pack: OfficePackage,
  root: XmlNode,
  sheets: SheetPart[],
  report: FileReport
): void {
  const names = pack.zip.names();
  const count = (pattern: RegExp) => names.filter((n) => pattern.test(n)).length;
  const total = root.child('sheets')?.elements('sheet').length ?? 0;
  addKept(report, 'Chart sheet or dialog', total - sheets.length);
  addKept(report, 'Link to another workbook', count(/externalLinks\/[^/]+\.xml$/i));
  addKept(report, 'Data connection', count(/queryTables\/[^/]+\.xml$/i));
  addKept(report, 'Form control', count(/ctrlProps\/[^/]+\.xml$/i));
  addKept(report, 'Embedded file', count(/embeddings\//i));
  addKept(report, 'Custom data part', count(/customXml\/item\d+\.xml$/i));
  for (const sheet of sheets) {
    const node = pack.doc(sheet.part).root;
    if (node.child('sheetProtection'))
      addKept(report, 'Sheet protected in Excel', 1, sheet.id);
    if (node.child('headerFooter'))
      addKept(report, 'Printed header or footer', 1, sheet.id);
    if (Number(node.child('sheetFormatPr')?.get('outlineLevelRow') ?? 0))
      addKept(report, 'Sheet with grouped rows', 1, sheet.id);
  }
}

import type { Range } from './refs';

/**
 * The parts of a Univer workbook snapshot this app reads and writes. Declared
 * here so that the file code runs in a worker and in tests without Univer.
 */
export type Color = { rgb?: string | null; th?: number };
export type BorderSide = { s: number; cl?: Color };
export type CellStyle = {
  ff?: string | null;
  fs?: number;
  bl?: number;
  it?: number;
  ul?: { s: number; t?: number; cl?: Color };
  st?: { s: number };
  va?: number | null;
  cl?: Color | null;
  bg?: Color | null;
  bd?: Partial<
    Record<'t' | 'r' | 'b' | 'l' | 'tl_br' | 'bl_tr', BorderSide | null>
  > | null;
  ht?: number | null;
  vt?: number | null;
  tb?: number | null;
  tr?: { a: number; v?: number } | null;
  pd?: { t?: number; r?: number; b?: number; l?: number } | null;
  n?: { pattern: string } | null;
};

export type TextRun = { st: number; ed: number; ts?: CellStyle };
export type CustomRange = {
  startIndex: number;
  endIndex: number;
  rangeType: number | string;
  rangeId: string;
  properties?: { url?: string; [key: string]: unknown };
};
export type RichText = {
  id: string;
  documentStyle: Record<string, unknown>;
  body?: {
    dataStream: string;
    textRuns?: TextRun[];
    paragraphs?: { startIndex: number }[];
    customRanges?: CustomRange[];
  };
  drawings?: Record<string, unknown>;
};

/** Univer cell types: 1 text, 2 number, 3 true or false, 4 text kept as typed */
export type Cell = {
  v?: string | number | boolean | null;
  t?: number | null;
  f?: string | null;
  si?: string | null;
  s?: string | CellStyle | null;
  p?: RichText | null;
  custom?: Record<string, unknown> | null;
  ref?: string;
};

export type RowInfo = {
  h?: number;
  ia?: number;
  ah?: number;
  hd?: number;
  s?: string | CellStyle | null;
};
export type ColumnInfo = {
  w?: number;
  hd?: number;
  s?: string | CellStyle | null;
};

export type Sheet = {
  id: string;
  name: string;
  tabColor?: string;
  hidden?: number;
  rowCount: number;
  columnCount: number;
  defaultRowHeight?: number;
  defaultColumnWidth?: number;
  defaultStyle?: string | CellStyle | null;
  showGridlines?: number;
  gridlinesColor?: string;
  zoomRatio?: number;
  freeze?: {
    xSplit: number;
    ySplit: number;
    startRow: number;
    startColumn: number;
  };
  mergeData?: Range[];
  cellData: Record<number, Record<number, Cell | null>>;
  rowData?: Record<number, RowInfo>;
  columnData?: Record<number, ColumnInfo>;
};

export type Snapshot = {
  id: string;
  name: string;
  appVersion?: string;
  locale?: string;
  styles: Record<string, CellStyle | null>;
  sheetOrder: string[];
  sheets: Record<string, Sheet>;
  resources?: { name: string; data: string }[];
  custom?: Record<string, unknown>;
};

export type CfRule = {
  cfId: string;
  ranges: Range[];
  stopIfTrue: boolean;
  rule: {
    type: string;
    subType?: string;
    operator?: string;
    value?: unknown;
    style?: CellStyle;
    isBottom?: boolean;
    isPercent?: boolean;
    isShowValue?: boolean;
    config?: unknown;
  };
};

export type DvRule = {
  uid: string;
  type: string;
  operator?: string;
  formula1?: string;
  formula2?: string;
  allowBlank?: boolean;
  showErrorMessage?: boolean;
  error?: string;
  errorTitle?: string;
  errorStyle?: number;
  showInputMessage?: boolean;
  prompt?: string;
  promptTitle?: string;
  showDropDown?: boolean;
  renderMode?: number;
  ranges: Range[];
};

export type Note = {
  id: string;
  row: number;
  col: number;
  width: number;
  height: number;
  note: string;
  show?: boolean;
};
export type Notes = Record<number, Record<number, Note>>;

export type FilterColumn = {
  colId: number;
  filters?: { blank?: boolean; filters?: string[] };
  customFilters?: {
    and?: number;
    customFilters: { val: string | number; operator?: string }[];
  };
};
export type Filter = {
  ref: Range;
  filterColumns?: FilterColumn[];
  cachedFilteredOut?: number[];
};

export type Anchor = {
  column: number;
  columnOffset: number;
  row: number;
  rowOffset: number;
};
export type Drawing = {
  unitId: string;
  subUnitId: string;
  drawingId: string;
  drawingType: number;
  imageSourceType: string;
  source: string;
  title?: string;
  description?: string;
  transform: {
    left: number;
    top: number;
    width: number;
    height: number;
    angle?: number;
    flipX?: boolean;
    flipY?: boolean;
  };
  sheetTransform?: { from: Anchor; to: Anchor; angle?: number };
  axisAlignSheetTransform?: { from: Anchor; to: Anchor };
  anchorType?: string;
};
export type Drawings = { data: Record<string, Drawing>; order: string[] };

export type TableColumn = {
  id: string;
  displayName: string;
  dataType?: string;
  formula?: string;
  totalsRowLabel?: string;
  totalsRowFunction?: string;
  meta?: Record<string, unknown>;
  style?: Record<string, unknown>;
};
/** A column's filter in a table, as Univer keeps it. */
export type TableFilter = {
  filterType: 'manual' | 'condition' | 'color' | 'record';
  /** The displayed values to keep; blanks are an empty text */
  values?: unknown[];
  filterInfo?: {
    conditionType: 'date' | 'number' | 'string' | 'logic';
    compareType: string;
    expectedValue?: unknown;
  };
};
export type Table = {
  id: string;
  name: string;
  range: Range;
  options?: {
    showHeader?: boolean;
    showFooter?: boolean;
    hasTotalRow?: boolean;
    showAutoFilter?: boolean;
    tableStyleId?: string;
  };
  filters?: { tableColumnFilterList?: (TableFilter | null | undefined)[] };
  columns: TableColumn[];
  meta?: Record<string, unknown>;
};
export type Tables = { tables: Table[]; tableFilteredOutRows: number[] };

export type DefinedName = {
  id: string;
  name: string;
  formulaOrRefString: string;
  localSheetId?: string;
  comment?: string;
  hidden?: boolean;
};

export const RESOURCE = {
  conditionalFormats: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
  validation: 'SHEET_DATA_VALIDATION_PLUGIN',
  notes: 'SHEET_NOTE_PLUGIN',
  filters: 'SHEET_FILTER_PLUGIN',
  drawings: 'SHEET_DRAWING_PLUGIN',
  names: 'SHEET_DEFINED_NAME_PLUGIN',
  tables: 'SHEET_TABLE_PLUGIN'
} as const;

export function readResource<T>(
  snapshot: Snapshot,
  name: string
): Record<string, T> {
  const data = snapshot.resources?.find((r) => r.name === name)?.data;
  return data ? (JSON.parse(data) as Record<string, T>) : {};
}

export function writeResource(
  snapshot: Snapshot,
  name: string,
  value: Record<string, unknown>
): void {
  snapshot.resources = (snapshot.resources ?? []).filter(
    (r) => r.name !== name
  );
  snapshot.resources.push({ name, data: JSON.stringify(value) });
}

/** Data read from a chart in the file, enough to draw a simple picture. */
export type ChartSeries = {
  name: string;
  values: (number | null)[];
  labels: string[];
  xValues?: (number | null)[];
  color?: string;
  kind: ChartKind;
  valuesRef?: string;
  labelsRef?: string;
};
export type ChartKind =
  | 'bar'
  | 'barHorizontal'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'scatter'
  | 'other';
export type Chart = {
  id: string;
  sheetId: string;
  title: string;
  kind: ChartKind;
  stacked: boolean;
  series: ChartSeries[];
  from: Anchor;
  to: Anchor;
  box: { left: number; top: number; width: number; height: number };
};

export type Pivot = {
  name: string;
  sheetId: string;
  range: Range;
  source?: { sheet?: string; range?: Range; table?: string };
};

export type Place = { sheetId: string; row: number; column: number };

/** What came in with a file; the receipt is printed from this. */
export type FileReport = {
  sheets: {
    id: string;
    name: string;
    cells: number;
    formulas: number;
    hidden: boolean;
  }[];
  firstFormula?: Place;
  tables: { name: string; place: Place }[];
  notes: { text: string; place: Place }[];
  links: { url: string; place: Place }[];
  images: { place: Place }[];
  names: { name: string; place?: Place }[];
  validations: { place: Place }[];
  conditionalFormats: { place: Place }[];
  charts: Chart[];
  pivots: Pivot[];
  /** Kept in the file, not shown or not editable here. */
  kept: { label: string; count: number; place?: Place }[];
};

export type OpenedFile = {
  snapshot: Snapshot;
  report: FileReport;
  activeSheet: string;
};

export type Revert =
  | { type: 'cell'; row: number; column: number; cell: Cell | null }
  | { type: 'style'; cells: { row: number; column: number; style: CellStyle }[] }
  | { type: 'note'; row: number; column: number; note: Note | null }
  | { type: 'columnWidth'; column: number; width: number }
  | { type: 'rowHeight'; row: number; height: number; auto: boolean }
  | { type: 'hiddenRow'; row: number; hidden: boolean }
  | { type: 'hiddenColumn'; column: number; hidden: boolean }
  | { type: 'rename'; name: string }
  | { type: 'merge'; range: Range; merged: boolean }
  | { type: 'freeze'; rows: number; columns: number }
  | { type: 'removeSheet' }
  | { type: 'restoreSheet' }
  | { type: 'tabColor'; color: string }
  | { type: 'hiddenSheet'; hidden: boolean }
  | { type: 'gridlines'; shown: boolean }
  | { type: 'order'; order: string[] }
  | { type: 'resource'; name: string; value: unknown }
  | { type: 'definedName'; name: string; value: DefinedName | null }
  /** Position in the workbook's list of row and column changes */
  | { type: 'structure'; index: number };

export type Change = {
  id: string;
  sheetId: string;
  sheetName: string;
  /** Cell or range, such as B4; empty for changes to the sheet itself */
  ref: string;
  kind:
    | 'value'
    | 'formula'
    | 'style'
    | 'note'
    | 'structure'
    | 'sheet'
    | 'rule'
    | 'image'
    | 'table'
    | 'name'
    | 'custom-function';
  before: string;
  after: string;
  revert?: Revert;
};

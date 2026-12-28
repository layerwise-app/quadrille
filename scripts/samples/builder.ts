import type {
  CellStyle,
  CfRule,
  DefinedName,
  DvRule,
  Note,
  Sheet,
  Snapshot,
  Table
} from '~/xlsx/types';
import { RESOURCE, writeResource } from '~/xlsx/types';
import { cellName, parseCell, parseRange } from '~/xlsx/refs';
import { NEW_TABLE_STYLE } from '~/xlsx/table-styles';

/** A small way to write a workbook by hand: cells by name, then their style. */
export type Value = string | number | boolean | null;

/** Days as Excel counts them; January 1, 1900, is 1. */
export const day = (text: string) =>
  Math.round(Date.parse(`${text}T00:00:00Z`) / 86_400_000) + 25_569;
export const time = (hours: number, minutes = 0) => (hours * 60 + minutes) / 1440;

const LINE = '#B4BCDD';
export const side = (cl = LINE, s = 1) => ({ s, cl: { rgb: cl } });

export class SheetBuilder {
  readonly sheet: Sheet;
  readonly notes: Record<number, Record<number, Note>> = {};
  readonly formats: CfRule[] = [];
  readonly rules: DvRule[] = [];
  readonly tables: Table[] = [];
  filter: string | null = null;

  constructor(
    private book: WorkbookBuilder,
    id: string,
    name: string,
    size: { rows: number; columns: number }
  ) {
    this.sheet = {
      id,
      name,
      rowCount: size.rows,
      columnCount: size.columns,
      defaultColumnWidth: 64,
      defaultRowHeight: 20,
      defaultStyle: { ff: 'Calibri', fs: 11 },
      mergeData: [],
      cellData: {},
      rowData: {},
      columnData: {}
    };
  }

  /** Text that starts with = is a formula. */
  set(ref: string, value: Value, style?: CellStyle): this {
    const [row, column] = parseCell(ref);
    const cell = ((this.sheet.cellData[row] ??= {})[column] ??= {})!;
    if (typeof value === 'string' && value.startsWith('=')) cell.f = value;
    else if (value !== null) {
      cell.v = typeof value === 'boolean' ? Number(value) : value;
      cell.t = typeof value === 'string' ? 1 : typeof value === 'boolean' ? 3 : 2;
    }
    if (style) this.style(ref, style);
    return this;
  }

  row(ref: string, values: Value[], style?: CellStyle): this {
    const [row, column] = parseCell(ref);
    values.forEach((value, i) => {
      if (value !== null) this.set(cellName(row, column + i), value);
    });
    if (style)
      this.style(`${ref}:${cellName(row, column + values.length - 1)}`, style);
    return this;
  }

  style(ref: string, style: CellStyle): this {
    const range = parseRange(ref);
    for (let r = range.startRow; r <= range.endRow; r++)
      for (let c = range.startColumn; c <= range.endColumn; c++) {
        const cell = ((this.sheet.cellData[r] ??= {})[c] ??= {})!;
        const before = this.book.styleOf(cell.s as string | undefined);
        cell.s = this.book.style({
          ...before,
          ...style,
          ...(style.bd ? { bd: { ...before.bd, ...style.bd } } : {})
        });
      }
    return this;
  }

  widths(widths: number[]): this {
    widths.forEach((w, c) => (this.sheet.columnData![c] = { w }));
    return this;
  }

  height(row: number, h: number): this {
    this.sheet.rowData![row - 1] = { h, ia: 0 };
    return this;
  }

  merge(ref: string): this {
    this.sheet.mergeData!.push(parseRange(ref));
    return this;
  }

  freeze(rows: number, columns: number): this {
    this.sheet.freeze = {
      xSplit: columns,
      ySplit: rows,
      startRow: rows || -1,
      startColumn: columns || -1
    };
    return this;
  }

  note(ref: string, note: string, height = 72): this {
    const [row, column] = parseCell(ref);
    (this.notes[row] ??= {})[column] = {
      id: `note-${this.sheet.id}-${row}-${column}`,
      row,
      col: column,
      width: 220,
      height,
      note
    };
    return this;
  }

  /** Conditional formatting by formula, written for the range's first cell. */
  when(ref: string, formula: string, style: CellStyle): this {
    this.formats.push({
      cfId: `cf-${this.sheet.id}-${this.formats.length + 1}`,
      ranges: [parseRange(ref)],
      stopIfTrue: false,
      rule: { type: 'highlightCell', subType: 'formula', value: formula, style }
    });
    return this;
  }

  check(ref: string, rule: Omit<DvRule, 'uid' | 'ranges'>): this {
    this.rules.push({
      allowBlank: true,
      showErrorMessage: true,
      errorStyle: 1,
      showDropDown: true,
      ...rule,
      uid: `dv-${this.sheet.id}-${this.rules.length + 1}`,
      ranges: ref.split(' ').map(parseRange)
    });
    return this;
  }

  table(ref: string, name: string, columns: string[]): this {
    this.tables.push({
      id: `table-${name}`,
      name,
      range: parseRange(ref),
      options: { showHeader: true, showAutoFilter: true, tableStyleId: NEW_TABLE_STYLE },
      filters: { tableColumnFilterList: [] },
      columns: columns.map((displayName, i) => ({
        id: `column-${i + 1}`,
        displayName,
        dataType: 'none',
        formula: '',
        meta: {},
        style: {}
      })),
      meta: {}
    });
    return this;
  }
}

export class WorkbookBuilder {
  private styles = new Map<string, string>();
  private byId = new Map<string, CellStyle>();
  private sheets: SheetBuilder[] = [];
  private names: DefinedName[] = [];

  constructor(private title: string) {}

  style(style: CellStyle): string {
    const key = JSON.stringify(style);
    let id = this.styles.get(key);
    if (!id) {
      id = `s${this.styles.size + 1}`;
      this.styles.set(key, id);
      this.byId.set(id, style);
    }
    return id;
  }

  styleOf(id: string | undefined): CellStyle {
    return (id && this.byId.get(id)) || {};
  }

  sheet(id: string, name: string, rows: number, columns: number): SheetBuilder {
    const sheet = new SheetBuilder(this, id, name, { rows, columns });
    this.sheets.push(sheet);
    return sheet;
  }

  name(name: string, target: string): this {
    this.names.push({
      id: `name-${name}`,
      name,
      formulaOrRefString: `=${target}`,
      localSheetId: 'AllDefaultWorkbook'
    });
    return this;
  }

  build(): Snapshot {
    const snapshot: Snapshot = {
      id: 'sample',
      name: this.title,
      appVersion: '1.7.0',
      locale: 'enUS',
      styles: Object.fromEntries(this.byId),
      sheetOrder: this.sheets.map((s) => s.sheet.id),
      sheets: Object.fromEntries(this.sheets.map((s) => [s.sheet.id, s.sheet])),
      resources: []
    };
    const each = <T>(pick: (s: SheetBuilder) => T, has: (value: T) => boolean) =>
      Object.fromEntries(
        this.sheets.flatMap((s) => {
          const value = pick(s);
          return has(value) ? [[s.sheet.id, value]] : [];
        })
      );
    const some = (list: unknown) => Object.keys(list as object).length > 0;
    writeResource(snapshot, RESOURCE.notes, each((s) => s.notes, some));
    writeResource(
      snapshot,
      RESOURCE.conditionalFormats,
      each((s) => s.formats, some)
    );
    writeResource(snapshot, RESOURCE.validation, each((s) => s.rules, some));
    writeResource(
      snapshot,
      RESOURCE.tables,
      Object.fromEntries(
        this.sheets
          .filter((s) => s.tables.length)
          .map((s) => [s.sheet.id, { tables: s.tables, tableFilteredOutRows: [] }])
      )
    );
    writeResource(
      snapshot,
      RESOURCE.names,
      Object.fromEntries(this.names.map((n) => [n.id, n]))
    );
    return snapshot;
  }
}

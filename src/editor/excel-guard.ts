import { IUndoRedoService, type ICommandInfo } from '@univerjs/presets';
import { plainValue } from '~/xlsx/cells';
import {
  cellProblem,
  factsOf,
  MAX_COLUMN_WIDTH,
  MAX_ROW_HEIGHT,
  mergeProblem,
  problemsIn,
  ruleProblems,
  type BookFacts,
  type Problem
} from '~/xlsx/excel-rules';
import { isFormat } from '~/xlsx/number-format';
import { cellName, intersects, type Range } from '~/xlsx/refs';
import {
  readResource,
  RESOURCE,
  type Cell,
  type CellStyle,
  type CfRule,
  type DvRule,
  type Pivot,
  type Snapshot
} from '~/xlsx/types';
import type { Univer } from './mount';

type Host = {
  univer: Univer['univer'];
  unitId: () => string;
  /** The workbook now, with its tables, names, filters, and rules */
  snapshot: () => Snapshot;
  /** The same without what takes long to gather */
  live: () => Snapshot;
  pivots: () => Pick<Pivot, 'name' | 'sheetId' | 'range'>[];
  notice: (message: string) => void;
  redo: () => Promise<boolean>;
};
type Params = {
  subUnitId?: string;
  range?: Range;
  cellValue?: Record<number, Record<number, Cell | null> | null>;
};
type History = IUndoRedoService & {
  _pitchUndoElement(unitId: string): { id?: string } | null;
};

/** Mutations after which tables, merges, names, or sheets may break a rule. */
const STRUCTURE =
  /merge|table|filter|defined-name|worksheet-(name|hide)|(insert|remove|copy)-sheet|(insert|remove|move)-(row|col|range)|reorder|data-validation|conditional|numfmt$|(col-width|row-height)$/;

/**
 * Keeps the workbook to what Excel allows. Merging, pasting, filling, dragging,
 * undo, and redo all end in mutations, so the workbook is checked right after
 * them, and a change that breaks a rule is taken back with a short message.
 */
export class ExcelGuard {
  /** Problems the file came with; they aren't the person's doing. */
  private known = new Set<string>();
  private good: unknown = null;
  private suspects = new Map<string, { sheetId: string; row: number; column: number; emptied: boolean }>();
  private timer: ReturnType<typeof setTimeout> | undefined;
  private waited = 0;
  private lastMove: 'undo' | 'redo' | null = null;

  constructor(private host: Host) {}

  /** A workbook was opened; what's wrong with it already stays allowed. */
  start(snapshot: Snapshot): void {
    this.known = new Set(this.inWorkbook(snapshot).map((p) => p.key));
    this.good = null;
    this.suspects.clear();
  }

  dispose(): void {
    clearTimeout(this.timer);
  }

  /** Why a whole copy of the workbook can't be shown, or null. */
  why(snapshot: Snapshot): string | null {
    return this.fresh(this.inWorkbook(snapshot))?.message ?? null;
  }

  /** Before a command: merging in a table, or a table that can't be there. */
  whyNot(id: string, sheetId: string, ranges: Range[]): string | null {
    const isMerge = id.startsWith('sheet.command.add-worksheet-merge');
    if (!isMerge && id !== 'sheet.command.add-table') return null;
    const facts = factsOf(this.host.snapshot(), this.host.pivots());
    const sheet = facts.sheets.find((s) => s.id === sheetId);
    if (!sheet) return null;
    if (isMerge) {
      const merged = ranges.filter(
        (r) => r.startRow !== r.endRow || r.startColumn !== r.endColumn
      );
      const table = sheet.tables.find((t) => merged.some((r) => intersects(r, t.range)));
      return table
        ? `Excel doesn’t allow merged cells in a table, and these are in “${table.name}”.`
        : null;
    }
    const range = ranges[0];
    if (!range) return null;
    const merge = sheet.merges.find((m) => intersects(m, range));
    if (merge)
      return `Excel doesn’t allow merged cells in a table. Unmerge ${cellName(merge.startRow, merge.startColumn)}:${cellName(merge.endRow, merge.endColumn)} first.`;
    const other = sheet.tables.find((t) => intersects(t.range, range));
    if (other)
      return `These cells belong to the table “${other.name}” already. Excel doesn’t allow a table on top of another.`;
    const cells = this.host.live().sheets[sheetId]!.cellData[range.startRow];
    const headings = [];
    for (let c = range.startColumn; c <= range.endColumn; c++)
      headings.push({
        text: String(plainValue(cells?.[c]).value),
        formula: !!(cells?.[c]?.f || cells?.[c]?.si)
      });
    const table = { id: 'new', name: 'New_table', range, headings };
    return (
      this.fresh(
        problemsIn(withTable(facts, sheetId, table)).filter((p) => /\bnew\b/.test(p.key))
      )?.message ?? null
    );
  }

  /** Before a table is added: a copied sheet's table needs a name of its own. */
  nameTable(params: { tableId?: string; name?: string }): void {
    const { name } = params;
    if (!name) return;
    const { sheets, names } = factsOf(this.host.snapshot());
    const taken = new Set(
      [...sheets.flatMap((s) => s.tables).filter((t) => t.id !== params.tableId), ...names].map(
        (n) => n.name.toLowerCase()
      )
    );
    for (let n = 2; taken.has(params.name!.toLowerCase()); n++) params.name = `${name}_${n}`;
  }

  /** Before a mutation: notes cells that may hold more than Excel takes. */
  note(info: Readonly<ICommandInfo>): void {
    if (info.id === 'sheet.mutation.set.numfmt') {
      const { subUnitId, values, refMap } = info.params as {
        subUnitId: string;
        values: Record<string, { ranges: Range[] }>;
        refMap: Record<string, { pattern?: string }>;
      };
      for (const [id, { pattern }] of Object.entries(refMap)) {
        const range = values[id]?.ranges[0];
        if (range && pattern && !isFormat(pattern))
          this.suspects.set(`${subUnitId}:${range.startRow}:${range.startColumn}`, {
            sheetId: subUnitId,
            row: range.startRow,
            column: range.startColumn,
            emptied: false
          });
      }
      return;
    }
    if (info.id !== 'sheet.mutation.set-range-values') return;
    const { subUnitId, cellValue } = (info.params ?? {}) as Params;
    if (!subUnitId || !cellValue) return;
    const old = this.host.live().sheets[subUnitId]?.cellData;
    for (const [r, row] of Object.entries(cellValue))
      for (const [c, cell] of Object.entries(row ?? {})) {
        const before = old?.[Number(r)]?.[Number(c)];
        const emptied =
          !this.lastMove &&
          plainValue(before).value !== '' &&
          (cell === null ||
            ('v' in cell && plainValue({ v: cell.v, t: cell.t }).value === '' && !cell.p?.body && !cell.f && !cell.si));
        if (emptied || cellProblem(cell))
          this.suspects.set(`${subUnitId}:${r}:${c}`, {
            sheetId: subUnitId,
            row: Number(r),
            column: Number(c),
            emptied
          });
      }
  }

  /** The person pressed undo or redo, which may bring a problem back. */
  moving(direction: 'undo' | 'redo'): void {
    this.lastMove = direction;
    setTimeout(() => {
      if (this.timer === undefined) this.lastMove = null;
    });
  }

  /** After a mutation. */
  follow(info: Readonly<ICommandInfo>): void {
    if (info.id === 'sheet.mutation.set-range-values') {
      if (!this.suspects.size && !this.touchesHeadings(info.params as Params)) {
        if (this.timer === undefined) this.settle();
        return;
      }
    } else if (!STRUCTURE.test(info.id)) return;
    this.schedule(0);
  }

  private schedule(ms: number): void {
    clearTimeout(this.timer);
    this.timer = setTimeout(() => {
      this.timer = undefined;
      this.check();
    }, ms);
  }

  private settle(): void {
    // The change is on the undo list only once its command is done.
    queueMicrotask(() => {
      if (this.timer !== undefined) return;
      this.good = this.top();
      this.lastMove = null;
    });
  }

  private get history(): History {
    return this.host.univer.__getInjector().get(IUndoRedoService) as History;
  }

  private top(): { id?: string } | null {
    return this.history._pitchUndoElement(this.host.unitId());
  }

  private check(): void {
    let problem = this.fresh(this.all());
    if (!problem) return this.done();
    const { message } = problem;
    if (this.lastMove === 'undo') {
      void this.host.redo();
      this.host.notice(message);
      return this.done();
    }
    const unitId = this.host.unitId();
    for (let i = 0; problem && i < 50; i++) {
      const item = this.top();
      if (!item || item === this.good) break;
      this.history.rollback(item.id as string, unitId);
      problem = this.fresh(this.all());
    }
    if (problem && this.waited < 10) {
      // A longer command may not have reached the undo list yet.
      this.waited++;
      return this.schedule(50);
    }
    // What can't be taken back is left out when the file is written.
    if (problem) this.known.add(problem.key);
    this.host.notice(message);
    this.done();
  }

  private done(): void {
    clearTimeout(this.timer);
    this.timer = undefined;
    this.waited = 0;
    this.lastMove = null;
    this.suspects.clear();
    this.good = this.top();
  }

  private fresh(problems: Problem[]): Problem | undefined {
    return problems.find((p) => !this.known.has(p.key));
  }

  private inWorkbook(snapshot: Snapshot): Problem[] {
    const out = [
      ...problemsIn(factsOf(snapshot, this.host.pivots())),
      ...ruleProblems(
        readResource<DvRule[]>(snapshot, RESOURCE.validation),
        readResource<CfRule[]>(snapshot, RESOURCE.conditionalFormats)
      )
    ];
    for (const sheet of Object.values(snapshot.sheets)) {
      const merges = mergeProblem(sheet.mergeData ?? []);
      if (merges) out.push({ ...merges, key: `${merges.key}:${sheet.id}` });
      if (Object.values(sheet.columnData ?? {}).some((c) => (c?.w ?? 0) > MAX_COLUMN_WIDTH))
        out.push({
          key: `wide:${sheet.id}`,
          message: 'Excel allows columns of up to 255 characters, which is 1,790 pixels.'
        });
      if (Object.values(sheet.rowData ?? {}).some((r) => (r?.h ?? 0) > MAX_ROW_HEIGHT))
        out.push({
          key: `high:${sheet.id}`,
          message: 'Excel allows rows of up to 409.5 points, which is 546 pixels.'
        });
    }
    return out;
  }

  private all(): Problem[] {
    const snapshot = this.host.snapshot();
    const out: Problem[] = [];
    const { sheets } = this.suspects.size
      ? factsOf(snapshot)
      : { sheets: [] };
    for (const [key, { sheetId, row, column, emptied }] of this.suspects) {
      const cell = snapshot.sheets[sheetId]?.cellData[row]?.[column];
      const style = (typeof cell?.s === 'string' ? snapshot.styles[cell.s] : cell?.s) as CellStyle;
      const message = cell && cellProblem({ ...cell, s: style });
      if (message) out.push({ key: `cell:${key}`, message });
      if (!emptied || plainValue(cell).value !== '' || cell?.f || cell?.si) continue;
      const table = sheets
        .find((s) => s.id === sheetId)
        ?.tables.find(
          (t) =>
            t.options?.showHeader !== false &&
            t.range.startRow === row &&
            t.range.startColumn <= column &&
            t.range.endColumn >= column
        );
      if (table)
        out.push({
          key: `empty:${key}`,
          message: `${cellName(row, column)} is a heading of the table “${table.name}”. Excel doesn’t allow an empty one, so type another instead.`
        });
    }
    return [...out, ...this.inWorkbook(snapshot)];
  }

  private touchesHeadings({ subUnitId, cellValue }: Params): boolean {
    if (!subUnitId || !cellValue) return false;
    const tables = readResource<{ tables: { range: Range }[] }>(
      this.host.snapshot(),
      RESOURCE.tables
    )[subUnitId]?.tables;
    return !!tables?.some(({ range }) => cellValue[range.startRow]);
  }
}

function withTable(
  facts: BookFacts,
  sheetId: string,
  table: BookFacts['sheets'][number]['tables'][number]
): BookFacts {
  return {
    ...facts,
    sheets: facts.sheets.map((sheet) =>
      sheet.id === sheetId ? { ...sheet, tables: [...sheet.tables, table] } : sheet
    )
  };
}

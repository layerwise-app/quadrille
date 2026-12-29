import {
  CanceledError,
  ICommandService,
  ThemeService,
  IUndoRedoService,
  CommandType,
  type ICommandInfo,
  type IExecutionOptions
} from '@univerjs/presets';
import {
  FormulaExecutedStateType,
  IRenderManagerService,
  SetArrayFormulaDataMutation,
  SetTriggerFormulaCalculationStartMutation,
  SheetInterceptorService
} from '@univerjs/preset-sheets-core';
import { SheetsFindReplaceController } from '@univerjs/preset-sheets-find-replace';
import { SHEET_SHAPE } from '~/components/paper-grid';
import type { View } from '~/files/last-used';
import { config } from '~/quadrille.config';
import { functionNames } from '~/functions';
import { cellFormula, plainValue, sharedMasters } from '~/xlsx/cells';
import { showFormula, showValue } from '~/xlsx/display';
import {
  intersects,
  mapIndex,
  mapRange,
  quoteSheet,
  rangeName,
  type Range,
  type StructuralOp
} from '~/xlsx/refs';
import { blockedReason } from '~/xlsx/structure';
import {
  RESOURCE,
  type Cell,
  type Change,
  type ChartSeries,
  type CfRule,
  type DefinedName,
  type DvRule,
  type Filter,
  type Snapshot,
  type Tables
} from '~/xlsx/types';
import type { WriteInput } from '~/xlsx/write';
import {
  addChartPictures,
  CHART_COMPONENT,
  CHART_PREFIX,
  currentSeries,
  removeChartPictures
} from '~/workbook/charts';
import type { Difference, WorkbookDoc } from '~/workbook/doc';
import {
  dependencyCheck,
  fingerprint,
  lockedBy,
  moveStamps,
  type Stamp,
  type StampState
} from '~/workbook/stamps';
import { tableLooksOf, type TableLooks } from '~/xlsx/table-styles';
import { openFile } from '~/files/client';
import { TableManager } from '@univerjs/preset-sheets-table';
import { ChartPicture } from './chart-picture';
import { differencesIn, type CheckInput } from './compare';
import type { StampFacts } from './formula.worker';
import { ExcelGuard } from './excel-guard';
import { formatAtOnce } from './quick-formats';
import { TableStyles, withoutTableLook } from './table-looks';
import { mountUniver, type Univer } from './mount';
import { addOp, opFromMutation } from './ops';
import { scrollByTouch } from './touch';
import { showListArrows } from './list-arrow';
import { MarginLine, paper, StrongLines } from './paper';
import { StampMarks } from './stamp-marks';
import { applyDarkInk } from './ink';
import { editorTheme } from './theme';
import { revertChange } from './revert';

export type SessionOptions = {
  container: HTMLElement;
  doc: WorkbookDoc;
  dark: boolean;
  compact: boolean;
  readOnly: boolean;
  /** The file this workbook came from, to put parts of it back */
  original: () => Uint8Array | null;
  /** Something in the workbook changed and should be saved */
  onChange: () => void;
  /** Somebody started to type into a cell */
  onEditing?: () => void;
  /** Tells people why something didn't happen */
  onNotice: (message: string) => void;
  /** Stamps, differences, or the list of sheets may have changed */
  onUpdate: () => void;
};

type Params = {
  unitId?: string;
  subUnitId?: string;
  range?: Range;
  ranges?: Range[];
  fromRange?: Range;
  toRange?: Range;
  cellValue?: Record<number, Record<number, Cell | null>>;
  op?: unknown;
  drawings?: { drawingId?: string }[];
};
type Options = IExecutionOptions & {
  applyFormulaCalculationResult?: boolean;
  fromFormula?: boolean;
  qdInternal?: boolean;
};

const SCROLLED = 'sheet.operation.set-scroll';
const ZOOMED = 'sheet.operation.set-zoom-ratio';

/** Univer's own field for typing into cells */
const CELL_EDITOR = '__editor___INTERNAL_EDITOR__DOCS_NORMAL';

/** Mutations that change what's shown here and not the workbook. */
const VIEW_ONLY =
  /^formula\.mutation\.(?!set-defined-name|remove-defined-name)|toggle-note-popup|mark-dirty|row-auto-height|sheet\.operation|^doc\.|rich-text|skeleton|numfmt\.mutation\.preview/;

/** Mutations that move tables, or hide and show rows and columns. */
const LAYS_OUT =
  /table|filter|merge|(row|col|rows|cols|columns|col-hidden|row-hidden|visible|hidden|range|count|data|height|width)$/;

/** Commands that change cells inside a selection. */
const EDITS =
  /^sheet\.command\.(set-range-values|clear-selection|set-style|set-range-(bold|italic|underline|stroke|font|text-color|subscript|superscript)|set-(border|background|text|vertical|horizontal)|reset-|numfmt|mobile\.numfmt|paste|optional-paste|auto-fill|auto-clear|move-range|reorder|sort-range|insert-range|delete-range|add-worksheet-merge|remove-worksheet-merge|cut-content|apply-format|update-note|delete-note|addDataValidation|insert-cell-image)/;

export class EditorSession {
  readonly univer: Univer['univer'];
  readonly api: Univer['univerAPI'];
  private commands: ICommandService;
  private worker: Worker;
  private ops: StructuralOp[];
  private doc: WorkbookDoc;
  private disposed = false;
  private loading = true;
  private checking: ((input: CheckInput) => void) | null = null;
  private stampStates = new Map<string, StampState>();
  private showRendered = () => {};
  /** Resolves when the sheet is on the canvas for the first time. */
  readonly rendered = new Promise<void>((resolve) => {
    this.showRendered = resolve;
  });
  private stampTimer: ReturnType<typeof setTimeout> | undefined;
  private chartListeners = new Set<() => void>();
  private chartVersion = 0;
  /** Counts edits, so that saving knows whether something came after it. */
  edits = 0;
  private guard: ExcelGuard;
  private tableStyles: TableStyles;
  private looks!: TableLooks;
  private formatsAtOnce = false;

  private stopTouch: () => void;

  constructor(private options: SessionOptions) {
    this.doc = options.doc;
    this.ops = options.doc.ops;
    this.worker = new Worker(new URL('./formula.worker.ts', import.meta.url), {
      type: 'module'
    });
    paper.colors = config.colors[options.dark ? 'dark' : 'light'];
    options.container.toggleAttribute('data-read-only', options.readOnly);
    options.container.addEventListener('pointerdown', this.stopMenu, true);
    const { univer, univerAPI } = mountUniver(options.container, {
      dark: options.dark,
      compact: options.compact,
      worker: this.worker
    });
    this.univer = univer;
    this.api = univerAPI;
    this.commands = univer.__getInjector().get(ICommandService);
    applyDarkInk(univer);
    this.tableStyles = new TableStyles(univer, () => this.looks);
    this.guard = new ExcelGuard({
      univer,
      unitId: () => this.workbook.getId(),
      snapshot: () => this.withParts(),
      live: () => this.live,
      pivots: () => this.pivots(),
      notice: options.onNotice,
      redo: () => this.redo()
    });
    univerAPI.registerComponent(CHART_COMPONENT, ChartPicture(this));
    this.commands.beforeCommandExecuted((info, o) => this.before(info, o));
    this.commands.onCommandExecuted((info, o) => this.after(info, o));
    this.load(options.doc.snapshot);
    this.stopTouch = scrollByTouch(options.container, {
      selected: () => {
        const range = this.workbook.getActiveRange();
        return range
          ? `${range.getSheetId()}!${range.getRow()}:${range.getColumn()}`
          : '';
      },
      edit: () => {
        if (!options.readOnly) this.workbook.startEditing();
      }
    });
  }

  /** What the sheet was when it closed; the page saves it after that. */
  private last: WorkbookDoc | null = null;

  dispose(): void {
    if (this.edits) this.last = this.save();
    this.disposed = true;
    this.stopTouch();
    clearTimeout(this.stampTimer);
    clearTimeout(this.checkTimer);
    this.guard.dispose();
    this.worker.terminate();
    // Univer has a React root of its own, which can't be unmounted while the
    // page's React is still working.
    setTimeout(() => this.univer.dispose());
  }

  // Loading ---------------------------------------------------------------

  private load(snapshot: Snapshot): void {
    this.loading = true;
    const arrays = snapshot.custom?.arrays as Arrays | undefined;
    this.looks = tableLooksOf(snapshot);
    this.tableStyles.forget();
    this.guard.start(snapshot);
    addChartPictures(snapshot, this.doc.report?.charts ?? [], this.ops);
    for (const sheet of Object.values(snapshot.sheets))
      sheet.gridlinesColor = paper.colors.line;
    const workbook = this.api.createWorkbook(snapshot as never);
    this.tableStyles.attach();
    if (!this.formatsAtOnce)
      formatAtOnce(
        this.univer,
        () => this.workbook.getWorkbook(),
        () => this.tables()
      );
    this.formatsAtOnce = true;
    const id = workbook.getId();
    this.drawPaper(id);
    if (this.doc.activeSheet && snapshot.sheets[this.doc.activeSheet])
      workbook.setActiveSheet(this.doc.activeSheet);
    if (this.options.readOnly) workbook.setEditable(false);
    if (arrays) this.showArrays(id, arrays);
    this.loading = false;
    this.updateStamps();
    if (!snapshot.custom?.tableLooks) void this.findTableLooks();
  }

  /** Workbooks saved before table styles were drawn get theirs from the file. */
  private async findTableLooks(): Promise<void> {
    const { original, doc } = this;
    const opened = original && (await openFile(original, 'original.xlsx').catch(() => null));
    if (!opened || this.disposed || this.doc !== doc) return;
    this.looks = tableLooksOf(opened.snapshot);
    this.live.custom = { ...this.live.custom, tableLooks: this.looks };
    this.tableStyles.forget();
    this.repaint();
  }

  /** Draws every cell again after its look changed without an edit. */
  private repaint(): void {
    this.workbook.getActiveSheet().refreshCanvas();
  }

  /** The sheet has been painted, so it has a place and a selection */
  isRendered = false;

  /** Adds the 5th-row lines, the margin, and stamps to the canvas. */
  private drawPaper(id: string): void {
    if (!this.isRendered) {
      const { dispose } = this.api.addEvent(
        this.api.Event.LifeCycleChanged,
        ({ stage }) => {
          if (stage < this.api.Enum.LifecycleStages.Rendered) return;
          dispose();
          this.isRendered = true;
          this.showRendered();
          if (this.disposed) return;
          this.drawPaper(id);
          // Univer starts this seconds later, and Find does nothing until then.
          this.univer.__getInjector().get(SheetsFindReplaceController);
        }
      );
      return;
    }
    const sheets = this.api as unknown as {
      registerSheetMainExtension(id: string, ...e: unknown[]): void;
      registerSheetRowHeaderExtension(id: string, ...e: unknown[]): void;
    };
    sheets.registerSheetMainExtension(
      id,
      new StrongLines(),
      new StampMarks(() => ({
        stamps: this.stamps,
        state: (stamp) => this.stampState(stamp),
        dark: this.options.dark
      }))
    );
    sheets.registerSheetRowHeaderExtension(id, new MarginLine());
    showListArrows(
      this.univer,
      (sheetId, row, column) =>
        !this.options.readOnly &&
        this.listCell === `${sheetId}:${row}:${column}`,
      () => paper.colors
    );
    // Merged cells follow row and column changes only on a sheet that was
    // switched to, which a workbook's first sheet never was.
    this.commands.syncExecuteCommand('sheet.operation.set-worksheet-active', {
      unitId: id,
      subUnitId: this.workbook.getActiveSheet().getSheetId()
    });
  }

  /** Shows what array formulas spilled when Excel saved the file. */
  private showArrays(unitId: string, arrays: Arrays): void {
    const ranges: Record<string, Record<number, Record<number, Range>>> = {};
    const cells: Record<string, Record<number, Record<number, Cell>>> = {};
    for (const [sheet, list] of Object.entries(arrays))
      for (const { row, column, range, cells: values } of list) {
        ((ranges[sheet] ??= {})[row] ??= {})[column] = range;
        values.forEach((line, r) =>
          line.forEach((cell, c) => {
            ((cells[sheet] ??= {})[range.startRow + r] ??= {})[
              range.startColumn + c
            ] = cell;
          })
        );
      }
    void this.commands.executeCommand(
      SetArrayFormulaDataMutation.id,
      {
        arrayFormulaRange: { [unitId]: ranges },
        arrayFormulaCellData: { [unitId]: cells },
        arrayFormulaEmbedded: {}
      },
      { onlyLocal: true }
    );
  }

  /** Shows another copy of the workbook, such as a newer one. */
  replace(doc: WorkbookDoc): void {
    const active = this.workbook.getActiveSheet().getSheetId();
    this.api.disposeUnit(this.workbook.getId());
    this.doc = doc;
    this.ops = doc.ops;
    if (doc.snapshot.sheets[active]) doc.activeSheet = active;
    this.load(doc.snapshot);
    this.options.onUpdate();
  }

  // Places ----------------------------------------------------------------

  /** Where somebody is now, to come back to later */
  view(): View | null {
    const sheet = this.workbook.getActiveSheet();
    const range = sheet.getActiveRange()?.getRange();
    const { sheetViewStartRow: top, sheetViewStartColumn: left } =
      sheet.getScrollState();
    return range
      ? {
          sheetId: sheet.getSheetId(),
          startRow: range.startRow,
          startColumn: range.startColumn,
          endRow: range.endRow,
          endColumn: range.endColumn,
          top,
          left
        }
      : null;
  }

  /** Goes back to where somebody was, as far as it's still there. */
  goBack(view: View): void {
    const sheet = this.workbook.getSheetBySheetId(view.sheetId);
    if (!sheet || sheet.isSheetHidden()) return;
    this.workbook.setActiveSheet(sheet);
    const { endRow, endColumn, startRow, startColumn, top, left } = view;
    if (endRow >= sheet.getMaxRows() || endColumn >= sheet.getMaxColumns()) return;
    sheet
      .getRange(
        startRow,
        startColumn,
        endRow - startRow + 1,
        endColumn - startColumn + 1
      )
      .activate();
    sheet.scrollToCell(top, left);
  }

  /** Tells how far the sheet was scrolled and zoomed, now and later. */
  followView(
    tell: (at: { x: number; y: number; zoom: number }) => void
  ): () => void {
    const listener = () => {
      const sheet = this.workbook.getActiveSheet();
      const at = sheet.getScrollState();
      // Only an empty sheet needs this, and its rows and columns are alike.
      tell({
        x: at.sheetViewStartColumn * SHEET_SHAPE.defaultWidth + at.offsetX,
        y: at.sheetViewStartRow * SHEET_SHAPE.rowHeight + at.offsetY,
        zoom: sheet.getZoom()
      });
    };
    listener();
    this.viewListeners.add(listener);
    return () => void this.viewListeners.delete(listener);
  }
  private viewListeners = new Set<() => void>();

  /** Writes text into a cell as if somebody had typed it. */
  enter(row: number, column: number, text: string): void {
    const workbook = this.workbook.getWorkbook();
    const sheet = workbook.getActiveSheet();
    const typed = text.startsWith('=') && text.length > 1
      ? { f: text, v: null }
      : { v: text };
    const cell = this.univer
      .__getInjector()
      .get(SheetInterceptorService)
      .onWriteCell(workbook, sheet, row, column, typed);
    this.commands.syncExecuteCommand('sheet.command.set-range-values', {
      unitId: workbook.getUnitId(),
      subUnitId: sheet.getSheetId(),
      range: { startRow: row, endRow: row, startColumn: column, endColumn: column },
      value: cell
    });
  }

  /** Takes the keyboard, and goes on with a cell somebody was typing in. */
  goOn(row: number, column: number, text: string): void {
    const at = this.workbook.getActiveRange();
    if (at?.getRow() !== row || at.getColumn() !== column)
      this.workbook.getActiveSheet().getRange(row, column).activate();
    document.getElementById(CELL_EDITOR)?.focus({ preventScroll: true });
    if (!text) return;
    this.workbook.startEditing();
    // This types, so what the editor does while somebody types happens too.
    document.execCommand('insertText', false, text);
  }

  // Reading ---------------------------------------------------------------

  get workbook() {
    return this.api.getActiveWorkbook()!;
  }

  /** The editor's own copy; read it, never change it. */
  get live(): Snapshot {
    return this.workbook.getWorkbook().getSnapshot() as unknown as Snapshot;
  }

  get report() {
    return this.doc.report;
  }

  get differences(): Difference[] {
    return this.doc.differences;
  }

  /** Whether results were already compared with Excel's */
  get checked(): boolean {
    return this.doc.checked;
  }

  get original(): Uint8Array | null {
    return this.options.original();
  }

  get operations(): StructuralOp[] {
    return this.ops;
  }

  set operations(ops: StructuralOp[]) {
    this.ops = ops;
  }

  /** Everything needed to open this workbook again as it is now. */
  save(): WorkbookDoc {
    if (this.last) return this.last;
    const snapshot = this.workbook.save() as unknown as Snapshot;
    removeChartPictures(snapshot);
    for (const sheet of Object.values(snapshot.sheets))
      delete sheet.gridlinesColor;
    return {
      ...this.doc,
      snapshot,
      ops: this.ops,
      activeSheet: this.workbook.getActiveSheet().getSheetId()
    };
  }

  writeInput(original: Uint8Array | null): WriteInput {
    const { snapshot, ops } = this.save();
    return { original, snapshot, ops, customFunctions: functionNames };
  }

  sheets(): { id: string; name: string; hidden: boolean }[] {
    const { sheetOrder, sheets } = this.live;
    return sheetOrder.map((id) => ({
      id,
      name: sheets[id]!.name,
      hidden: sheets[id]!.hidden === 1
    }));
  }

  selection(): { sheetId: string; range: Range; name: string } | null {
    const range = this.workbook.getActiveRange();
    if (!range) return null;
    const r = range.getRange() as Range;
    const plain = {
      startRow: r.startRow,
      endRow: r.endRow,
      startColumn: r.startColumn,
      endColumn: r.endColumn
    };
    const sheet = this.workbook.getActiveSheet();
    return {
      sheetId: sheet.getSheetId(),
      range: plain,
      name: `${quoteSheet(sheet.getSheetName())}!${rangeName(plain)}`
    };
  }

  // Moving around -----------------------------------------------------------

  goTo(sheetId: string, range?: Range | { row: number; column: number }): void {
    const sheet = this.workbook.getSheetBySheetId(sheetId);
    if (!sheet) return;
    if (this.live.sheets[sheetId]?.hidden) {
      this.options.onNotice(
        `“${sheet.getSheetName()}” is hidden. Show it from the list of sheets first.`
      );
      return;
    }
    this.workbook.setActiveSheet(sheet);
    if (!range) return;
    const target =
      'row' in range
        ? sheet.getRange(range.row, range.column)
        : sheet.getRange(
            range.startRow,
            range.startColumn,
            range.endRow - range.startRow + 1,
            range.endColumn - range.startColumn + 1
          );
    this.workbook.setActiveRange(target);
    const { startRow, startColumn } = target.getRange();
    sheet.scrollToCell(Math.max(0, startRow - 4), Math.max(0, startColumn - 2));
  }

  run(command: string, params?: object): Promise<boolean> {
    return this.api
      .executeCommand(command, params)
      .then(Boolean)
      .catch(() => false);
  }

  /** Adds or removes rows or columns the way the menus do. */
  changeRows(op: StructuralOp): Promise<boolean> {
    // Univer moves merged cells only on the sheet that's open.
    this.workbook.setActiveSheet(op.sheet);
    const sheet = this.live.sheets[op.sheet]!;
    const row = op.axis === 'row';
    const last = op.at + op.count - 1;
    const range = {
      startRow: row ? op.at : 0,
      endRow: row ? last : sheet.rowCount - 1,
      startColumn: row ? 0 : op.at,
      endColumn: row ? sheet.columnCount - 1 : last
    };
    return this.run(
      op.type === 'insert'
        ? `sheet.command.insert-${row ? 'row' : 'col'}`
        : `sheet.command.remove-${row ? 'row' : 'col'}`,
      {
        unitId: this.workbook.getId(),
        subUnitId: op.sheet,
        range,
        ranges: [range],
        // Before the range: up for rows, left for columns
        direction: row ? 0 : 3
      }
    );
  }

  undo = () => this.run('univer.command.undo');
  redo = () => this.run('univer.command.redo');

  setDark(dark: boolean): void {
    this.options.dark = dark;
    paper.colors = config.colors[dark ? 'dark' : 'light'];
    this.univer
      .__getInjector()
      .get(ThemeService)
      .setTheme(editorTheme(dark));
    this.api.toggleDarkMode(dark);
    this.internally(() => {
      // Not the command, which people would find among the steps to undo
      for (const sheet of this.workbook.getSheets())
        this.commands.syncExecuteCommand('sheet.mutation.set-gridlines-color', {
          unitId: this.workbook.getId(),
          subUnitId: sheet.getSheetId(),
          color: paper.colors.line
        });
    });
  }

  /** Runs changes that are ours and not the person's. */
  private internally(change: () => void): void {
    const before = this.loading;
    this.loading = true;
    try {
      change();
    } finally {
      this.loading = before;
    }
  }

  setReadOnly(readOnly: boolean): void {
    this.options.readOnly = readOnly;
    this.options.container.toggleAttribute('data-read-only', readOnly);
    this.workbook.setEditable(!readOnly);
  }

  /** Nothing in the right-click menu works while somebody else edits. */
  private stopMenu = (event: PointerEvent) => {
    if (this.options.readOnly && (event.button === 2 || event.ctrlKey))
      event.stopPropagation();
  };

  // Guards ------------------------------------------------------------------

  private stop(message: string): never {
    this.options.onNotice(message);
    throw new CanceledError();
  }

  private before(info: Readonly<ICommandInfo>, o?: IExecutionOptions): void {
    const options = o as Options | undefined;
    if (this.disposed) return;
    const params = (info.params ?? {}) as Params;
    if (options?.applyFormulaCalculationResult) {
      this.beforeResults(params);
      return;
    }
    if (this.loading || options?.fromFormula || options?.fromSync) return;
    if (info.id === 'univer.command.undo' || info.id === 'univer.command.redo')
{
      this.guardHistory(info.id.endsWith('undo'));
      this.guard.moving(info.id.endsWith('undo') ? 'undo' : 'redo');
    }
    if (info.type === CommandType.COMMAND) this.guardCommand(info.id, params);
    if (info.type === CommandType.MUTATION) {
      this.guardMutation(info.id, params);
      this.guard.note(info);
      if (info.id === 'sheet.mutation.add-table')
        this.guard.nameTable(params as { tableId?: string; name?: string });
    }
  }

  private guardCommand(id: string, params: Params): void {
    const sheetId =
      params.subUnitId ?? this.workbook.getActiveSheet().getSheetId();
    const op = this.structuralCommand(id, params, sheetId);
    if (op) this.guardStructure(op);
    else if (id === 'sheet.command.add-table') {
      const reason = this.guard.whyNot(id, sheetId, params.range ? [params.range] : []);
      if (reason) this.stop(reason);
    } else if (EDITS.test(id)) {
      const ranges = [
        ...(params.ranges ?? []),
        ...(params.range ? [params.range] : []),
        ...(params.fromRange ? [params.fromRange] : []),
        ...(params.toRange ? [params.toRange] : [])
      ];
      if (!ranges.length) ranges.push(...this.selected());
      const reason = this.guard.whyNot(id, sheetId, ranges);
      if (reason) this.stop(reason);
      for (const range of ranges)
        if (range && Number.isFinite(range.startRow))
          this.guardRange(sheetId, range);
    }
  }

  private selected(): Range[] {
    return (
      this.workbook
        .getActiveSheet()
        .getSelection()
        ?.getActiveRangeList()
        .map((r) => r.getRange() as Range) ?? []
    );
  }

  private structuralCommand(
    id: string,
    params: Params,
    sheet: string
  ): StructuralOp | { type: 'removeSheet'; sheet: string } | null {
    if (id === 'sheet.command.remove-sheet')
      return { type: 'removeSheet', sheet };
    const range = params.range ?? params.ranges?.[0];
    const mutation = {
      'sheet.command.insert-row': 'sheet.mutation.insert-row',
      'sheet.command.insert-col': 'sheet.mutation.insert-col',
      'sheet.command.insert-row-by-range': 'sheet.mutation.insert-row',
      'sheet.command.insert-col-by-range': 'sheet.mutation.insert-col',
      'sheet.command.remove-row': 'sheet.mutation.remove-rows',
      'sheet.command.remove-col': 'sheet.mutation.remove-col',
      'sheet.command.remove-row-by-range': 'sheet.mutation.remove-rows',
      'sheet.command.remove-col-by-range': 'sheet.mutation.remove-col',
      'sheet.command.move-rows': 'sheet.mutation.move-rows',
      'sheet.command.move-cols': 'sheet.mutation.move-columns'
    }[id];
    if (!mutation) return null;
    const source = params.fromRange ?? range ?? this.selection()?.range;
    if (!source) return null;
    return opFromMutation(mutation, {
      subUnitId: sheet,
      range: source,
      sourceRange: source,
      targetRange: params.toRange ?? source
    });
  }

  private guardStructure(
    op: StructuralOp | { type: 'removeSheet'; sheet: string }
  ): void {
    const { sheets } = this.live;
    const reason = blockedReason(
      op,
      this.pivots(),
      this.tables(),
      sheets[op.sheet]?.name ?? ''
    );
    if (reason) this.stop(reason);
    const stamp = this.stamps.find(
      (s) => s.stampedAt && s.sheetId === op.sheet
    );
    if (!stamp) return;
    if (op.type === 'removeSheet')
      this.stop('This sheet has a stamped range. Remove the stamp first.');
    if (cuts(stamp.range, op)) this.stop(lockedMessage(stamp));
  }

  private guardRange(sheetId: string, range: Range): void {
    const pivot = this.pivots().find(
      (p) => p.sheetId === sheetId && intersects(p.range, range)
    );
    if (pivot)
      this.stop(
        `These cells belong to the pivot table “${pivot.name}”, which stays in the file but can’t be changed here.`
      );
    const stamp = lockedBy(this.stamps, sheetId, range);
    if (stamp) this.stop(lockedMessage(stamp));
  }

  /** The last check, for changes that don't come from a known command. */
  private guardMutation(id: string, params: Params): void {
    if (id === 'sheet.mutation.set-range-values' && params.cellValue) {
      for (const { row, column } of matrixCells(params.cellValue)) {
        const cell = params.cellValue[row]![column];
        if (cell?.s) withoutTableLook(cell);
      }
      if (!this.hasLocks(params.subUnitId!)) return;
        for (const { row, column } of matrixCells(params.cellValue)) {
        const cell = {
          startRow: row,
          endRow: row,
          startColumn: column,
          endColumn: column
        };
        this.guardRange(params.subUnitId!, cell);
      }
    }
    if (
      id === 'sheet.mutation.set-drawing-apply' &&
      (params as { type?: number }).type === 1 &&
      JSON.stringify(params.op ?? '').includes(CHART_PREFIX)
    )
      this.stop('Charts stay in the file and can’t be changed here.');
  }

  private hasLocks(sheetId: string): boolean {
    return (
      this.pivots().some((p) => p.sheetId === sheetId) ||
      this.stamps.some((s) => s.stampedAt && s.sheetId === sheetId)
    );
  }

  /** Undo and redo replay mutations, so check them before the first one. */
  private guardHistory(undo: boolean): void {
    const history = this.univer.__getInjector().get(IUndoRedoService);
    const item = undo
      ? history.pitchTopUndoElement()
      : history.pitchTopRedoElement();
    const list = undo ? item?.undoMutations : item?.redoMutations;
    for (const { id, params } of list ?? [])
      this.guardMutation(id, (params ?? {}) as Params);
  }

  private pivots() {
    return (this.doc.report?.pivots ?? []).flatMap((pivot) => {
      const moved = moveBy(pivot.range, pivot.sheetId, this.ops);
      const sourceId = this.doc.report!.sheets.find(
        (s) => s.name.toLowerCase() === pivot.source?.sheet?.toLowerCase()
      )?.id;
      const source =
        pivot.source?.range && sourceId
          ? moveBy(pivot.source.range, sourceId, this.ops)
          : pivot.source?.range;
      return moved
        ? [
            {
              ...pivot,
              range: moved,
              source: pivot.source && {
                ...pivot.source,
                sheet: sourceId
                  ? this.live.sheets[sourceId]?.name
                  : pivot.source.sheet,
                range: source ?? undefined
              }
            }
          ]
        : [];
    });
  }

  private tables() {
    const manager = this.univer.__getInjector().get(TableManager);
    return manager.getTableList(this.workbook.getId()).map(({ id, subUnitId }) => {
      const table = manager.getTable(this.workbook.getId(), id)!;
      return {
        id,
        name: table.getDisplayName(),
        sheetId: subUnitId,
        range: table.getRange() as Range,
        header: table.isShowHeader(),
        totals: table.isShowFooter(),
        columns: table.getTableInfo().columns as Tables['tables'][number]['columns']
      };
    });
  }

  // Following changes ---------------------------------------------------------

  /** The selected cell, when it takes its value from a list */
  private listCell = '';

  private followSelection(): void {
    const sheet = this.workbook.getActiveSheet();
    const range = sheet.getActiveRange();
    const cell = range && sheet.getRange(range.getRow(), range.getColumn());
    const type = cell?.getDataValidation()?.rule.type;
    const next =
      type === 'list' || type === 'listMultiple'
        ? `${sheet.getSheetId()}:${range!.getRow()}:${range!.getColumn()}`
        : '';
    if (next === this.listCell) return;
    this.listCell = next;
    sheet.refreshCanvas();
  }

  private after(info: Readonly<ICommandInfo>, o?: IExecutionOptions): void {
    if (!this.loading && info.id === 'sheet.operation.set-selections')
      this.followSelection();
    if (info.id === SCROLLED || info.id === ZOOMED)
      for (const listener of this.viewListeners) listener();
    if (
      info.id === 'sheet.operation.set-cell-edit-visible' &&
      (info.params as { visible?: boolean }).visible
    )
      this.options.onEditing?.();
    if (this.disposed || info.type !== CommandType.MUTATION) return;
    if (LAYS_OUT.test(info.id)) this.tableStyles.forget();
    const options = o as Options | undefined;
    if (
      this.checking &&
      this.isCalculating &&
      info.id === 'formula.mutation.set-formula-calculation-notification'
    ) {
      const { functionsExecutedState: state } = info.params as {
        functionsExecutedState?: FormulaExecutedStateType;
      };
      if (state === FormulaExecutedStateType.STOP_EXECUTION)
        this.interrupted = true;
      else if (state !== undefined && state !== FormulaExecutedStateType.INITIAL)
        // Something else needed a result in between, so this starts over.
        if (this.interrupted) this.startCheck();
        else this.finishCheck();
    }
    if (this.loading) return;
    if (options?.applyFormulaCalculationResult) {
      this.changed();
      return;
    }
    if (options?.fromFormula || VIEW_ONLY.test(info.id)) return;
    if (options?.fromSync) return;
    this.guard.follow(info);
    const op = opFromMutation(info.id, info.params);
    if (op) {
      this.ops = addOp(this.ops, op);
      this.setStamps(moveStamps(this.stamps, op));
    }
    if (!this.doc.checked) this.noteEdit(info, op);
    this.edits++;
    this.options.onChange();
    this.changed();
  }

  /** Cells edited before the check was done; what they feed gets new results. */
  private early: { sheetId: string; row: number; column: number }[] = [];

  private noteEdit(info: Readonly<ICommandInfo>, op: StructuralOp | null): void {
    if (op)
      this.early = this.early.flatMap((cell) => {
        if (cell.sheetId !== op.sheet) return [cell];
        const at = mapIndex(cell[op.axis], op);
        return at === null ? [] : [{ ...cell, [op.axis]: at }];
      });
    if (info.id !== 'sheet.mutation.set-range-values') return;
    const { subUnitId, cellValue } = info.params as Params;
    if (subUnitId && cellValue)
      for (const cell of matrixCells(cellValue))
        this.early.push({ sheetId: subUnitId, ...cell });
  }

  /** Stamps and chart pictures follow the cells a moment later. */
  private changed(): void {
    clearTimeout(this.stampTimer);
    this.stampTimer = setTimeout(() => {
      if (this.disposed) return;
      this.updateStamps();
      this.chartVersion++;
      for (const listener of this.chartListeners) listener();
      this.options.onUpdate();
    }, 150);
  }

  // Charts ------------------------------------------------------------------

  readonly charts = {
    subscribe: (listener: () => void) => {
      this.chartListeners.add(listener);
      return () => void this.chartListeners.delete(listener);
    },
    version: () => this.chartVersion,
    find: (id: string) => this.doc.report?.charts.find((c) => c.id === id),
    series: (id: string): ChartSeries[] => {
      const chart = this.doc.report?.charts.find((c) => c.id === id);
      return chart
        ? currentSeries(chart, this.live, this.doc.report!, this.ops)
        : [];
    }
  };

  // Comparing with Excel --------------------------------------------------------

  private checkInput: CheckInput | null = null;
  private interrupted = false;
  private isCalculating = false;
  private checkTimer: ReturnType<typeof setTimeout> | undefined;

  /**
   * Calculates everything in the background and compares it with the values
   * Excel saved. Excel's stay in the sheet; only TODAY and friends are updated.
   */
  async compare(): Promise<void> {
    if (this.doc.checked || this.checking) return;
    if (!this.doc.report?.sheets.some((sheet) => sheet.formulas)) {
      this.doc = { ...this.doc, checked: true };
      return;
    }
    const input = await new Promise<CheckInput>((resolve) => {
      this.checking = resolve;
      this.startCheck();
    });
    if (this.disposed) return;
    if (this.early.length)
      input.isEdited = dependencyCheck(this.withNames(), this.early);
    const { differences, volatile } = differencesIn(input, functionNames);
    this.early = [];
    this.doc = { ...this.doc, differences, checked: true };
    this.applyValues(volatile);
    // The formula worker keeps its own copy, which gets Excel's values back.
    this.applyValues(keepSaved(input, differences));
    this.options.onUpdate();
  }

  private startCheck(): void {
    this.checkInput = { snapshot: this.live, results: {} };
    this.interrupted = false;
    this.isCalculating = false;
    clearTimeout(this.checkTimer);
    this.checkTimer = setTimeout(() => {
      if (this.disposed || !this.checking) return;
      this.isCalculating = true;
      this.api.getFormula().executeCalculation();
    }, 200);
  }

  private beforeResults(params: Params): void {
    // Results sometimes bring a number format along. Cells that already had a
    // result keep the format they have.
    const { cellData } = this.live.sheets[params.subUnitId!] ?? {};
    for (const { row, column } of matrixCells(params.cellValue ?? {})) {
      const cell = params.cellValue![row]![column];
      if (cell?.s !== undefined && cellData?.[row]?.[column]) delete cell.s;
    }
    if (!this.checking || !this.checkInput || !params.cellValue) return;
    const target = (this.checkInput.results[params.subUnitId!] ??= {});
    for (const [r, row] of Object.entries(params.cellValue)) {
      target[Number(r)] = { ...target[Number(r)], ...row };
      delete params.cellValue[Number(r)];
    }
  }

  private finishCheck(): void {
    const done = this.checking;
    this.checking = null;
    if (done && this.checkInput) done(this.checkInput);
    this.checkInput = null;
  }

  private applyValues(
    values: Record<string, Record<number, Record<number, Cell>>>
  ): void {
    for (const [subUnitId, cellValue] of Object.entries(values))
      this.commands.syncExecuteCommand(
        'sheet.mutation.set-range-values',
        { unitId: this.workbook.getId(), subUnitId, cellValue },
        { onlyLocal: true, fromFormula: true }
      );
  }

  // Stamps --------------------------------------------------------------------

  get stamps(): Stamp[] {
    return this.doc.stamps;
  }

  stampState(id: string): StampState {
    return this.stampStates.get(id) ?? 'waiting';
  }

  setStamps(stamps: Stamp[]): void {
    this.doc = { ...this.doc, stamps };
  }

  /** Changes stamps because somebody asked for, gave, or removed one. */
  editStamps(stamps: Stamp[]): void {
    this.setStamps(stamps);
    this.updateStamps();
    this.options.onUpdate();
  }

  /** Paints the canvas again when only something drawn over it changed. */
  private redraw(): void {
    this.univer
      .__getInjector()
      .get(IRenderManagerService)
      .getRenderUnitById(this.workbook.getId())
      ?.mainComponent?.makeForceDirty();
  }

  fingerprint(sheetId: string, range: Range): string {
    return fingerprint(this.withNames(), sheetId, range);
  }

  /** The live copy plus names and tables, which it doesn't hold itself. */
  private withNames(): Snapshot {
    const names: Record<string, DefinedName> = {};
    for (const name of this.workbook.getDefinedNames())
      names[`${name.getLocalSheetId() ?? ''}|${name.getName()}`] = {
        id: name.getName(),
        name: name.getName(),
        localSheetId: name.getLocalSheetId(),
        formulaOrRefString: name.getFormulaOrRefString()
      };
    const tables: Record<string, Tables> = {};
    for (const table of this.tables())
      (tables[table.sheetId] ??= { tables: [], tableFilteredOutRows: [] }).tables.push(
        {
          id: table.id,
          name: table.name,
          range: table.range,
          options: { showHeader: table.header, showFooter: table.totals },
          columns: table.columns
        }
      );
    return {
      ...this.live,
      resources: [
        { name: RESOURCE.names, data: JSON.stringify(names) },
        { name: RESOURCE.tables, data: JSON.stringify(tables) }
      ]
    };
  }

  /** The same with filters and rules, for checking what Excel allows. */
  private withParts(): Snapshot {
    const filters: Record<string, Filter> = {};
    const validations: Record<string, DvRule[]> = {};
    const formats: Record<string, CfRule[]> = {};
    for (const sheet of this.workbook.getSheets()) {
      const id = sheet.getSheetId();
      const ref = sheet.getFilter()?.getRange().getRange() as Range | undefined;
      if (ref) filters[id] = { ref };
      validations[id] = sheet.getDataValidations().map((v) => v.rule as DvRule);
      formats[id] = sheet.getConditionalFormattingRules() as unknown as CfRule[];
    }
    const snapshot = this.withNames();
    return {
      ...snapshot,
      resources: [
        ...snapshot.resources!,
        { name: RESOURCE.filters, data: JSON.stringify(filters) },
        { name: RESOURCE.validation, data: JSON.stringify(validations) },
        { name: RESOURCE.conditionalFormats, data: JSON.stringify(formats) }
      ]
    };
  }

  private updateStamps(): void {
    const states = new Map<string, StampState>();
    if (this.stamps.length) {
      const snapshot = this.withNames();
      for (const stamp of this.stamps)
        states.set(
          stamp.id,
          !stamp.stampedAt
            ? 'waiting'
            : fingerprint(snapshot, stamp.sheetId, stamp.range) ===
                stamp.fingerprint
              ? 'valid'
              : 'outdated'
        );
    }
    const key = (m: Map<string, StampState>) =>
      this.stamps
        .filter((s) => m.get(s.id) === 'valid')
        .map((s) => `${s.sheetId}:${rangeName(s.range)}`)
        .join();
    const before = key(this.stampStates);
    this.stampStates = states;
    this.redraw();
    if (key(states) === before && !this.loading) return;
    this.worker.postMessage({
      quadrille: 'stamps',
      valid: this.stamps
        .filter((s) => states.get(s.id) === 'valid')
        .map(({ sheetId, range }) => ({ sheetId, range }))
    } satisfies StampFacts);
    if (key(states) !== before) this.recalculate('STAMPED');
  }

  /** Calculates every formula that uses a function again. */
  private recalculate(name: string): void {
    const unitId = this.workbook.getId();
    const dirtyRanges: { unitId: string; sheetId: string; range: Range }[] = [];
    for (const [sheetId, sheet] of Object.entries(this.live.sheets))
      for (const [r, row] of Object.entries(sheet.cellData))
        for (const [c, cell] of Object.entries(row))
          if (cell?.f?.toUpperCase().includes(`${name}(`))
            dirtyRanges.push({
              unitId,
              sheetId,
              range: {
                startRow: Number(r),
                endRow: Number(r),
                startColumn: Number(c),
                endColumn: Number(c)
              }
            });
    if (dirtyRanges.length)
      this.commands.syncExecuteCommand(
        SetTriggerFormulaCalculationStartMutation.id,
        { dirtyRanges },
        { onlyLocal: true }
      );
  }

  // Putting changes back ----------------------------------------------------------

  /** Undoes 1 line of the list of changes. */
  async revert(change: Change): Promise<void> {
    const result = await revertChange(this, change);
    const reason =
      typeof result === 'string' ? result : result && this.guard.why(result.snapshot);
    if (reason) this.options.onNotice(reason);
    else if (result && typeof result !== 'string') {
      this.replace(result);
      this.edits++;
      this.options.onChange();
    }
  }

  /** What a cell says, for lists beside the sheet. */
  describe(sheetId: string, row: number, column: number): string {
    const sheet = this.live.sheets[sheetId];
    const cell = sheet?.cellData[row]?.[column];
    const formula =
      sheet && cell?.si && !cell.f
        ? cellFormula(cell, row, column, sharedMasters(sheet))
        : cell?.f;
    return formula ? showFormula(formula) : showValue(plainValue(cell));
  }

}

type Arrays = Record<
  string,
  { row: number; column: number; range: Range; cells: Cell[][] }[]
>;

const lockedMessage = (stamp: Stamp) =>
  `${rangeName(stamp.range)} is stamped by ${stamp.stampedBy} and locked. Remove the stamp to change it.`;

/** Whether a row or column change would alter the stamped cells themselves. */
function cuts(range: Range, op: StructuralOp): boolean {
  const start = op.axis === 'row' ? range.startRow : range.startColumn;
  const end = op.axis === 'row' ? range.endRow : range.endColumn;
  if (op.type === 'insert') return op.at > start && op.at <= end;
  const hit = op.at <= end && op.at + op.count - 1 >= start;
  return hit || (op.type === 'move' && op.to! > start && op.to! <= end);
}

function moveBy(
  range: Range,
  sheetId: string,
  ops: StructuralOp[]
): Range | null {
  let now: Range | null = range;
  for (const op of ops) if (now && op.sheet === sheetId) now = mapRange(now, op);
  return now;
}

function* matrixCells(matrix: NonNullable<Params['cellValue']>) {
  for (const [r, row] of Object.entries(matrix))
    for (const c of Object.keys(row ?? {}))
      yield { row: Number(r), column: Number(c) };
}

/** Excel's own values for cells whose result differs here. */
function keepSaved(input: CheckInput, differences: Difference[]) {
  const values: Record<string, Record<number, Record<number, Cell>>> = {};
  for (const { sheetId, row, column } of differences) {
    const cell = input.snapshot.sheets[sheetId]?.cellData[row]?.[column];
    if (cell)
      ((values[sheetId] ??= {})[row] ??= {})[column] = { v: cell.v, t: cell.t };
  }
  return values;
}

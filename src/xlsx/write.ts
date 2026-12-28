import { blankPackage } from './blank';
import {
  cellFormula,
  cellLink,
  cellRuns,
  cellStyle,
  filteredRows,
  plainValue,
  runsKey,
  sameFormula,
  samePlain,
  sharedMasters,
} from './cells';
import { dayOf, showFormula, showValue } from './display';
import {
  allowedSheetName,
  MAX_COLUMN_WIDTH,
  MAX_LINK,
  MAX_ROW_HEIGHT,
  MAX_TEXT,
  nameProblem,
  sheetNameProblem,
  validationProblem
} from './excel-rules';
import { formulaProblem } from './formula-check';
import { canSpill, functionNames, storedFormula } from './functions-out';
import { anchorBox, EMU, pixelsToPoints, pixelsToWidth } from './geometry';
import { OfficePackage, type SheetPart } from './package';
import {
  cellName,
  columnName,
  intersects,
  parseCell,
  parseRange,
  parseSqref,
  quoteSheet,
  rangeName,
  refRange,
  renameSheetInFormula,
  tokenize,
  type Range,
  type StructuralOp
} from './refs';
import { safeUrl } from './links';
import { chosenValues, drawingEntries, isOn, readWorkbook } from './read';
import { cfRuleXml, dvRuleXml, rangesKey, readCfRule } from './rules';
import {
  attribute,
  innerElement,
  setAttribute,
  type SheetData
} from './sheet-data';
import {
  describeStyleChange,
  fontXml,
  readThemeColors,
  StyleTable,
  StyleWriter,
  styleKey
} from './styles';
import { NO_TABLE_STYLE, tableFlags, tableLooksOf, writtenStyle } from './table-styles';
import { mapNoteShapes, unshare, WorkbookStructure } from './structure';
import {
  RESOURCE,
  type Anchor,
  type Cell,
  type CellStyle,
  type CfRule,
  type Change,
  type DefinedName,
  type Drawing,
  type Drawings,
  type DvRule,
  type Filter,
  type Note,
  type Notes,
  readResource,
  type Sheet,
  type Snapshot,
  type Table,
  type TableFilter,
  type Tables,
  writeResource
} from './types';
import { decodeXml, encodeAttr, encodeText, type XmlNode, xml } from './xml';
import { Zip } from './zip';

export type WriteInput = {
  /** The file that was opened; null for a workbook made here */
  original: Uint8Array | null;
  snapshot: Snapshot;
  /** Rows and columns added, removed, or moved since the file was opened */
  ops: StructuralOp[];
  /** Functions that exist only in this app, such as TIERPRICE */
  customFunctions?: readonly string[];
  /** Where array formulas currently spill to, by sheet and cell name */
  spills?: Record<string, Record<string, Range>>;
};

export type WriteResult = {
  bytes: Uint8Array;
  changes: Change[];
  /** Cells whose formula runs only here; the file gets the last value. */
  valuesOnly: number;
  /** Results updated because something they depend on was edited */
  recalculated: number;
};

/** Order of elements in a worksheet; Excel repairs files that break it. */
const ORDER =
  'sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects controls webPublishItems tableParts extLst'.split(
    ' '
  );

function place(root: XmlNode, node: XmlNode): XmlNode {
  const rank = ORDER.indexOf(node.local);
  const next = root.elements().find((n) => ORDER.indexOf(n.local) > rank);
  return root.insert(
    next ? root.children.indexOf(next) : root.children.length,
    node
  );
}

/** The editor keeps only the second one for images that aren't turned. */
type Placement = { from: Anchor; to: Anchor };

const placeOf = (image: Drawing): Placement =>
  image.sheetTransform ?? image.axisAlignSheetTransform!;

/** Writes a workbook's changes into the file it came from. */
export function writeWorkbook(input: WriteInput): WriteResult {
  const zip = input.original ? Zip.open(input.original) : blankPackage();
  return new Writer(input, new OfficePackage(zip)).run();
}

class Writer {
  private changes: Change[] = [];
  private structure: WorkbookStructure;
  private styles!: StyleTable;
  private styleWriter!: StyleWriter;
  private base!: Snapshot;
  private formulasChanged = false;
  private wrote = false;
  private valuesOnly = 0;
  private recalculated = 0;
  private custom: Set<string>;
  private edited: { sheet: string; row: number; column: number }[] = [];
  private stale: {
    sheet: SheetPart;
    row: number;
    column: number;
    cell: Cell;
    formula: string;
  }[] = [];

  constructor(
    private input: WriteInput,
    private pack: OfficePackage
  ) {
    this.structure = new WorkbookStructure(pack, new Map());
    for (const sheet of this.structure.sheets)
      this.structure.ids.set(sheet.part, sheet.id);
    this.custom = new Set(
      (input.customFunctions ?? []).map((n) => n.toUpperCase())
    );
  }

  run(): WriteResult {
    this.input = { ...this.input, snapshot: this.withAllowedNames() };
    const { snapshot, ops, original } = this.input;
    const isNew = !original;
    const had = new Set(this.structure.sheets.map((s) => s.id));
    const structural = ops.filter((op) => had.has(op.sheet));
    structural.forEach((op, i) => {
      const name = this.structure.sheets.find((s) => s.id === op.sheet)?.name;
      this.structure.apply(op);
      if (name !== undefined) this.noteOp(op, i, name);
    });
    this.syncSheets(isNew);
    this.structure.flush();

    this.base = readWorkbook(this.pack, {
      name: snapshot.name,
      ids: this.structure.ids
    }).snapshot;
    const workbook = this.pack.workbookPart;
    const rels = this.pack.rels(workbook);
    const stylesPart = rels.find((r) => r.type === 'styles')!.target;
    const themePart = rels.find((r) => r.type === 'theme')?.target;
    this.styles = new StyleTable(
      this.pack.doc(stylesPart).root,
      readThemeColors(
        themePart && this.pack.has(themePart)
          ? this.pack.doc(themePart).root
          : undefined
      )
    );
    this.styleWriter = new StyleWriter(
      this.pack.doc(stylesPart),
      this.styles
    );

    for (const sheet of this.structure.sheets) this.syncSheet(sheet, isNew);
    this.syncResults();
    for (const sheet of this.structure.sheets) this.syncTableHeadings(sheet);
    this.syncNames();
    this.syncOrder(isNew);
    this.structure.flush();

    const changed =
      this.wrote || structural.length > 0 || this.structure.formulasChanged;
    if (!changed && original)
      return {
        bytes: original,
        changes: this.changes,
        valuesOnly: this.valuesOnly,
        recalculated: 0
      };
    this.finish();
    return {
      bytes: this.pack.save(),
      changes: this.changes,
      valuesOnly: this.valuesOnly,
      recalculated: this.recalculated
    };
  }

  /**
   * The editor stops sheet names that Excel doesn't take. If 1 gets here all
   * the same, it's changed in the file, and so are the formulas that use it.
   */
  private withAllowedNames(): Snapshot {
    const { snapshot } = this.input;
    const before = new Map(this.structure.sheets.map((s) => [s.id, s.name]));
    const names: string[] = [];
    const renamed: [from: string, to: string, id: string][] = [];
    for (const id of snapshot.sheetOrder) {
      const name = snapshot.sheets[id]?.name;
      if (name === undefined) continue;
      const next =
        before.get(id) === name || !sheetNameProblem(name, names)
          ? name
          : allowedSheetName(name, [
              ...names,
              ...snapshot.sheetOrder.map((o) => snapshot.sheets[o]?.name ?? '')
            ]);
      if (next !== name) renamed.push([name, next, id]);
      names.push(next);
    }
    if (!renamed.length) return snapshot;
    const map = (formula: string) =>
      renamed.reduce((f, [from, to]) => renameSheetInFormula(f, from, to), formula);
    const sheets = Object.fromEntries(
      Object.entries(snapshot.sheets).map(([id, sheet]) => {
        const cellData: Sheet['cellData'] = {};
        for (const [r, row] of Object.entries(sheet.cellData))
          cellData[Number(r)] = Object.fromEntries(
            Object.entries(row).map(([c, cell]) => [
              c,
              cell?.f ? { ...cell, f: map(cell.f) } : cell
            ])
          );
        const name = renamed.find(([, , sheetId]) => sheetId === id)?.[1];
        return [id, { ...sheet, cellData, name: name ?? sheet.name }];
      })
    );
    const out: Snapshot = { ...snapshot, sheets };
    const defined = readResource<DefinedName>(snapshot, RESOURCE.names);
    writeResource(
      out,
      RESOURCE.names,
      Object.fromEntries(
        Object.entries(defined).map(([id, name]) => [
          id,
          { ...name, formulaOrRefString: map(name.formulaOrRefString ?? '') }
        ])
      )
    );
    return out;
  }

  /** Notes something that was left out of the file, and why. */
  private leftOut(
    sheetId: string,
    kind: Change['kind'],
    ref: string,
    what: string,
    why: string
  ): void {
    this.add({
      sheetId,
      sheetName: this.input.snapshot.sheets[sheetId]?.name ?? 'Workbook',
      ref,
      kind,
      before: what,
      after: `Left out of the file: ${why}`
    });
  }

  private add(change: Omit<Change, 'id'>): void {
    this.changes.push({ id: String(this.changes.length + 1), ...change });
  }

  private noteOp(op: StructuralOp, index: number, sheetName: string): void {
    const one = op.axis === 'row' ? 'Row' : 'Column';
    const label = (at: number) =>
      op.axis === 'row' ? String(at + 1) : columnName(at);
    const span =
      op.count === 1
        ? `${one} ${label(op.at)}`
        : `${one}s ${label(op.at)} to ${label(op.at + op.count - 1)}`;
    this.add({
      sheetId: op.sheet,
      sheetName,
      ref:
        op.axis === 'row'
          ? cellName(op.type === 'move' ? (op.to ?? op.at) : op.at, 0)
          : cellName(0, op.type === 'move' ? (op.to ?? op.at) : op.at),
      kind: 'structure',
      before: op.type === 'insert' ? '' : span,
      after:
        op.type === 'insert'
          ? `${span} added`
          : op.type === 'remove'
            ? 'Removed'
            : `Moved before ${label(op.to ?? op.at)}`,
      revert: { type: 'structure', index }
    });
  }

  /** Adds, removes, and renames sheets so that both sides match. */
  private syncSheets(isNew: boolean): void {
    const { snapshot } = this.input;
    for (const sheet of this.structure.sheets)
      if (!snapshot.sheets[sheet.id]) {
        this.structure.removeSheet(sheet);
        this.wrote = true;
        this.add({
          sheetId: sheet.id,
          sheetName: sheet.name,
          ref: '',
          kind: 'sheet',
          before: sheet.name,
          after: 'Sheet removed',
          revert: { type: 'restoreSheet' }
        });
      }
    const renames = this.structure.sheets.filter(
      (s) => snapshot.sheets[s.id]!.name !== s.name
    );
    // Through a free name first, so that 2 sheets can swap names.
    const swapped = renames.length > 1;
    renames.forEach((sheet, i) => {
      const name = snapshot.sheets[sheet.id]!.name;
      this.add({
        sheetId: sheet.id,
        sheetName: name,
        ref: '',
        kind: 'sheet',
        before: sheet.name,
        after: name,
        revert: { type: 'rename', name: sheet.name }
      });
      this.structure.renameSheet(sheet, swapped ? `qd rename ${i}` : name);
      this.wrote = true;
    });
    if (swapped)
      for (const { id } of renames) {
        const sheet = this.structure.sheets.find((s) => s.id === id)!;
        this.structure.renameSheet(sheet, snapshot.sheets[id]!.name);
      }
    const have = new Set(this.structure.sheets.map((s) => s.id));
    for (const id of snapshot.sheetOrder) {
      const sheet = snapshot.sheets[id];
      if (!sheet || have.has(id)) continue;
      this.structure.addSheet(id, sheet.name);
      this.wrote = true;
      if (!isNew)
        this.add({
          sheetId: id,
          sheetName: sheet.name,
          ref: '',
          kind: 'sheet',
          before: '',
          after: 'Sheet added',
          revert: { type: 'removeSheet' }
        });
    }
  }

  private syncSheet(part: SheetPart, isNew: boolean): void {
    const now = this.input.snapshot.sheets[part.id]!;
    const old = this.base.sheets[part.id]!;
    const fresh = isNew || !this.input.original;
    this.syncCells(part, old, now);
    this.syncColumns(part, old, now);
    this.syncRows(part, old, now);
    this.syncMerges(part, old, now);
    this.syncView(part, old, now, fresh);
    this.syncConditionalFormats(part);
    this.syncValidation(part);
    this.syncFilter(part, now);
    this.syncLinks(part, old, now);
    this.syncNotes(part);
    this.syncTables(part);
    this.syncImages(part, now);
    this.syncDimension(part, now);
  }

  // Cells ------------------------------------------------------------------

  private syncCells(part: SheetPart, old: Sheet, now: Sheet): void {
    const { snapshot } = this.input;
    const base = this.base;
    const oldMasters = sharedMasters(old);
    const nowMasters = sharedMasters(now);
    const data = this.structure.sheetData(part);
    const looks: { row: number; column: number; style: CellStyle; note: string }[] =
      [];
    const rows = new Set([
      ...Object.keys(old.cellData),
      ...Object.keys(now.cellData)
    ]);
    const styleOf = (
      sheet: Sheet,
      source: Snapshot,
      row: number,
      column: number,
      cell: Cell | null | undefined
    ): CellStyle | undefined => {
      const own = cellStyle(cell, source);
      if (own) return own;
      const layer = (s: string | CellStyle | null | undefined) =>
        s ? ((typeof s === 'string' ? source.styles[s] : s) ?? undefined) : undefined;
      return (
        layer(sheet.rowData?.[row]?.s) ?? layer(sheet.columnData?.[column]?.s)
      );
    };
    // Shared groups that lose a cell are written out before the first edit.
    let groups = data.rows.some((r) => r.body.includes('t="shared"'));
    const prepare = () => {
      if (groups) unshare(data);
      groups = false;
    };
    for (const key of rows) {
      const r = Number(key);
      const before = old.cellData[r] ?? {};
      const after = now.cellData[r] ?? {};
      const columns = new Set([...Object.keys(before), ...Object.keys(after)]);
      for (const name of columns) {
        const c = Number(name);
        const a = before[c];
        const b = after[c];
        if (a === b) continue;
        const styleA = styleOf(old, base, r, c, a);
        const styleB = styleOf(now, snapshot, r, c, b);
        const restyled =
          styleA !== styleB && this.lookKey(old, styleA) !== this.lookKey(old, styleB);
        const formulaA = cellFormula(a, r, c, oldMasters);
        const formulaB = cellFormula(b, r, c, nowMasters);
        const valueA = plainValue(a);
        const valueB = plainValue(b);
        const isCustom =
          formulaB !== undefined &&
          this.custom.size > 0 &&
          functionNames(formulaB).some((n) => this.custom.has(n));
        // A formula Excel can't read would make it repair the file.
        const isUnread =
          !isCustom &&
          formulaB !== undefined &&
          !sameFormula(formulaA, formulaB, now.name) &&
          !!formulaProblem(formulaB);
        const plainText = !formulaA && !formulaB;
        const changedFormula = !sameFormula(formulaA, formulaB, now.name);
        const changedValue = !samePlain(valueA, valueB);
        const changedText =
          plainText && !changedValue && runsKey(a) !== runsKey(b);
        const oldText = formulaA
          ? showFormula(formulaA)
          : showValue(valueA, styleA);
        const newText = formulaB
          ? showFormula(formulaB)
          : showValue(valueB, styleB);
        const edited = changedFormula || (plainText && changedValue);
        if (isCustom) this.valuesOnly++;
        if (isCustom && !formulaA && !changedValue) {
          // The file already holds this value.
          this.add({
            sheetId: part.id,
            sheetName: now.name,
            ref: cellName(r, c),
            kind: 'custom-function',
            before: newText,
            after: showValue(valueB, styleB)
          });
          if (!restyled) continue;
        } else if (edited || changedText) {
          prepare();
          const xf = this.formatFor(data, old, r, c, styleB);
          this.writeCell(
            part,
            data,
            r,
            c,
            b,
            isCustom || isUnread ? undefined : formulaB,
            xf
          );
          this.edited.push({ sheet: part.id, row: r, column: c });
          if (formulaA || (formulaB && !isCustom && !isUnread)) this.formulasChanged = true;
          this.add({
            sheetId: part.id,
            sheetName: now.name,
            ref: cellName(r, c),
            kind: isCustom
              ? 'custom-function'
              : formulaA || formulaB
                ? 'formula'
                : 'value',
            before: oldText,
            after: isCustom
              ? `${showValue(valueB, styleB)} from ${newText}`
              : isUnread
                ? `${showValue(valueB, styleB)}, because Excel can’t read ${newText.slice(0, 80)}`
                : newText,
            revert: { type: 'cell', row: r, column: c, cell: this.detached(a) }
          });
          continue;
        } else if (formulaB && !isUnread && changedValue && b) {
          this.stale.push({
            sheet: part,
            row: r,
            column: c,
            cell: b,
            formula: formulaB
          });
        }
        if (restyled) {
          prepare();
          const xf = this.formatFor(data, old, r, c, styleB);
          const raw = data.ensureCell(r, c);
          raw.attrs = setAttribute(raw.attrs, 's', xf || undefined);
          this.wrote = true;
          looks.push({
            row: r,
            column: c,
            style: styleA ?? {},
            note: describeStyleChange(styleA ?? {}, styleB ?? {})
          });
        }
      }
    }
    this.groupLooks(part, now, looks);
  }

  private lookCache = new Map<string, string>();
  /** A look that states the sheet's default font equals one that doesn't. */
  private lookKey(sheet: Sheet, style: CellStyle | undefined): string {
    if (!style) style = {};
    const normal =
      typeof sheet.defaultStyle === 'object' ? sheet.defaultStyle : null;
    const key = styleKey(style);
    const cached = this.lookCache.get(key);
    if (cached !== undefined) return cached;
    const full = styleKey({
      ...style,
      ff: style.ff ?? normal?.ff,
      fs: style.fs ?? normal?.fs,
      cl: style.cl?.rgb ? style.cl : (normal?.cl ?? null)
    });
    this.lookCache.set(key, full);
    return full;
  }

  private detached(cell: Cell | null | undefined): Cell | null {
    if (!cell) return null;
    const style = cellStyle(cell, this.base);
    return { ...cell, ...(style ? { s: style } : {}) };
  }

  /** Neighboring cells that changed looks the same way make 1 line. */
  private groupLooks(
    part: SheetPart,
    now: Sheet,
    looks: { row: number; column: number; style: CellStyle; note: string }[]
  ): void {
    const left = new Map(looks.map((l) => [`${l.row},${l.column}`, l]));
    for (const look of looks) {
      if (!left.has(`${look.row},${look.column}`)) continue;
      const at = (r: number, c: number) => {
        const found = left.get(`${r},${c}`);
        return found?.note === look.note ? found : undefined;
      };
      let endColumn = look.column;
      while (at(look.row, endColumn + 1)) endColumn++;
      let endRow = look.row;
      const full = (r: number) => {
        for (let c = look.column; c <= endColumn; c++) if (!at(r, c)) return false;
        return true;
      };
      while (full(endRow + 1)) endRow++;
      const cells = [];
      for (let r = look.row; r <= endRow; r++)
        for (let c = look.column; c <= endColumn; c++) {
          cells.push({ row: r, column: c, style: at(r, c)!.style });
          left.delete(`${r},${c}`);
        }
      this.add({
        sheetId: part.id,
        sheetName: now.name,
        ref: rangeName({
          startRow: look.row,
          endRow,
          startColumn: look.column,
          endColumn
        }),
        kind: 'style',
        before: '',
        after: `Changed ${look.note}`,
        revert: { type: 'style', cells }
      });
    }
  }

  private baseFormat(
    data: SheetData,
    old: Sheet,
    row: number,
    column: number
  ): number {
    const raw = data.cell(row, column);
    if (raw) return Number(attribute(raw.attrs, 's') ?? 0);
    const layered =
      old.rowData?.[row]?.s ?? old.columnData?.[column]?.s ?? undefined;
    return typeof layered === 'string' && layered.startsWith('x')
      ? Number(layered.slice(1))
      : 0;
  }

  private formatFor(
    data: SheetData,
    old: Sheet,
    row: number,
    column: number,
    style: CellStyle | undefined
  ): number {
    const base = this.baseFormat(data, old, row, column);
    const normal = this.styles.formats[0] ?? {};
    const full: CellStyle = {
      ...style,
      ff: style?.ff ?? normal.ff,
      fs: style?.fs ?? normal.fs,
      cl: style?.cl?.rgb ? style.cl : (normal.cl ?? null)
    };
    return this.styleWriter.format(base, full);
  }

  private writeCell(
    part: SheetPart,
    data: SheetData,
    row: number,
    column: number,
    cell: Cell | null | undefined,
    formula: string | undefined,
    format: number
  ): void {
    this.wrote = true;
    const p = data.prefix;
    const existing = data.cell(row, column);
    const value = plainValue(cell);
    const empty = !formula && value.type === '';
    if (empty && !existing && !format) return;
    this.releaseArray(data, row, column);
    const raw = data.ensureCell(row, column);
    raw.attrs = ['t', 'cm', 'vm', 's'].reduce(
      (attrs, name) => setAttribute(attrs, name, undefined),
      raw.attrs
    );
    if (format) raw.attrs = setAttribute(raw.attrs, 's', format);
    if (empty) {
      raw.inner = '';
      if (!format) data.removeCell(row, column);
      return;
    }
    const result = this.valueXml(p, cell, !!formula);
    if (result.type) raw.attrs = setAttribute(raw.attrs, 't', result.type);
    if (!formula) {
      raw.inner = result.xml;
      return;
    }
    const spill =
      this.input.spills?.[part.id]?.[cellName(row, column)] ??
      (canSpill(formula)
        ? {
            startRow: row,
            endRow: row,
            startColumn: column,
            endColumn: column
          }
        : undefined);
    const attrs = spill
      ? ` t="array" ref="${rangeName(this.allowedSpill(part.id, spill, row, column))}"`
      : '';
    raw.inner = `<${p}f${attrs}>${encodeText(storedFormula(formula))}</${p}f>${result.xml}`;
  }

  /** In a table or over merged cells, Excel allows no array of many cells. */
  private allowedSpill(id: string, spill: Range, row: number, column: number): Range {
    const { snapshot } = this.input;
    const tables = readResource<Tables>(snapshot, RESOURCE.tables)[id]?.tables ?? [];
    const blocked = [...tables.map((t) => t.range), ...(snapshot.sheets[id]?.mergeData ?? [])];
    return blocked.some((range) => intersects(range, spill))
      ? { startRow: row, endRow: row, startColumn: column, endColumn: column }
      : spill;
  }

  /** Overwriting an array formula frees the cells it filled. */
  private releaseArray(data: SheetData, row: number, column: number): void {
    const p = data.prefix;
    const raw = data.cell(row, column);
    const f = raw?.inner.includes(`<${p}f`)
      ? innerElement(raw.inner, `${p}f`)
      : null;
    if (!f || attribute(f.attrs, 't') !== 'array') return;
    const range = parseRange(attribute(f.attrs, 'ref') ?? 'A1');
    for (let r = range.startRow; r <= range.endRow; r++)
      for (let c = range.startColumn; c <= range.endColumn; c++) {
        if (r === row && c === column) continue;
        const other = data.cell(r, c);
        if (!other?.inner || other.inner.includes(`<${p}f`)) continue;
        data.touch(data.row(r)!);
        other.inner = '';
        other.attrs = setAttribute(other.attrs, 't', undefined);
      }
  }

  private valueXml(
    p: string,
    cell: Cell | null | undefined,
    isFormula: boolean
  ): { type?: string; xml: string } {
    const value = plainValue(cell);
    if (value.type === '') return { xml: '' };
    if (value.type === 'n')
      return Number.isFinite(value.value)
        ? { xml: `<${p}v>${value.value}</${p}v>` }
        : { xml: '' };
    if (value.type === 'b')
      return { type: 'b', xml: `<${p}v>${value.value}</${p}v>` };
    const text = String(value.value).slice(0, MAX_TEXT);
    if (
      isFormula &&
      /^#(N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|SPILL!|CALC!)$/.test(text)
    )
      return { type: 'e', xml: `<${p}v>${text}</${p}v>` };
    const escaped = (t: string) =>
      encodeText(t.replace(/_(x[0-9A-Fa-f]{4}_)/g, '_x005F_$1'));
    if (isFormula)
      return { type: 'str', xml: `<${p}v>${escaped(text)}</${p}v>` };
    const t = (part: string) =>
      `<${p}t${/^\s|\s$|\n/.test(part) ? ' xml:space="preserve"' : ''}>${escaped(part)}</${p}t>`;
    const runs = cellRuns(cell);
    if (!runs.length)
      return { type: 'inlineStr', xml: `<${p}is>${t(text)}</${p}is>` };
    let at = 0;
    let out = '';
    const push = (part: string, style?: CellStyle) => {
      if (!part) return;
      const font = style ? fontXml(style, p, 'rFont') : '';
      out += `<${p}r>${font ? `<${p}rPr>${font}</${p}rPr>` : ''}${t(part)}</${p}r>`;
    };
    for (const run of runs) {
      push(text.slice(at, run.st));
      push(text.slice(Math.max(at, run.st), run.ed), run.ts);
      at = Math.max(at, run.ed);
    }
    push(text.slice(at));
    return { type: 'inlineStr', xml: `<${p}is>${out}</${p}is>` };
  }

  /**
   * Stores new results, but only for formulas that depend on an edit. TODAY()
   * and friends change by themselves and aren't anybody's edit.
   */
  private syncResults(): void {
    if (!this.stale.length) return;
    const { snapshot } = this.input;
    const structural = this.input.ops.length > 0;
    const names = new Map(
      Object.values(
        readResource<DefinedName>(snapshot, RESOURCE.names)
      ).map((n) => [n.name.toLowerCase(), n.formulaOrRefString])
    );
    const tables = new Map<string, { sheet: string; range: Range }>();
    for (const [sheet, list] of Object.entries(
      readResource<Tables>(snapshot, RESOURCE.tables)
    ))
      for (const table of list.tables)
        tables.set(table.name.toLowerCase(), { sheet, range: table.range });
    const sheetIds = new Map(
      Object.values(snapshot.sheets).map((s) => [s.name.toLowerCase(), s.id])
    );
    const changed = new Map<string, { row: number; column: number }[]>();
    const mark = (sheet: string, row: number, column: number) => {
      let list = changed.get(sheet);
      if (!list) changed.set(sheet, (list = []));
      list.push({ row, column });
    };
    for (const cell of this.edited) mark(cell.sheet, cell.row, cell.column);
    const hit = (sheet: string, range: Range) =>
      changed
        .get(sheet)
        ?.some(
          (c) =>
            c.row >= range.startRow &&
            c.row <= range.endRow &&
            c.column >= range.startColumn &&
            c.column <= range.endColumn
        ) ?? false;
    const depends = (formula: string, sheet: string, depth = 0): boolean =>
      tokenize(formula).some((token) => {
        if (token.kind === 'function')
          return /^(INDIRECT|OFFSET)$/i.test(token.text);
        if (token.kind === 'ref') {
          const id = token.sheet
            ? sheetIds.get(token.sheet.toLowerCase())
            : sheet;
          return !!id && hit(id, refRange(token));
        }
        if (token.kind === 'table') {
          const table = tables.get(token.table.toLowerCase());
          return !!table && hit(table.sheet, table.range);
        }
        if (token.kind === 'name' && depth < 4) {
          const target = names.get(
            token.text.slice(token.prefix.length).toLowerCase()
          );
          return !!target && depends(target, sheet, depth + 1);
        }
        return false;
      });
    let waiting = this.stale;
    for (let moved = true; moved && waiting.length; ) {
      moved = false;
      const next: typeof waiting = [];
      for (const item of waiting) {
        const volatile = /\b(TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY)\(/i.test(
          item.formula
        );
        if (
          !depends(item.formula, item.sheet.id) &&
          !(structural && !volatile)
        ) {
          next.push(item);
          continue;
        }
        moved = true;
        mark(item.sheet.id, item.row, item.column);
        this.writeResult(item.sheet, item.row, item.column, item.cell);
      }
      waiting = next;
    }
  }

  private writeResult(
    sheet: SheetPart,
    row: number,
    column: number,
    cell: Cell
  ): void {
    const data = this.structure.sheetData(sheet);
    const p = data.prefix;
    const raw = data.cell(row, column);
    if (!raw) return;
    const start = raw.inner.indexOf(`<${p}f`);
    if (start < 0) {
      // A function that exists only here: its new value is the content.
      const xf = Number(attribute(raw.attrs, 's') ?? 0);
      this.writeCell(sheet, data, row, column, cell, undefined, xf);
      return;
    }
    data.touch(data.row(row)!);
    const close = raw.inner.indexOf(`</${p}f>`, start);
    const end =
      close < 0
        ? raw.inner.indexOf('/>', start) + 2
        : close + p.length + 4;
    const result = this.valueXml(p, cell, true);
    raw.inner = raw.inner.slice(start, end) + result.xml;
    raw.attrs = setAttribute(raw.attrs, 't', result.type);
    this.recalculated++;
    this.wrote = true;
  }

  // Rows, columns, and the view --------------------------------------------

  private styleIndex(
    style: string | CellStyle | null | undefined,
    base: number
  ): number {
    if (!style) return 0;
    const value =
      typeof style === 'string' ? this.input.snapshot.styles[style] : style;
    return value ? this.styleWriter.format(base, value) : 0;
  }

  private syncColumns(part: SheetPart, old: Sheet, now: Sheet): void {
    const root = this.structure.root(part);
    const keys = new Set(
      [...Object.keys(old.columnData ?? {}), ...Object.keys(now.columnData ?? {})]
        .map(Number)
        .sort((a, b) => a - b)
    );
    const defaults = old.defaultColumnWidth ?? 64;
    for (const c of keys) {
      const a = old.columnData?.[c] ?? {};
      const b = now.columnData?.[c] ?? {};
      const widthA = a.w ?? defaults;
      const widthB = b.w ?? now.defaultColumnWidth ?? defaults;
      const resized = Math.abs(widthA - widthB) >= 1;
      const hidden = !!a.hd !== !!b.hd;
      const look = (
        s: string | CellStyle | null | undefined,
        source: Snapshot
      ) => (s ? ((typeof s === 'string' ? source.styles[s] : s) ?? {}) : {});
      const styled =
        this.lookKey(old, look(a.s, this.base)) !==
        this.lookKey(old, look(b.s, this.input.snapshot));
      if (!resized && !hidden && !styled) continue;
      const node = columnNode(root, c, defaults);
      if (resized) {
        node.set('width', Math.min(255, pixelsToWidth(Math.min(widthB, MAX_COLUMN_WIDTH))));
        node.set('customWidth', 1);
      }
      if (hidden) node.set('hidden', b.hd ? 1 : undefined);
      if (styled)
        node.set(
          'style',
          this.styleIndex(b.s, Number(node.get('style') ?? 0)) || undefined
        );
      this.wrote = true;
      if (resized || hidden)
        this.add({
          sheetId: part.id,
          sheetName: now.name,
          ref: cellName(0, c),
          kind: 'style',
          before: hidden
            ? a.hd
              ? 'Hidden'
              : 'Shown'
            : `Column ${columnName(c)}: ${Math.round(widthA)} px wide`,
          after: hidden
            ? `Column ${columnName(c)} ${b.hd ? 'hidden' : 'shown'}`
            : `${Math.round(widthB)} px wide`,
          revert: hidden
            ? { type: 'hiddenColumn', column: c, hidden: !!a.hd }
            : { type: 'columnWidth', column: c, width: widthA }
        });
    }
  }

  private syncRows(part: SheetPart, old: Sheet, now: Sheet): void {
    const data = this.structure.sheetData(part);
    const outA = filteredRows(this.base, part.id);
    const outB = filteredRows(this.input.snapshot, part.id);
    const edited = new Set(
      this.edited.filter((e) => e.sheet === part.id).map((e) => e.row)
    );
    const keys = new Set([
      ...Object.keys(old.rowData ?? {}).map(Number),
      ...Object.keys(now.rowData ?? {}).map(Number),
      ...outA,
      ...outB
    ]);
    for (const r of keys) {
      const a = old.rowData?.[r] ?? {};
      const b = now.rowData?.[r] ?? {};
      const hiddenA = !!a.hd || outA.has(r);
      const hiddenB = !!b.hd || outB.has(r);
      const defaults = old.defaultRowHeight ?? 20;
      const heightA = a.h ?? defaults;
      const custom = b.ia === 0 && b.h !== undefined;
      const heightB = custom ? b.h! : (b.ah ?? b.h ?? defaults);
      const resized = custom
        ? Math.abs(heightA - heightB) >= 1 || (a.ia !== 0 && a.h !== undefined && a.h !== b.h)
        : edited.has(r) && b.ah !== undefined && Math.abs(heightA - heightB) >= 1;
      if (hiddenA === hiddenB && !resized) continue;
      const row = data.ensureRow(r);
      data.touch(row);
      if (hiddenA !== hiddenB)
        row.attrs = setAttribute(row.attrs, 'hidden', hiddenB ? 1 : undefined);
      if (resized) {
        row.attrs = setAttribute(
          row.attrs,
          'ht',
          pixelsToPoints(Math.min(heightB, MAX_ROW_HEIGHT))
        );
        row.attrs = setAttribute(row.attrs, 'customHeight', custom ? 1 : undefined);
      }
      this.wrote = true;
      if (!!a.hd !== !!b.hd)
        this.add({
          sheetId: part.id,
          sheetName: now.name,
          ref: cellName(r, 0),
          kind: 'style',
          before: a.hd ? 'Hidden' : 'Shown',
          after: `Row ${r + 1} ${b.hd ? 'hidden' : 'shown'}`,
          revert: { type: 'hiddenRow', row: r, hidden: !!a.hd }
        });
      if (resized && custom)
        this.add({
          sheetId: part.id,
          sheetName: now.name,
          ref: cellName(r, 0),
          kind: 'style',
          before: `Row ${r + 1}: ${Math.round(heightA)} px high`,
          after: `${Math.round(heightB)} px high`,
          revert: { type: 'rowHeight', row: r, height: heightA, auto: a.ia !== 0 }
        });
    }
  }

  private syncMerges(part: SheetPart, old: Sheet, now: Sheet): void {
    const root = this.structure.root(part);
    const a = new Map((old.mergeData ?? []).map((m) => [rangeName(m), m]));
    const b = new Map((now.mergeData ?? []).map((m) => [rangeName(m), m]));
    const tables =
      readResource<Tables>(this.input.snapshot, RESOURCE.tables)[part.id]?.tables ?? [];
    const added = [...b].filter(([key, range]) => {
      if (a.has(key)) return false;
      const table = tables.find((t) => intersects(t.range, range));
      const other = [...b].find(([k, m]) => k < key && intersects(m, range));
      if (!table && !other) return true;
      this.leftOut(
        part.id,
        'style',
        key,
        'Merged cells',
        table
          ? 'Excel doesn’t allow merged cells in a table'
          : 'Excel doesn’t allow merged cells that overlap'
      );
      return false;
    });
    const removed = [...a].filter(([key]) => !b.has(key));
    if (!added.length && !removed.length) return;
    this.wrote = true;
    const p = root.prefix;
    const block =
      root.child('mergeCells') ??
      place(root, xml(`<${p}mergeCells></${p}mergeCells>`));
    const gone = new Set(removed.map(([key]) => key));
    for (const node of block.elements('mergeCell'))
      if (gone.has(rangeName(parseRange(node.get('ref') ?? 'A1'))))
        node.remove();
    for (const [key] of added)
      block.append(xml(`<${p}mergeCell ref="${key}"/>`));
    const count = block.elements('mergeCell').length;
    if (count) block.set('count', count);
    else block.remove();
    for (const [list, merged] of [
      [added, false],
      [removed, true]
    ] as const)
      for (const [key, range] of list)
        this.add({
          sheetId: part.id,
          sheetName: now.name,
          ref: key,
          kind: 'style',
          before: merged ? 'Merged' : 'Separate cells',
          after: merged ? 'Separate cells' : 'Merged',
          revert: { type: 'merge', range, merged }
        });
  }

  private syncView(
    part: SheetPart,
    old: Sheet,
    now: Sheet,
    fresh: boolean
  ): void {
    const root = this.structure.root(part);
    const p = root.prefix;
    const view = () => {
      const views =
        root.child('sheetViews') ??
        place(root, xml(`<${p}sheetViews></${p}sheetViews>`));
      return (
        views.child('sheetView') ??
        views.append(xml(`<${p}sheetView workbookViewId="0"/>`))
      );
    };
    const note = (
      before: string,
      after: string,
      revert: Change['revert']
    ) => {
      this.wrote = true;
      if (!fresh)
        this.add({
          sheetId: part.id,
          sheetName: now.name,
          ref: '',
          kind: 'sheet',
          before,
          after,
          revert
        });
    };
    if (fresh) {
      const format = xml(`<${p}sheetFormatPr/>`);
      format.set('defaultColWidth', pixelsToWidth(now.defaultColumnWidth ?? 64));
      format.set('defaultRowHeight', pixelsToPoints(now.defaultRowHeight ?? 20));
      if ((now.defaultRowHeight ?? 20) !== 20) format.set('customHeight', 1);
      root.child('sheetFormatPr')?.remove();
      place(root, format);
    }
    const rowsA = old.freeze?.ySplit ?? 0;
    const columnsA = old.freeze?.xSplit ?? 0;
    const rows = now.freeze?.ySplit ?? 0;
    const columns = now.freeze?.xSplit ?? 0;
    if (rowsA !== rows || columnsA !== columns) {
      const node = view();
      node.child('pane')?.remove();
      for (const s of node.elements('selection')) s.remove();
      if (rows || columns) {
        const name =
          rows && columns ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight';
        const pane = xml(`<${p}pane/>`);
        if (columns) pane.set('xSplit', columns);
        if (rows) pane.set('ySplit', rows);
        pane.set('topLeftCell', cellName(rows, columns));
        pane.set('activePane', name);
        pane.set('state', 'frozen');
        node.insert(0, pane);
        node.insertAfter(xml(`<${p}selection pane="${name}"/>`), pane);
      }
      const say = (r: number, c: number) =>
        r || c
          ? [
              r ? `${r} ${r === 1 ? 'row' : 'rows'}` : '',
              c ? `${c} ${c === 1 ? 'column' : 'columns'}` : ''
            ]
              .filter(Boolean)
              .join(' and ') + ' frozen'
          : 'Nothing frozen';
      note(say(rowsA, columnsA), say(rows, columns), {
        type: 'freeze',
        rows: rowsA,
        columns: columnsA
      });
    }
    const linesA = old.showGridlines !== 0;
    const lines = now.showGridlines !== 0;
    if (linesA !== lines) {
      view().set('showGridLines', lines ? undefined : 0);
      note(
        linesA ? 'Grid lines shown' : 'Grid lines hidden',
        lines ? 'Grid lines shown' : 'Grid lines hidden',
        { type: 'gridlines', shown: linesA }
      );
    }
    const colorA = (old.tabColor ?? '').toUpperCase();
    const color = (now.tabColor ?? '').toUpperCase();
    if (colorA !== color) {
      let props = root.child('sheetPr');
      if (!props) props = place(root, xml(`<${p}sheetPr></${p}sheetPr>`));
      props.child('tabColor')?.remove();
      if (color)
        props.insert(
          0,
          xml(`<${p}tabColor rgb="FF${color.replace('#', '').slice(0, 6)}"/>`)
        );
      note('Tab color', color ? `Tab color ${color}` : 'No tab color', {
        type: 'tabColor',
        color: old.tabColor ?? ''
      });
    }
    if (!!old.hidden !== !!now.hidden) {
      part.node.set('state', now.hidden ? 'hidden' : undefined);
      note(
        old.hidden ? 'Hidden' : 'Shown',
        now.hidden ? 'Sheet hidden' : 'Sheet shown',
        { type: 'hiddenSheet', hidden: !!old.hidden }
      );
    }
    if (fresh && now.zoomRatio && now.zoomRatio !== 1)
      view().set('zoomScale', Math.round(now.zoomRatio * 100));
  }

  private syncDimension(part: SheetPart, now: Sheet): void {
    const root = this.structure.root(part);
    const data = this.structure.sheetData(part);
    if (!data.changed) return;
    let top = Infinity;
    let bottom = -1;
    let left = Infinity;
    let right = -1;
    const widen = (range: Range) => {
      top = Math.min(top, range.startRow);
      bottom = Math.max(bottom, range.endRow);
      left = Math.min(left, range.startColumn);
      right = Math.max(right, range.endColumn);
    };
    const existing = root.child('dimension');
    if (existing?.get('ref')) widen(parseRange(existing.get('ref')!));
    for (const [r, row] of Object.entries(now.cellData)) {
      const columns = Object.keys(row).map(Number);
      if (!columns.length) continue;
      widen({
        startRow: Number(r),
        endRow: Number(r),
        startColumn: Math.min(...columns),
        endColumn: Math.max(...columns)
      });
    }
    if (bottom < 0) return;
    const ref = rangeName({
      startRow: top,
      endRow: bottom,
      startColumn: left,
      endColumn: right
    });
    if (existing) existing.set('ref', ref);
    else
      place(root, xml(`<${root.prefix}dimension ref="${ref}"/>`));
  }

  // Rules --------------------------------------------------------------------

  private resources<T>(name: string, id: string): [T | undefined, T | undefined] {
    return [
      readResource<T>(this.base, name)[id],
      readResource<T>(this.input.snapshot, name)[id]
    ];
  }

  private syncConditionalFormats(part: SheetPart): void {
    const [old = [], all = []] = this.resources<CfRule[]>(
      RESOURCE.conditionalFormats,
      part.id
    );
    const key = (r: CfRule) =>
      `${rangesKey(r.ranges)}|${r.stopIfTrue}|${canonical(r.rule)}`;
    const kept = new Set(old.map(key));
    const now = all.filter((rule) => {
      const problem =
        typeof rule.rule.value === 'string' && rule.rule.value.startsWith('=')
          ? formulaProblem(rule.rule.value)
          : null;
      if (!problem || kept.has(key(rule))) return true;
      this.leftOut(part.id, 'rule', rangeName(rule.ranges[0]!), 'Conditional format', problem);
      return false;
    });
    if (old.map(key).join('\n') === now.map(key).join('\n')) return;
    this.wrote = true;
    const root = this.structure.root(part);
    const p = root.prefix;
    // The original XML of each rule, so that kept rules keep their detail.
    const sources = new Map<string, XmlNode[]>();
    for (const block of root.elements('conditionalFormatting')) {
      const sqref = block.get('sqref') ?? '';
      for (const node of block.elements('cfRule')) {
        const rule = readCfRule(node, sqref, this.styles);
        if (!rule) continue;
        const id = canonical(rule);
        sources.set(id, [...(sources.get(id) ?? []), node]);
        node.remove();
      }
      if (!block.elements('cfRule').length) block.remove();
    }
    now.forEach((rule, i) => {
      const source = sources.get(canonical(rule.rule))?.shift();
      let node: XmlNode;
      if (source) {
        node = xml(source.serialize());
        node.set('priority', i + 1);
        node.set('stopIfTrue', rule.stopIfTrue ? 1 : undefined);
      } else node = xml(cfRuleXml(rule, i + 1, this.styleWriter, p));
      const block = xml(
        `<${p}conditionalFormatting sqref="${rule.ranges.map(rangeName).join(' ')}"></${p}conditionalFormatting>`
      );
      block.append(node);
      place(root, block);
    });
    // Rules kept as they were go after the listed ones.
    let next = now.length + 1;
    for (const block of root.elements('conditionalFormatting'))
      for (const node of block.elements('cfRule'))
        if (!readCfRule(node, block.get('sqref') ?? '', this.styles))
          node.set('priority', next++);
    this.noteRules(
      part,
      RESOURCE.conditionalFormats,
      'Conditional format',
      old.map((r) => ({ key: key(r), ranges: r.ranges })),
      now.map((r) => ({ key: key(r), ranges: r.ranges })),
      old
    );
  }

  private noteRules(
    part: SheetPart,
    resource: string,
    label: string,
    old: { key: string; ranges: Range[] }[],
    now: { key: string; ranges: Range[] }[],
    value: unknown
  ): void {
    const a = new Set(old.map((r) => r.key));
    const b = new Set(now.map((r) => r.key));
    const added = now.filter((r) => !a.has(r.key));
    const removed = old.filter((r) => !b.has(r.key));
    const sheetName = this.input.snapshot.sheets[part.id]!.name;
    const lines =
      added.length || removed.length ? [...added, ...removed] : now.slice(0, 1);
    this.add({
      sheetId: part.id,
      sheetName,
      ref: lines[0]?.ranges[0] ? rangeName(lines[0].ranges[0]) : '',
      kind: 'rule',
      before: removed.length
        ? `${label}${removed.length > 1 ? 's' : ''} as opened`
        : '',
      after:
        added.length && removed.length
          ? `${label} changed`
          : added.length
            ? `${label} added${added.length > 1 ? ` (${added.length})` : ''}`
            : removed.length
              ? `${label} removed${removed.length > 1 ? ` (${removed.length})` : ''}`
              : `${label}s reordered`,
      revert: { type: 'resource', name: resource, value }
    });
  }

  private syncValidation(part: SheetPart): void {
    const [old = [], all = []] = this.resources<DvRule[]>(
      RESOURCE.validation,
      part.id
    );
    const key = (r: DvRule) => dvRuleXml(r, '');
    const kept = new Set(old.map(key));
    const now = all.filter((rule) => {
      const problem = validationProblem(rule);
      if (!problem || !rule.ranges[0] || kept.has(key(rule))) return true;
      this.leftOut(part.id, 'rule', rangeName(rule.ranges[0]), 'Validation rule', problem);
      return false;
    });
    const keysA = old.map(key).sort();
    const keysB = now.map(key).sort();
    if (keysA.join('\n') === keysB.join('\n')) return;
    this.wrote = true;
    const root = this.structure.root(part);
    const p = root.prefix;
    const keep = new Map<string, number>();
    for (const k of keysB) keep.set(k, (keep.get(k) ?? 0) + 1);
    const nodes = [
      ...(root.child('dataValidations')?.elements('dataValidation') ?? []).map(
        (node) => ({ node, extended: false })
      ),
      ...(root.child('extLst')?.elements('ext') ?? []).flatMap((ext) =>
        (ext.child('dataValidations')?.elements('dataValidation') ?? []).map(
          (node) => ({ node, extended: true })
        )
      )
    ];
    let index = 0;
    for (const { node } of nodes) {
      const rule = old[index];
      const id = rule ? key(rule) : '';
      index++;
      const left = keep.get(id) ?? 0;
      if (left > 0) keep.set(id, left - 1);
      else node.remove();
    }
    const fresh = now.filter((rule) => {
      const left = keep.get(key(rule)) ?? 0;
      if (left > 0) keep.set(key(rule), left - 1);
      return left > 0;
    });
    let block = root.child('dataValidations');
    if (fresh.length && !block)
      block = place(root, xml(`<${p}dataValidations></${p}dataValidations>`));
    for (const rule of fresh)
      if (rule.ranges.length) block!.append(xml(dvRuleXml(rule, p)));
    if (block) tidyList(block, 'dataValidation');
    for (const ext of root.child('extLst')?.elements('ext') ?? []) {
      const list = ext.child('dataValidations');
      if (!list) continue;
      if (list.elements().length) list.set('count', list.elements().length);
      else ext.remove();
    }
    const extList = root.child('extLst');
    if (extList && !extList.elements().length) extList.remove();
    this.noteRules(
      part,
      RESOURCE.validation,
      'Validation rule',
      old.map((r) => ({ key: key(r), ranges: r.ranges })),
      now.map((r) => ({ key: key(r), ranges: r.ranges })),
      old
    );
  }

  private syncFilter(part: SheetPart, now: Sheet): void {
    const [a, b] = this.resources<Filter>(RESOURCE.filters, part.id);
    const key = (f: Filter | undefined) =>
      f
        ? `${rangeName(f.ref)}|${canonical((f.filterColumns ?? []).filter((c) => c.filters || c.customFilters))}`
        : '';
    if (key(a) === key(b)) return;
    this.wrote = true;
    const root = this.structure.root(part);
    const p = root.prefix;
    let node = root.child('autoFilter');
    if (!b) node?.remove();
    else {
      node ??= place(root, xml(`<${p}autoFilter/>`));
      node.set('ref', rangeName(b.ref));
      node.setChildren(
        (b.filterColumns ?? []).flatMap((column) => {
          const { filters, customFilters } = column;
          const inner = filters
            ? `<${p}filters${filters.blank ? ' blank="1"' : ''}>${(filters.filters ?? []).map((v) => `<${p}filter val="${encodeAttr(String(v))}"/>`).join('')}</${p}filters>`
            : customFilters
              ? `<${p}customFilters${customFilters.and ? ' and="1"' : ''}>${customFilters.customFilters.map((c) => `<${p}customFilter${c.operator ? ` operator="${c.operator}"` : ''} val="${encodeAttr(String(c.val))}"/>`).join('')}</${p}customFilters>`
              : '';
          return inner
            ? [
                xml(
                  `<${p}filterColumn colId="${column.colId}">${inner}</${p}filterColumn>`
                )
              ]
            : [];
        })
      );
    }
    this.syncFilterName(part, now.name, b);
    this.add({
      sheetId: part.id,
      sheetName: now.name,
      ref: rangeName((b ?? a)!.ref),
      kind: 'rule',
      before: a ? 'Filter as opened' : '',
      after: b ? (a ? 'Filter changed' : 'Filter added') : 'Filter removed',
      revert: { type: 'resource', name: RESOURCE.filters, value: a ?? null }
    });
  }

  /** Excel keeps a hidden name for each sheet's filter range. */
  private syncFilterName(
    part: SheetPart,
    name: string,
    filter: Filter | undefined
  ): void {
    const root = this.pack.doc(this.pack.workbookPart).root;
    const index = root
      .child('sheets')!
      .elements()
      .indexOf(part.node);
    const found = root
      .child('definedNames')
      ?.elements()
      .find(
        (n) =>
          /^_xlnm\._FilterDatabase$/i.test(n.get('name') ?? '') &&
          Number(n.get('localSheetId')) === index
      );
    if (!filter) {
      found?.remove();
      return;
    }
    const fixed = ({ startRow, endRow, startColumn, endColumn }: Range) =>
      `$${columnName(startColumn)}$${startRow + 1}:$${columnName(endColumn)}$${endRow + 1}`;
    const text = `${quoteSheet(name)}!${fixed(filter.ref)}`;
    if (found) found.setText(text);
    else
      this.nameList().append(
        xml(
          `<${root.prefix}definedName name="_xlnm._FilterDatabase" localSheetId="${index}" hidden="1">${encodeText(text)}</${root.prefix}definedName>`
        )
      );
  }

  private nameList(): XmlNode {
    const root = this.pack.doc(this.pack.workbookPart).root;
    const found = root.child('definedNames');
    if (found) return found;
    const p = root.prefix;
    const before = ['externalReferences', 'functionGroups', 'sheets']
      .map((n) => root.child(n))
      .find(Boolean)!;
    return root.insertAfter(
      xml(`<${p}definedNames></${p}definedNames>`),
      before
    );
  }

  // Links and notes ------------------------------------------------------------

  private linksOf(sheet: Sheet): Map<string, string> {
    const out = new Map<string, string>();
    for (const [r, row] of Object.entries(sheet.cellData))
      for (const c in row) {
        const cell = row[c as unknown as number];
        // =HYPERLINK() makes its own link; it isn't one of the sheet's.
        if (cell?.f || cell?.si) continue;
        const url = cellLink(cell);
        if (url && url.length <= MAX_LINK && safeUrl(url))
          out.set(cellName(Number(r), Number(c)), url);
      }
    return out;
  }

  private syncLinks(part: SheetPart, old: Sheet, now: Sheet): void {
    const a = this.linksOf(old);
    const b = this.linksOf(now);
    const changed = new Set(
      [...a.keys(), ...b.keys()].filter((ref) => a.get(ref) !== b.get(ref))
    );
    if (!changed.size) return;
    this.wrote = true;
    const root = this.structure.root(part);
    const p = root.prefix;
    let block = root.child('hyperlinks');
    for (const ref of changed) {
      const [row, column] = parseCell(ref);
      for (const node of block?.elements('hyperlink') ?? []) {
        const range = parseSqref(node.get('ref') ?? 'A1')[0]!;
        if (range.startRow !== row || range.startColumn !== column) continue;
        const id = node.getLocal('id');
        node.remove();
        if (id && !block!.elements().some((n) => n.getLocal('id') === id))
          this.pack.removeRel(part.part, id);
      }
      const url = b.get(ref);
      if (url) {
        block ??= place(root, xml(`<${p}hyperlinks></${p}hyperlinks>`));
        const node = xml(`<${p}hyperlink ref="${ref}"/>`);
        const inside = /^#gid=([^&]+)(?:&range=(.+))?$/.exec(url);
        const target = inside && this.input.snapshot.sheets[inside[1]!];
        if (target)
          node.set(
            'location',
            `${quoteSheet(target.name)}!${inside[2] ?? 'A1'}`
          );
        else if (url.startsWith('#')) node.set('location', url.slice(1));
        else
          node.set(
            `${relPrefix(root)}:id`,
            this.pack.addRel(part.part, 'hyperlink', url, true)
          );
        block.append(node);
      }
      const already = this.changes.some(
        (c) => c.sheetId === part.id && c.ref === ref && c.kind !== 'style'
      );
      if (!already)
        this.add({
          sheetId: part.id,
          sheetName: now.name,
          ref,
          kind: 'value',
          before: a.get(ref) ? `Link: ${a.get(ref)}` : 'No link',
          after: url ? `Link: ${url}` : 'Link removed',
          revert: {
            type: 'cell',
            row,
            column,
            cell: this.detached(old.cellData[row]?.[column])
          }
        });
    }
    if (block && !block.elements().length) block.remove();
  }

  private syncNotes(part: SheetPart): void {
    const [a, b] = this.resources<Notes>(RESOURCE.notes, part.id);
    const flat = (notes: Notes | undefined) => {
      const out = new Map<string, Note>();
      for (const [r, row] of Object.entries(notes ?? {}))
        for (const [c, note] of Object.entries(row ?? {}))
          if (note) {
            const n = note as Note;
            const at = {
              ...n,
              row: n.row ?? Number(r),
              col: n.col ?? Number(c)
            };
            out.set(cellName(at.row, at.col), at);
          }
      return out;
    };
    const old = flat(a);
    const now = flat(b);
    const refs = [...new Set([...old.keys(), ...now.keys()])].filter(
      (ref) => old.get(ref)?.note !== now.get(ref)?.note
    );
    if (!refs.length) return;
    this.wrote = true;
    const { comments, vml } = this.noteParts(part);
    const list = this.pack.doc(comments).root.child('commentList')!;
    const p = list.prefix;
    let shapes = this.pack.zip.text(vml);
    for (const ref of refs) {
      const note = now.get(ref);
      const before = old.get(ref);
      const node = list.elements('comment').find((n) => n.get('ref') === ref);
      const [row, column] = parseCell(ref);
      if (!note) {
        node?.remove();
        shapes = mapNoteShapes(shapes, (r, c) =>
          r === row && c === column ? null : [r, c]
        );
      } else {
        const text = `<${p}text><${p}r><${p}t xml:space="preserve">${encodeText(note.note)}</${p}t></${p}r></${p}text>`;
        if (node) {
          node.child('text')?.remove();
          node.insert(0, xml(text));
        } else {
          const next = list.elements('comment').find((n) => {
            const [r, c] = parseCell(n.get('ref') ?? 'A1');
            return r > row || (r === row && c > column);
          });
          list.insert(
            next ? list.children.indexOf(next) : list.children.length,
            xml(
              `<${p}comment ref="${ref}" authorId="0">${text}</${p}comment>`
            )
          );
          shapes = addNoteShape(shapes, row, column);
        }
      }
      this.add({
        sheetId: part.id,
        sheetName: this.input.snapshot.sheets[part.id]!.name,
        ref,
        kind: 'note',
        before: before ? `Note: ${before.note}` : '',
        after: note ? `Note: ${note.note}` : 'Note removed',
        revert: { type: 'note', row, column, note: before ?? null }
      });
    }
    this.pack.zip.write(vml, shapes);
  }

  private noteParts(part: SheetPart): { comments: string; vml: string } {
    const root = this.structure.root(part);
    const rels = this.pack.rels(part.part);
    let comments = rels.find((r) => r.type === 'comments')?.target;
    if (!comments || !this.pack.has(comments)) {
      comments = this.pack.freeName('xl', 'comments', 'xml');
      this.pack.add(
        comments,
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Quadrille</author></authors><commentList></commentList></comments>'
      );
      this.pack.setContentType(
        comments,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml'
      );
      this.pack.addRel(part.part, 'comments', comments);
    }
    const legacy = root.child('legacyDrawing')?.getLocal('id');
    let vml = rels.find((r) => r.id === legacy)?.target;
    if (!vml || !this.pack.has(vml)) {
      vml = this.pack.freeName('xl/drawings', 'vmlDrawing', 'vml');
      this.pack.zip.write(vml, EMPTY_VML);
      this.pack.setDefaultType(
        'vml',
        'application/vnd.openxmlformats-officedocument.vmlDrawing'
      );
      const id = this.pack.addRel(part.part, 'vmlDrawing', vml);
      root.child('legacyDrawing')?.remove();
      const node = xml(`<${root.prefix}legacyDrawing/>`);
      node.set(`${relPrefix(root)}:id`, id);
      place(root, node);
    }
    return { comments, vml };
  }

  // Tables, images, names, and order -------------------------------------------

  private syncTables(part: SheetPart): void {
    const [a, b] = this.resources<Tables>(RESOURCE.tables, part.id);
    const old = new Map((a?.tables ?? []).map((t) => [t.id, t]));
    const now = new Map((b?.tables ?? []).map((t) => [t.id, t]));
    const root = this.structure.root(part);
    const sheetName = this.input.snapshot.sheets[part.id]!.name;
    const line = (table: Table, before: string, after: string) => {
      this.wrote = true;
      this.add({
        sheetId: part.id,
        sheetName,
        ref: rangeName(table.range),
        kind: 'table',
        before,
        after,
        revert: {
          type: 'resource',
          name: RESOURCE.tables,
          value: a ?? { tables: [], tableFilteredOutRows: [] }
        }
      });
    };
    for (const rel of this.pack.rels(part.part)) {
      if (rel.type !== 'table') continue;
      const node = this.pack.doc(rel.target).root;
      const id = `${part.id}-table-${node.get('id')}`;
      const before = old.get(id);
      const after = now.get(id);
      if (!before) continue;
      if (!after) {
        this.structure.removeTable(part, rel.target, rel.id);
        line(before, `Table ${before.name}`, 'Table removed; its cells stay');
        continue;
      }
      if (after.name !== before.name) {
        const name = this.allowedTableName(after.name, node);
        node.set('name', name);
        node.set('displayName', name);
        line(after, before.name, name);
      }
      const changedRange = rangeName(after.range) !== rangeName(before.range);
      const problem = changedRange && this.tableProblem(part, after, rel.target);
      if (problem)
        this.leftOut(part.id, 'table', rangeName(after.range), `New size of ${after.name}`, problem);
      else if (changedRange) {
        this.resizeTable(node, before, after);
        line(after, rangeName(before.range), `Table now ${rangeName(after.range)}`);
      }
      const styleA = before.options?.tableStyleId;
      const styleB = after.options?.tableStyleId;
      if (styleB && styleB !== styleA && writtenStyle(styleB) === styleB) {
        node.child('tableStyleInfo')?.set('name', styleB);
        line(after, 'Table style', styleB);
      }
      if (this.syncTableFilters(node, after, part.id))
        line(
          after,
          before.filters?.tableColumnFilterList?.some(Boolean)
            ? 'Table filter as opened'
            : 'Table without a filter',
          after.filters?.tableColumnFilterList?.some(Boolean)
            ? 'Table filtered'
            : 'Table filter cleared'
        );
    }
    for (const table of now.values()) {
      if (old.has(table.id)) continue;
      const problem = this.tableProblem(part, table);
      if (problem) {
        this.leftOut(part.id, 'table', rangeName(table.range), `Table ${table.name}`, problem);
        continue;
      }
      const node = this.createTable(part, root, table);
      this.syncTableFilters(node, table, part.id);
      line(table, '', `Table ${table.name} added`);
    }
  }

  private get looks() {
    return tableLooksOf(this.input.snapshot);
  }

  /** Tables made in this run, by part */
  private made = new Set<string>();

  private tableNames(): Set<string> {
    const names = new Set<string>();
    for (const part of this.pack.zip.names())
      if (/tables\/[^/]+\.xml$/i.test(part))
        names.add((this.pack.doc(part).root.get('displayName') ?? '').toLowerCase());
    for (const { name } of Object.values(
      readResource<DefinedName>(this.input.snapshot, RESOURCE.names)
    ))
      names.add(name.toLowerCase());
    return names;
  }

  private allowedTableName(name: string, node?: XmlNode): string {
    const taken = this.tableNames();
    if (node) taken.delete((node.get('displayName') ?? '').toLowerCase());
    let next = nameProblem(name)
      ? `Table_${name.replace(/[^\p{L}\p{N}_.]/gu, '_')}`.slice(0, 240)
      : name;
    for (let n = 2; taken.has(next.toLowerCase()); n++) next = `${name}_${n}`;
    return next;
  }

  /** Why a table can't stand where it is, going by what the file holds. */
  private tableProblem(part: SheetPart, table: Table, own?: string): string | null {
    const { range, options } = table;
    const rows =
      range.endRow -
      range.startRow +
      1 -
      (options?.showHeader === false ? 0 : 1) -
      (options?.showFooter ? 1 : 0);
    if (rows < 1) return 'a table needs a row of data';
    const root = this.structure.root(part);
    const merges = root.child('mergeCells')?.elements('mergeCell') ?? [];
    if (merges.some((m) => intersects(parseRange(m.get('ref') ?? 'A1'), range)))
      return 'Excel doesn’t allow merged cells in a table';
    const others = this.pack
      .rels(part.part)
      .filter((r) => r.type === 'table' && r.target !== own)
      .map((r) => this.pack.doc(r.target).root.get('ref') ?? 'A1');
    if (others.some((ref) => intersects(parseRange(ref), range)))
      return 'Excel doesn’t allow a table on top of another';
    const filter = root.child('autoFilter')?.get('ref');
    return filter && intersects(parseRange(filter), range)
      ? 'Excel doesn’t allow a table on a filtered range'
      : null;
  }

  /** Writes the filters that changed, and says whether any did. */
  private syncTableFilters(node: XmlNode, table: Table, sheetId: string): boolean {
    const list = table.filters?.tableColumnFilterList ?? [];
    let changed = false;
    for (let i = 0; i < table.columns.length; i++) {
      const filter = list[i];
      const auto = node.child('autoFilter');
      const old = auto
        ?.elements('filterColumn')
        .find((c) => Number(c.get('colId')) === i);
      const known = old?.elements().length ? chosenValues(old) : [];
      // A kind of filter that's only kept stays unless another replaces it.
      if (!filter && !known?.length) continue;
      if (
        filter?.filterType === 'manual' &&
        known?.length &&
        canonical([...known].sort()) ===
          canonical((filter.values ?? []).map(String).sort())
      )
        continue;
      changed = true;
      const inner = filter ? this.filterXml(filter, table, i, sheetId, node.prefix) : '';
      if (!auto) continue;
      if (old) {
        old.setChildren(inner ? [xml(inner)] : []);
        if (!inner && !isOn(old.get('hiddenButton'))) old.remove();
      } else if (inner) {
        const p = node.prefix;
        const columns = [
          ...auto.elements('filterColumn'),
          xml(`<${p}filterColumn colId="${i}">${inner}</${p}filterColumn>`)
        ].sort((a, b) => Number(a.get('colId')) - Number(b.get('colId')));
        auto.setChildren([
          ...columns,
          ...auto.elements().filter((c) => c.local !== 'filterColumn')
        ]);
      }
    }
    return changed;
  }

  private filterXml(
    filter: TableFilter,
    table: Table,
    index: number,
    sheetId: string,
    p: string
  ): string {
    const custom = customFilter(filter);
    if (custom)
      return `<${p}customFilters${custom.and ? ' and="1"' : ''}>${custom.rules
        .map(([operator, val]) => `<${p}customFilter${operator ? ` operator="${operator}"` : ''} val="${encodeAttr(val)}"/>`)
        .join('')}</${p}customFilters>`;
    // Colors, dates, and the like are written as the values they leave.
    const { snapshot } = this.input;
    const sheet = snapshot.sheets[sheetId]!;
    const chosen =
      filter.filterType === 'manual' ? new Set((filter.values ?? []).map(String)) : null;
    const hidden = filteredRows(snapshot, sheetId);
    const texts = new Set<string>(chosen ?? []);
    const days = new Set<string>();
    const column = table.range.startColumn + index;
    const last = table.range.endRow - (table.options?.showFooter ? 1 : 0);
    for (let r = table.range.startRow + 1; r <= last; r++) {
      const cell = sheet.cellData[r]?.[column];
      const value = plainValue(cell);
      const style = cellStyle(cell, snapshot);
      const text = showValue(value, style);
      if (chosen ? !chosen.has(text) : hidden.has(r)) continue;
      const day = dayOf(value, style);
      // Excel lists dates by year, month, and day.
      if (day) {
        days.add(
          `<${p}dateGroupItem year="${day.year}" month="${day.month}" day="${day.day}" dateTimeGrouping="day"/>`
        );
        texts.delete(text);
      } else texts.add(text);
    }
    const blank = texts.delete('');
    return `<${p}filters${blank ? ' blank="1"' : ''}>${[...texts]
      .map((v) => `<${p}filter val="${encodeAttr(v)}"/>`)
      .join('')}${[...days].join('')}</${p}filters>`;
  }

  private resizeTable(node: XmlNode, before: Table, after: Table): void {
    node.set('ref', rangeName(after.range));
    const totals = Number(node.get('totalsRowCount') ?? 0);
    node.child('autoFilter')?.set(
      'ref',
      rangeName({
        ...after.range,
        endRow: Math.max(after.range.startRow, after.range.endRow - totals)
      })
    );
    const columns = node.child('tableColumns')!;
    const list = columns.elements('tableColumn');
    const shift = after.range.startColumn - before.range.startColumn;
    const width = after.range.endColumn - after.range.startColumn + 1;
    let id = Math.max(0, ...list.map((n) => Number(n.get('id')))) + 1;
    const next = Array.from({ length: width }, (_, i) => {
      const kept = list[i + shift];
      return (
        kept ??
        xml(
          `<${node.prefix}tableColumn id="${id++}" name="${encodeAttr(after.columns[i]?.displayName || `Column${i + 1}`)}"/>`
        )
      );
    });
    columns.setChildren(next);
    columns.set('count', next.length);
  }

  private createTable(part: SheetPart, root: XmlNode, table: Table): XmlNode {
    const pack = this.pack;
    let id = 1;
    for (const name of pack.zip.names())
      if (/tables\/[^/]+\.xml$/i.test(name))
        id = Math.max(id, Number(pack.doc(name).root.get('id') ?? 0) + 1);
    const target = pack.freeName('xl/tables', 'table', 'xml');
    const header = table.options?.showHeader !== false;
    const totals = !!table.options?.showFooter;
    const ref = rangeName(table.range);
    const filterRef = rangeName({
      ...table.range,
      endRow: table.range.endRow - (totals ? 1 : 0)
    });
    this.made.add(target);
    const style = writtenStyle(table.options?.tableStyleId);
    const flags = tableFlags(this.looks, table.id, style || NO_TABLE_STYLE);
    const flag = (on: boolean) => (on ? 1 : 0);
    const name = encodeAttr(this.allowedTableName(table.name));
    pack.add(
      target,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${id}" name="${name}" displayName="${name}" ref="${ref}"${header ? '' : ' headerRowCount="0"'}${totals ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}>${header && table.options?.showAutoFilter !== false ? `<autoFilter ref="${filterRef}"/>` : ''}<tableColumns count="${table.columns.length}">${table.columns
        .map(
          (c, i) =>
            `<tableColumn id="${i + 1}" name="${encodeAttr(c.displayName || `Column${i + 1}`)}"${c.totalsRowLabel ? ` totalsRowLabel="${encodeAttr(c.totalsRowLabel)}"` : ''}${c.totalsRowFunction ? ` totalsRowFunction="${encodeAttr(c.totalsRowFunction)}"` : ''}/>`
        )
        .join(
          ''
        )}</tableColumns><tableStyleInfo${style ? ` name="${encodeAttr(style)}"` : ''} showFirstColumn="${flag(flags.firstColumn)}" showLastColumn="${flag(flags.lastColumn)}" showRowStripes="${flag(flags.rowStripes)}" showColumnStripes="${flag(flags.columnStripes)}"/></table>`
    );
    pack.setContentType(
      target,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'
    );
    const relId = pack.addRel(part.part, 'table', target);
    const p = root.prefix;
    const list =
      root.child('tableParts') ??
      place(root, xml(`<${p}tableParts></${p}tableParts>`));
    const node = xml(`<${p}tablePart/>`);
    node.set(`${relPrefix(root)}:id`, relId);
    list.append(node);
    list.set('count', list.elements().length);
    return pack.doc(target).root;
  }

  /** A table's column names must equal its heading cells, or Excel repairs. */
  private syncTableHeadings(part: SheetPart): void {
    if (!this.wrote && !this.structure.formulasChanged) return;
    const sheet = this.input.snapshot.sheets[part.id]!;
    for (const rel of this.pack.rels(part.part)) {
      if (rel.type !== 'table') continue;
      const root = this.pack.doc(rel.target).root;
      if (root.get('headerRowCount') === '0') continue;
      const range = parseRange(root.get('ref') ?? 'A1');
      const taken = new Set<string>();
      const touched = this.edited.some(
        (e) =>
          e.sheet === part.id &&
          e.row === range.startRow &&
          e.column >= range.startColumn &&
          e.column <= range.endColumn
      );
      const nodes = root.child('tableColumns')?.elements('tableColumn') ?? [];
      const made = this.made.has(rel.target);
      nodes.forEach((node, i) => {
        const column = range.startColumn + i;
        const value = plainValue(sheet.cellData[range.startRow]?.[column]);
        const stated = decodeXml(node.get('name') ?? '');
        const text = String(value.value);
        const same =
          text.replace(/\s+/g, ' ').trim() ===
          stated.replace(/_x000a_/gi, ' ').replace(/\s+/g, ' ').trim();
        if (
          same &&
          !taken.has(stated.toLowerCase()) &&
          (value.type === 's' || (!made && !touched))
        ) {
          taken.add(stated.toLowerCase());
          return;
        }
        if (
          value.type !== '' &&
          !touched &&
          !made &&
          this.input.original &&
          !node.isChanged
        )
          return;
        let name = text || stated || `Column${i + 1}`;
        for (let n = 2; taken.has(name.toLowerCase()); n++)
          name = `${text || 'Column'}${n}`;
        name = name.slice(0, 255);
        taken.add(name.toLowerCase());
        node.set('name', name.replace(/\n/g, '_x000a_'));
        if (name !== text || value.type !== 's') {
          const data = this.structure.sheetData(part);
          const cell = sheet.cellData[range.startRow]?.[column];
          const format = Number(
            attribute(
              data.cell(range.startRow, column)?.attrs ?? '',
              's'
            ) ?? 0
          );
          this.writeCell(
            part,
            data,
            range.startRow,
            column,
            { ...cell, p: null, v: name, t: 1 },
            undefined,
            format
          );
        }
      });
    }
  }

  private syncImages(part: SheetPart, now: Sheet): void {
    const [a, b] = this.resources<Drawings>(RESOURCE.drawings, part.id);
    const old = a?.data ?? {};
    const mine = Object.fromEntries(
      Object.entries(b?.data ?? {}).filter(
        ([id, d]) =>
          d.drawingType === 0 &&
          !id.startsWith('qd-') &&
          /^data:image\/(png|jpe?g|gif|bmp|webp);base64,/.test(d.source ?? '')
      )
    );
    // The editor may write the same place another way, such as the end of 1
    // column instead of the start of the next, so pixels are compared.
    const samePlace = (x: Placement, y: Placement) => {
      const p = anchorBox(now, x.from, x.to);
      const q = anchorBox(now, y.from, y.to);
      return (['left', 'top', 'width', 'height'] as const).every(
        (side) => Math.abs(p[side] - q[side]) <= 2
      );
    };
    const sheetName = now.name;
    const note = (d: { from: Anchor }, before: string, after: string) => {
      this.wrote = true;
      this.add({
        sheetId: part.id,
        sheetName,
        ref: cellName(d.from.row, d.from.column),
        kind: 'image',
        before,
        after,
        revert: {
          type: 'resource',
          name: RESOURCE.drawings,
          value: a ?? { data: {}, order: [] }
        }
      });
    };
    const drawingRel = this.pack
      .rels(part.part)
      .find((r) => r.type === 'drawing');
    if (drawingRel && Object.keys(old).length) {
      const root = this.pack.doc(drawingRel.target).root;
      for (const entry of drawingEntries(drawingRel.target, root)) {
        const before = old[entry.id];
        if (!entry.pic || !before) continue;
        const after = mine[entry.id];
        if (!after) {
          entry.anchor.remove();
          this.dropImage(drawingRel.target, entry.pic);
          note(placeOf(before), 'Image', 'Image removed');
          continue;
        }
        if (samePlace(placeOf(before), placeOf(after))) continue;
        const moved = this.anchorXml(
          entry.anchor.prefix,
          placeOf(after),
          entry.pic.serialize(),
          entry.anchor.get('editAs')
        );
        const parent = entry.anchor.parent!;
        parent.insertAfter(xml(moved), entry.anchor);
        entry.anchor.remove();
        note(placeOf(after), 'Image', 'Image moved or resized');
      }
    }
    for (const [id, image] of Object.entries(mine)) {
      if (old[id]) continue;
      this.addImage(part, image);
      note(placeOf(image), '', 'Image added');
    }
  }

  private dropImage(drawing: string, pic: XmlNode): void {
    const id = pic.path('blipFill', 'blip')?.getLocal('embed');
    const rel = this.pack.rel(drawing, id);
    const root = this.pack.doc(drawing).root;
    if (!rel || root.serialize().includes(`"${id}"`)) return;
    this.pack.removeRel(drawing, rel.id);
    if (!this.structure.isUsed(rel.target)) this.pack.remove(rel.target);
  }

  private anchorXml(
    p: string,
    { from, to }: Placement,
    content: string,
    editAs = 'oneCell'
  ): string {
    const point = (tag: string, a: Anchor) =>
      `<${p}${tag}><${p}col>${a.column}</${p}col><${p}colOff>${Math.round(a.columnOffset * EMU)}</${p}colOff><${p}row>${a.row}</${p}row><${p}rowOff>${Math.round(a.rowOffset * EMU)}</${p}rowOff></${p}${tag}>`;
    return `<${p}twoCellAnchor editAs="${editAs}">${point('from', from)}${point('to', to)}${content}<${p}clientData/></${p}twoCellAnchor>`;
  }

  private addImage(
    part: SheetPart,
    image: Drawing
  ): void {
    const pack = this.pack;
    const m = /^data:image\/(\w+);base64,(.*)$/s.exec(image.source)!;
    const extension = m[1] === 'jpg' ? 'jpeg' : m[1]!;
    const bytes = Uint8Array.from(atob(m[2]!), (ch) => ch.charCodeAt(0));
    const media = pack.freeName('xl/media', 'image', extension);
    pack.zip.write(media, bytes);
    pack.setDefaultType(extension, `image/${extension}`);
    const root = this.structure.root(part);
    let drawing = pack.rels(part.part).find((r) => r.type === 'drawing')?.target;
    if (!drawing) {
      drawing = pack.freeName('xl/drawings', 'drawing', 'xml');
      pack.add(
        drawing,
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"></xdr:wsDr>'
      );
      pack.setContentType(
        drawing,
        'application/vnd.openxmlformats-officedocument.drawing+xml'
      );
      const node = xml(`<${root.prefix}drawing/>`);
      node.set(
        `${relPrefix(root)}:id`,
        pack.addRel(part.part, 'drawing', drawing)
      );
      place(root, node);
    }
    const target = pack.doc(drawing).root;
    const p = target.prefix;
    let id = 1;
    for (const node of target.descendants('cNvPr'))
      id = Math.max(id, Number(node.get('id')) || 0);
    id++;
    const rel = pack.addRel(drawing, 'image', media);
    const ext = `cx="${Math.round(image.transform.width * EMU)}" cy="${Math.round(image.transform.height * EMU)}"`;
    const a = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
    const r =
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    const pic = `<${p}pic><${p}nvPicPr><${p}cNvPr id="${id}" name="Picture ${id}"/><${p}cNvPicPr><a:picLocks ${a} noChangeAspect="1"/></${p}cNvPicPr></${p}nvPicPr><${p}blipFill><a:blip ${a} ${r} r:embed="${rel}"/><a:stretch ${a}><a:fillRect/></a:stretch></${p}blipFill><${p}spPr><a:xfrm ${a}><a:off x="0" y="0"/><a:ext ${ext}/></a:xfrm><a:prstGeom ${a} prst="rect"><a:avLst/></a:prstGeom></${p}spPr></${p}pic>`;
    target.append(
      xml(this.anchorXml(p, placeOf(image), pic))
    );
  }

  private syncNames(): void {
    const old = readResource<DefinedName>(this.base, RESOURCE.names);
    const now = readResource<DefinedName>(this.input.snapshot, RESOURCE.names);
    const key = (n: DefinedName) =>
      `${n.localSheetId && n.localSheetId !== 'AllDefaultWorkbook' ? n.localSheetId : ''}|${n.name.toLowerCase()}`;
    const a = new Map(Object.values(old).map((n) => [key(n), n]));
    const b = new Map(
      Object.values(now)
        .filter((n) => n?.name && n.formulaOrRefString)
        .map((n) => [key(n), n])
    );
    const workbook = this.pack.doc(this.pack.workbookPart).root;
    const all = workbook.child('sheets')!.elements();
    const parts = this.structure.sheets;
    const find = (id: string) => {
      const [sheet, name] = id.split('|');
      const owner = parts.find((s) => s.id === sheet);
      return workbook
        .child('definedNames')
        ?.elements()
        .find(
          (n) =>
            n.get('name')?.toLowerCase() === name &&
            (owner
              ? Number(n.get('localSheetId')) === all.indexOf(owner.node)
              : n.get('localSheetId') === undefined)
        );
    };
    for (const id of new Set([...a.keys(), ...b.keys()])) {
      const before = a.get(id);
      const after = b.get(id);
      if (
        before &&
        after &&
        sameFormula(before.formulaOrRefString, after.formulaOrRefString)
      )
        continue;
      const problem =
        after &&
        !before &&
        (nameProblem(after.name) ?? formulaProblem(`=${after.formulaOrRefString.replace(/^=/, '')}`));
      if (problem) {
        this.leftOut('', 'name', '', `Name ${after.name}`, problem);
        continue;
      }
      this.wrote = true;
      this.formulasChanged = true;
      const node = find(id);
      if (!after) node?.remove();
      else {
        const text = storedFormula(after.formulaOrRefString);
        if (node) node.setText(text);
        else {
          const fresh = xml(
            `<${workbook.prefix}definedName>${encodeText(text)}</${workbook.prefix}definedName>`
          );
          fresh.set('name', after.name);
          const owner = parts.find((s) => s.id === id.split('|')[0]);
          if (owner) fresh.set('localSheetId', all.indexOf(owner.node));
          this.nameList().append(fresh);
        }
      }
      this.add({
        sheetId: '',
        sheetName: 'Names',
        ref: '',
        kind: 'name',
        before: before ? `${before.name}: ${before.formulaOrRefString}` : '',
        after: after
          ? `${after.name}: ${after.formulaOrRefString}`
          : 'Name removed',
        revert: {
          type: 'definedName',
          name: (before ?? after)!.name,
          value: before ?? null
        }
      });
    }
    const list = workbook.child('definedNames');
    if (list && !list.elements().length) list.remove();
  }

  private syncOrder(isNew: boolean): void {
    const root = this.pack.doc(this.pack.workbookPart).root;
    const list = root.child('sheets')!;
    const parts = this.structure.sheets;
    const have = parts.map((s) => s.id);
    const want = this.input.snapshot.sheetOrder.filter((id) =>
      have.includes(id)
    );
    if (have.join() === want.join()) return;
    this.wrote = true;
    const before = list.elements();
    // Chart sheets hold their position; worksheets fill the other slots.
    const queue = want.map((id) => parts.find((s) => s.id === id)!.node);
    const mine = new Set(queue);
    const after = before.map((node) => (mine.has(node) ? queue.shift()! : node));
    for (const node of root.child('definedNames')?.elements() ?? []) {
      const local = node.get('localSheetId');
      if (local !== undefined)
        node.set('localSheetId', after.indexOf(before[Number(local)]!));
    }
    const view = root.path('bookViews', 'workbookView');
    const active = before[Number(view?.get('activeTab') ?? 0)];
    if (view && active) view.set('activeTab', after.indexOf(active));
    list.setChildren(after);
    if (isNew) return;
    const original = have.filter((id) => this.wasOriginal(id));
    const current = want.filter((id) => this.wasOriginal(id));
    if (original.join() !== current.join())
      this.add({
        sheetId: want[0]!,
        sheetName: 'Workbook',
        ref: '',
        kind: 'sheet',
        before: 'Sheet order as opened',
        after: 'Sheets reordered',
        revert: { type: 'order', order: original }
      });
  }

  private wasOriginal(id: string): boolean {
    return !this.changes.some(
      (c) => c.sheetId === id && c.after === 'Sheet added'
    );
  }

  /** Recalculate on open, and drop the calculation order if it's out of date. */
  private finish(): void {
    const workbook = this.pack.workbookPart;
    const root = this.pack.doc(workbook).root;
    let calc = root.child('calcPr');
    if (!calc) {
      const after = [
        'oleSize',
        'customWorkbookViews',
        'pivotCaches',
        'smartTagPr',
        'smartTagTypes',
        'webPublishing',
        'fileRecoveryPr',
        'webPublishObjects',
        'extLst'
      ];
      const next = root.elements().find((n) => after.includes(n.local));
      calc = root.insert(
        next ? root.children.indexOf(next) : root.children.length,
        xml(`<${root.prefix}calcPr/>`)
      );
    }
    calc.set('fullCalcOnLoad', 1);
    if (this.formulasChanged || this.structure.formulasChanged) {
      const rel = this.pack.rels(workbook).find((r) => r.type === 'calcChain');
      if (rel) {
        this.pack.removeRel(workbook, rel.id);
        this.pack.remove(rel.target);
      }
    }
  }
}

/** Rule settings in 1 form, so added defaults don't look like edits. */
function canonical(value: unknown): string {
  return JSON.stringify(value, (key, v: unknown) => {
    if (v === undefined || v === null || v === false) return undefined;
    if (key === 'style') return styleKey(v as CellStyle);
    if (typeof v === 'string') {
      if (/^#[0-9a-f]{6}$/i.test(v)) return v.toUpperCase();
      return v !== '' && !Number.isNaN(Number(v)) ? Number(v) : v;
    }
    if (typeof v === 'object' && !Array.isArray(v))
      return Object.fromEntries(
        Object.entries(v).sort(([a], [b]) => (a < b ? -1 : 1))
      );
    return v;
  });
}

/** A text or number condition as Excel writes it, or null for other kinds. */
function customFilter({
  filterType,
  filterInfo
}: TableFilter): { and?: boolean; rules: [operator: string, val: string][] } | null {
  if (filterType !== 'condition' || !filterInfo) return null;
  const { conditionType, compareType, expectedValue } = filterInfo;
  if (conditionType === 'string') {
    const text = String(expectedValue ?? '').replace(/[~*?]/g, '~$&');
    const rules: Record<string, [string, string]> = {
      equal: ['', text],
      notEqual: ['notEqual', text],
      contains: ['', `*${text}*`],
      notContains: ['notEqual', `*${text}*`],
      startsWith: ['', `${text}*`],
      endsWith: ['', `*${text}`]
    };
    const rule = rules[compareType];
    return rule ? { rules: [rule] } : null;
  }
  if (conditionType !== 'number') return null;
  if (Array.isArray(expectedValue)) {
    const [low, high] = expectedValue.map(Number).sort((a, b) => a - b).map(String);
    if (low === undefined || high === undefined) return null;
    if (compareType === 'between')
      return {
        and: true,
        rules: [
          ['greaterThanOrEqual', low],
          ['lessThanOrEqual', high]
        ]
      };
    return compareType === 'notBetween'
      ? {
          rules: [
            ['lessThan', low],
            ['greaterThan', high]
          ]
        }
      : null;
  }
  const value = String(expectedValue);
  if (compareType === 'equal') return { rules: [['', value]] };
  return /^(notEqual|(greater|less)Than(OrEqual)?)$/.test(compareType)
    ? { rules: [[compareType, value]] }
    : null;
}

function relPrefix(root: XmlNode): string {
  const uri =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const strict = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
  for (const [name, value] of root.attributes())
    if ((value === uri || value === strict) && name.startsWith('xmlns:'))
      return name.slice(6);
  root.set('xmlns:r', uri);
  return 'r';
}

function tidyList(block: XmlNode, item: string): void {
  const count = block.elements(item).length;
  if (count) block.set('count', count);
  else block.remove();
}

/** The <col> for 1 column, split out of a range when needed. */
function columnNode(root: XmlNode, column: number, width: number): XmlNode {
  const p = root.prefix;
  const block =
    root.child('cols') ?? place(root, xml(`<${p}cols></${p}cols>`));
  const n = column + 1;
  for (const node of block.elements('col')) {
    const min = Number(node.get('min'));
    const max = Number(node.get('max'));
    if (n < min || n > max) continue;
    if (min === max) return node;
    const source = node.serialize();
    if (n > min) {
      const left = xml(source);
      left.set('max', n - 1);
      block.insert(block.children.indexOf(node), left);
    }
    if (n < max) {
      const right = xml(source);
      right.set('min', n + 1);
      block.insertAfter(right, node);
    }
    node.set('min', n);
    node.set('max', n);
    return node;
  }
  const fresh = xml(
    `<${p}col min="${n}" max="${n}" width="${pixelsToWidth(width)}"/>`
  );
  const next = block.elements('col').find((c) => Number(c.get('min')) > n);
  return block.insert(
    next ? block.children.indexOf(next) : block.children.length,
    fresh
  );
}

const EMPTY_VML =
  '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype></xml>';

function addNoteShape(vml: string, row: number, column: number): string {
  let id = 1024;
  for (const m of vml.matchAll(/_x0000_s(\d+)/g))
    id = Math.max(id, Number(m[1]));
  const anchor = [
    column + 1,
    15,
    Math.max(0, row - 1),
    10,
    column + 3,
    15,
    row + 4,
    4
  ].join(', ');
  const shape = `<v:shape id="_x0000_s${id + 1}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:2pt;width:144pt;height:72pt;z-index:${id - 1022};visibility:hidden" fillcolor="#fffde8" o:insetmode="auto"><v:fill color2="#fffde8"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${column}</x:Column></x:ClientData></v:shape>`;
  return vml.replace(/<\/xml>\s*$/, `${shape}</xml>`);
}

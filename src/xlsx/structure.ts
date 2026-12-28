import type { OfficePackage, SheetPart } from './package';
import { sheetParts } from './package';
import {
  applyOpToFormula,
  cellName,
  mapIndex,
  mapRange,
  offsetFormula,
  parseRange,
  parseSqref,
  rangeName,
  renameSheetInFormula,
  sqrefName,
  type Range,
  type StructuralOp
} from './refs';
import {
  attribute,
  innerElement,
  setAttribute,
  SheetData,
  type RawCell
} from './sheet-data';
import { decodeXml, encodeText, type XmlNode, xml } from './xml';

/**
 * Moves everything that points at a cell when rows, columns, or sheets change:
 * formulas, names, tables, rules, notes, drawings, charts, and pivot tables.
 */
export class WorkbookStructure {
  private data = new Map<string, SheetData>();
  formulasChanged = false;

  constructor(
    readonly pack: OfficePackage,
    readonly ids: Map<string, string>
  ) {}

  get sheets(): SheetPart[] {
    return sheetParts(this.pack, this.ids);
  }

  root(sheet: SheetPart): XmlNode {
    return this.pack.doc(sheet.part).root;
  }

  sheetData(sheet: SheetPart): SheetData {
    let data = this.data.get(sheet.part);
    if (!data) {
      const root = this.root(sheet);
      data = new SheetData(root.child('sheetData')?.raw ?? '', root.prefix);
      this.data.set(sheet.part, data);
    }
    return data;
  }

  /** Puts changed cells back into their worksheet parts. */
  flush(): void {
    for (const [part, data] of this.data) {
      if (!data.changed || !this.pack.has(part)) continue;
      this.pack.doc(part).root.child('sheetData')!.setRaw(data.serialize());
      data.changed = false;
      this.data.delete(part);
    }
  }

  private partsLike(pattern: RegExp): string[] {
    return this.pack.zip.names().filter((name) => pattern.test(name));
  }

  /** Calls `map` for every formula in the workbook and keeps its answer. */
  private mapFormulas(
    map: (formula: string, host: string) => string,
    options: { unshare: (sheet: SheetPart, masters: string[]) => boolean }
  ): void {
    for (const sheet of this.sheets) {
      const root = this.root(sheet);
      const data = this.sheetData(sheet);
      const p = data.prefix;
      const rows = data.rows.filter((row) =>
        (row.raw ?? row.body).includes(`<${p}f`) || row.raw === null
      );
      const masters: string[] = [];
      for (const row of rows)
        for (const cell of data.cells(row)) {
          const f = innerElement(cell.inner, `${p}f`);
          if (f?.text && attribute(f.attrs, 't') === 'shared')
            masters.push(decodeXml(f.text));
        }
      if (masters.length && options.unshare(sheet, masters)) unshare(data);
      for (const row of rows)
        for (const cell of data.cells(row)) {
          if (!cell.inner.includes(`<${p}f`)) continue;
          const f = innerElement(cell.inner, `${p}f`);
          if (!f?.text) continue;
          const before = decodeXml(f.text);
          const after = map(before, sheet.name);
          if (after === before) continue;
          data.touch(row);
          setFormula(cell, p, f.attrs, after);
          this.formulasChanged = true;
        }
      const mapText = (node: XmlNode) => {
        const before = node.text;
        const after = map(before, sheet.name);
        if (after !== before) node.setText(after);
      };
      for (const block of root.elements()) {
        if (
          !['conditionalFormatting', 'dataValidations', 'extLst'].includes(
            block.local
          )
        )
          continue;
        for (const node of block.descendants())
          if (/^(formula|formula1|formula2|f)$/.test(node.local) &&
            !node.elements().length)
            mapText(node);
      }
      for (const link of root.child('hyperlinks')?.elements() ?? []) {
        const location = link.get('location');
        if (!location || link.getLocal('id')) continue;
        const after = map(location, sheet.name);
        if (after !== location) link.set('location', after);
      }
      for (const rel of this.pack.rels(sheet.part)) {
        if (rel.type !== 'table' || !this.pack.has(rel.target)) continue;
        for (const node of this.pack.doc(rel.target).root.descendants())
          if (/^(calculatedColumnFormula|totalsRowFormula)$/.test(node.local))
            mapText(node);
      }
    }
    const workbook = this.pack.doc(this.pack.workbookPart).root;
    for (const node of workbook.child('definedNames')?.elements() ?? []) {
      const before = node.text;
      const after = map(before, '');
      if (after !== before) node.setText(after);
    }
    for (const part of this.partsLike(/charts?(ex)?\/chart[^/]*\.xml$/i))
      for (const node of this.pack.doc(part).root.descendants('f')) {
        const before = node.text;
        const after = map(before, '');
        if (after !== before) node.setText(after);
      }
  }

  renameSheet(sheet: SheetPart, name: string): void {
    const from = sheet.name;
    this.mapFormulas((f) => renameSheetInFormula(f, from, name), {
      unshare: () => false
    });
    sheet.node.set('name', name);
    for (const source of this.pivotSources())
      if (source.get('sheet')?.toLowerCase() === from.toLowerCase())
        source.set('sheet', name);
  }

  private pivotSources(): XmlNode[] {
    return this.partsLike(
      /pivotCache\/pivotCacheDefinition[^/]*\.xml$/i
    ).flatMap((part) => {
      const node = this.pack
        .doc(part)
        .root.path('cacheSource', 'worksheetSource');
      return node ? [node] : [];
    });
  }

  addSheet(id: string, name: string): SheetPart {
    const pack = this.pack;
    const workbook = pack.workbookPart;
    const root = pack.doc(workbook).root;
    const folder = `${workbook.split('/').slice(0, -1).join('/')}/worksheets`;
    const part = pack.freeName(folder, 'sheet', 'xml');
    pack.add(
      part,
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'
    );
    pack.setContentType(
      part,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
    );
    const relId = pack.addRel(workbook, 'worksheet', part);
    const list = root.child('sheets')!;
    const next =
      Math.max(0, ...list.elements().map((n) => Number(n.get('sheetId')))) + 1;
    const r =
      list
        .elements()
        .flatMap((n) => n.attributes())
        .find(([key]) => key.endsWith(':id'))?.[0]
        .split(':')[0] ??
      root
        .attributes()
        .find(([, v]) => /officeDocument\/.*relationships$/.test(v))?.[0]
        .split(':')[1] ??
      'r';
    const node = xml(`<${root.prefix}sheet/>`);
    node.set('name', name);
    node.set('sheetId', next);
    node.set(`${r}:id`, relId);
    if (!root.get(`xmlns:${r}`))
      node.set(
        `xmlns:${r}`,
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
      );
    list.append(node);
    this.ids.set(part, id);
    return this.sheets.find((s) => s.part === part)!;
  }

  removeSheet(sheet: SheetPart): void {
    const pack = this.pack;
    const workbook = pack.workbookPart;
    const root = pack.doc(workbook).root;
    const name = sheet.name;
    const all = root.child('sheets')!.elements();
    const index = all.indexOf(sheet.node);
    this.mapFormulas((f) => renameSheetInFormula(f, name, null), {
      unshare: () => false
    });
    const names = root.child('definedNames');
    for (const node of names?.elements() ?? []) {
      const local = node.get('localSheetId');
      if (local === undefined) continue;
      if (Number(local) === index) node.remove();
      else if (Number(local) > index) node.set('localSheetId', Number(local) - 1);
    }
    if (names && !names.elements().length) names.remove();
    const view = root.path('bookViews', 'workbookView');
    for (const attr of ['activeTab', 'firstSheet']) {
      const value = Number(view?.get(attr) ?? 0);
      if (value >= index && value > 0) view!.set(attr, value - 1);
    }
    const rel = pack
      .rels(workbook)
      .find((r) => r.id === sheet.node.getLocal('id'));
    rel?.node.remove();
    sheet.node.remove();
    this.removeTree(sheet.part);
    this.data.delete(sheet.part);
    this.formulasChanged = true;
  }

  /** Removes a part and whatever only it was using. */
  removeTree(part: string): void {
    const pack = this.pack;
    const targets = pack
      .rels(part)
      .filter((r) => !r.external)
      .map((r) => r.target);
    pack.remove(part);
    for (const target of targets)
      if (pack.has(target) && !this.isUsed(target)) this.removeTree(target);
  }

  isUsed(part: string): boolean {
    return this.pack.zip.names().some((name) => {
      const m = /^(.*?)_rels\/([^/]*)\.rels$/.exec(name);
      if (!m) return false;
      const owner = m[1]! + m[2]!;
      return (
        (owner === '' || this.pack.has(owner)) &&
        this.pack.rels(owner).some((r) => !r.external && r.target === part)
      );
    });
  }

  apply(op: StructuralOp): void {
    const target = this.sheets.find((s) => s.id === op.sheet);
    if (!target) return;
    this.mapFormulas((f, host) => applyOpToFormula(f, host, target.name, op), {
      unshare: (sheet, masters) =>
        sheet.id === target.id ||
        masters.some((m) => m.toLowerCase().includes(target.name.toLowerCase()))
    });
    this.formulasChanged = true;
    const data = this.sheetData(target);
    const map = (index: number) => mapIndex(index, op);
    if (op.axis === 'row') data.remapRows(map);
    else data.remapColumns(map);
    data.changed = true;
    this.mapArrayRanges(data, op);
    this.mapWorksheet(target, op);
    for (const rel of this.pack.rels(target.part)) {
      if (rel.external || !this.pack.has(rel.target)) continue;
      if (rel.type === 'table') this.mapTable(target, rel.target, rel.id, op);
      else if (rel.type === 'comments' || rel.type === 'threadedComment')
        this.mapComments(rel.target, op);
      else if (rel.type === 'vmlDrawing') this.mapVml(rel.target, op);
      else if (rel.type === 'drawing') this.mapDrawing(rel.target, op);
      else if (rel.type === 'pivotTable') {
        const location = this.pack.doc(rel.target).root.child('location');
        const range = location && mapRange(parseRange(location.get('ref')!), op);
        if (range) location.set('ref', rangeName(range));
      }
    }
    for (const source of this.pivotSources()) {
      const ref = source.get('ref');
      if (
        !ref ||
        source.get('sheet')?.toLowerCase() !== target.name.toLowerCase()
      )
        continue;
      const range = mapRange(parseRange(ref), op);
      if (range) source.set('ref', rangeName(range));
    }
  }

  private mapArrayRanges(data: SheetData, op: StructuralOp): void {
    const p = data.prefix;
    for (const row of data.rows)
      for (const cell of row.raw === null || row.raw.includes(' ref=')
        ? data.cells(row)
        : []) {
        const f = cell.inner.includes(`<${p}f`)
          ? innerElement(cell.inner, `${p}f`)
          : null;
        const ref = f && attribute(f.attrs, 'ref');
        if (!f || !ref) continue;
        const range = mapRange(parseRange(ref), op);
        const after = range ? rangeName(range) : ref;
        if (after === ref) continue;
        data.touch(row);
        setFormula(
          cell,
          p,
          setAttribute(f.attrs, 'ref', after),
          decodeXml(f.text)
        );
      }
  }

  private mapWorksheet(sheet: SheetPart, op: StructuralOp): void {
    const root = this.root(sheet);
    const mapList = (sqref: string) =>
      sqrefName(
        parseSqref(sqref).flatMap((range) => {
          const mapped = mapRange(range, op);
          return mapped ? [mapped] : [];
        })
      );
    for (const block of root.elements()) {
      switch (block.local) {
        case 'sheetData':
        case 'drawing':
        case 'legacyDrawing':
          break;
        case 'dimension':
          block.set('ref', mapList(block.get('ref') ?? 'A1') || 'A1');
          break;
        case 'cols':
          if (op.axis === 'column') mapColumns(block, op);
          break;
        case 'sheetViews':
          for (const node of block.descendants('selection')) {
            const cell = node.get('activeCell');
            const list = mapList(node.get('sqref') ?? 'A1');
            const active = cell ? mapList(cell) : '';
            node.set('sqref', active && list ? list : 'A1');
            node.set('activeCell', active && list ? active : 'A1');
          }
          break;
        case 'rowBreaks':
        case 'colBreaks':
          if ((block.local === 'rowBreaks') !== (op.axis === 'row')) break;
          for (const node of block.elements('brk')) {
            const id = mapIndex(Number(node.get('id')), op);
            if (id === null) node.remove();
            else node.set('id', id);
          }
          block.set('count', block.elements('brk').length);
          block.set('manualBreakCount', block.elements('brk').length);
          if (!block.elements('brk').length) block.remove();
          break;
        default:
          this.mapBlock(block, mapList);
      }
    }
  }

  private mapBlock(block: XmlNode, mapList: (sqref: string) => string): void {
    const visit = (node: XmlNode): void => {
      for (const attr of ['ref', 'sqref'] as const) {
        const value = node.get(attr);
        if (value === undefined) continue;
        const mapped = mapList(value);
        if (!mapped) {
          node.remove();
          return;
        }
        // A merge of 1 cell isn't a merge, and Excel repairs files with one.
        if (node.local === 'mergeCell' && !mapped.includes(':')) {
          node.remove();
          return;
        }
        if (mapped !== value) node.set(attr, mapped);
      }
      for (const child of node.elements()) visit(child);
      if (node.local !== 'sqref' || node.elements().length) return;
      // Extended rules keep their range in an element.
      const mapped = mapList(node.text);
      if (mapped) node.setText(mapped);
      else node.parent?.remove();
    };
    visit(block);
    const list = {
      mergeCells: 'mergeCell',
      dataValidations: 'dataValidation',
      hyperlinks: 'hyperlink'
    }[block.local];
    if (!list || !block.parent) return;
    const left = block.elements(list).length;
    if (!left) block.remove();
    else if (block.get('count')) block.set('count', left);
  }

  private mapTable(
    sheet: SheetPart,
    part: string,
    relId: string,
    op: StructuralOp
  ): void {
    const root = this.pack.doc(part).root;
    const before = parseRange(root.get('ref') ?? 'A1');
    const range = mapRange(before, op);
    const headerGone =
      op.type === 'remove' &&
      op.axis === 'row' &&
      root.get('headerRowCount') !== '0' &&
      mapIndex(before.startRow, op) === null;
    if (!range || headerGone) {
      this.removeTable(sheet, part, relId);
      return;
    }
    if (range.endRow === range.startRow && root.get('headerRowCount') !== '0')
      range.endRow++;
    root.set('ref', rangeName(range));
    const filter = root.child('autoFilter');
    if (filter) {
      const own = mapRange(parseRange(filter.get('ref')!), op);
      if (own) filter.set('ref', rangeName(own));
    }
    root.child('sortState')?.remove();
    if (op.axis !== 'column') return;
    const columns = root.child('tableColumns')!;
    const list = columns.elements('tableColumn');
    const placed = new Map<number, XmlNode>();
    list.forEach((node, i) => {
      const index = mapIndex(before.startColumn + i, op);
      if (index === null) node.remove();
      else placed.set(index, node);
    });
    let nextId = Math.max(0, ...list.map((n) => Number(n.get('id')))) + 1;
    const taken = new Set(
      list.map((n) => (n.get('name') ?? '').toLowerCase())
    );
    const ordered: XmlNode[] = [];
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      let node = placed.get(c);
      if (!node) {
        let n = 1;
        while (taken.has(`column${n}`)) n++;
        taken.add(`column${n}`);
        node = xml(
          `<${root.prefix}tableColumn id="${nextId++}" name="Column${n}"/>`
        );
      }
      ordered.push(node);
    }
    for (const node of filter?.elements('filterColumn') ?? []) {
      const index = mapIndex(before.startColumn + Number(node.get('colId')), op);
      if (index === null) node.remove();
      else node.set('colId', index - range.startColumn);
    }
    columns.setChildren(ordered);
    columns.set('count', ordered.length);
  }

  removeTable(sheet: SheetPart, part: string, relId: string): void {
    const root = this.root(sheet);
    const list = root.child('tableParts');
    for (const node of list?.elements() ?? [])
      if (node.getLocal('id') === relId) node.remove();
    if (list && !list.elements().length) list.remove();
    else list?.set('count', list.elements().length);
    this.pack.removeRel(sheet.part, relId);
    this.pack.remove(part);
  }

  private mapComments(part: string, op: StructuralOp): void {
    const nodes = Array.from(this.pack.doc(part).root.descendants());
    for (const node of nodes) {
      if (!/^(comment|threadedComment)$/.test(node.local)) continue;
      const ref = node.get('ref');
      if (!ref) continue;
      const mapped = mapRange(parseRange(ref), op);
      if (!mapped) node.remove();
      else node.set('ref', cellName(mapped.startRow, mapped.startColumn));
    }
  }

  private mapVml(part: string, op: StructuralOp): void {
    const before = this.pack.zip.text(part);
    const after = mapNoteShapes(before, (row, column) => {
      const mapped = mapRange(
        { startRow: row, endRow: row, startColumn: column, endColumn: column },
        op
      );
      return mapped && [mapped.startRow, mapped.startColumn];
    });
    if (after !== before) this.pack.zip.write(part, after);
  }

  private mapDrawing(part: string, op: StructuralOp): void {
    const tag = op.axis === 'row' ? 'row' : 'col';
    for (const anchor of this.pack.doc(part).root.elements()) {
      if (
        !/^(twoCellAnchor|oneCellAnchor)$/.test(anchor.local) ||
        anchor.get('editAs') === 'absolute'
      )
        continue;
      const from = anchor.child('from')?.child(tag);
      const to = anchor.child('to')?.child(tag);
      if (!from) continue;
      const start = Number(from.text);
      const mapped = mapIndex(start, op);
      const next = mapped ?? op.at;
      if (next !== start) from.setText(String(next));
      if (mapped === null)
        anchor.child('from')?.child(`${tag}Off`)?.setText('0');
      if (!to) continue;
      const end = Number(to.text);
      if (anchor.get('editAs') === 'oneCell') {
        to.setText(String(end + next - start));
        continue;
      }
      const last = mapIndex(end, op);
      if ((last ?? op.at) !== end) to.setText(String(last ?? op.at));
      if (last === null) anchor.child('to')?.child(`${tag}Off`)?.setText('0');
    }
  }
}

/** Turns shared formulas into 1 formula per cell. */
export function unshare(data: SheetData): void {
  const p = data.prefix;
  const masters = new Map<string, { text: string; row: number; col: number }>();
  for (const row of data.rows) {
    if (!(row.raw ?? '').includes('shared') && row.raw !== null) continue;
    for (const cell of data.cells(row)) {
      const f = cell.inner.includes(`<${p}f`)
        ? innerElement(cell.inner, `${p}f`)
        : null;
      if (!f || attribute(f.attrs, 't') !== 'shared') continue;
      const si = attribute(f.attrs, 'si') ?? '';
      let text = decodeXml(f.text);
      if (text) masters.set(si, { text, row: row.index, col: cell.column });
      else {
        const master = masters.get(si);
        if (!master) continue;
        text = offsetFormula(
          master.text,
          row.index - master.row,
          cell.column - master.col
        );
      }
      const attrs = ['t', 'si', 'ref'].reduce(
        (all, name) => setAttribute(all, name, undefined),
        f.attrs
      );
      data.touch(row);
      setFormula(cell, p, attrs, text);
    }
  }
}

export function setFormula(
  cell: RawCell,
  p: string,
  attrs: string,
  formula: string
): void {
  const start = cell.inner.indexOf(`<${p}f`);
  const close = cell.inner.indexOf(`</${p}f>`, start);
  const end =
    close < 0
      ? cell.inner.indexOf('/>', start) + 2
      : close + p.length + 4;
  cell.inner = `${cell.inner.slice(0, start)}<${p}f${attrs}>${encodeText(formula)}</${p}f>${cell.inner.slice(end)}`;
}

function mapColumns(block: XmlNode, op: StructuralOp): void {
  const edges = [op.at, op.at + op.count, op.to ?? op.at];
  const segments: { start: number; node: XmlNode }[] = [];
  for (const node of block.elements('col')) {
    let start = Number(node.get('min')) - 1;
    const end = Number(node.get('max')) - 1;
    const cuts = edges
      .filter((e) => e > start && e <= end)
      .sort((a, b) => a - b);
    for (const cut of [...new Set(cuts), end + 1]) {
      const from = mapIndex(start, op);
      const to = mapIndex(cut - 1, op);
      if (from !== null && to !== null && from <= 16383) {
        const copy = xml(node.serialize());
        copy.set('min', from + 1);
        copy.set('max', Math.min(16384, to + 1));
        segments.push({ start: from, node: copy });
      }
      start = cut;
    }
  }
  segments.sort((a, b) => a.start - b.start);
  if (segments.length) block.setChildren(segments.map((s) => s.node));
  else block.remove();
}

/** Rewrites the cell a legacy note shape belongs to; null removes it. */
export function mapNoteShapes(
  vml: string,
  map: (row: number, column: number) => [number, number] | null
): string {
  return vml.replace(/<v:shape\s[\s\S]*?<\/v:shape>/g, (shape) => {
    if (!/ObjectType="Note"/.test(shape)) return shape;
    const row = Number(/<x:Row>\s*(\d+)/.exec(shape)?.[1] ?? NaN);
    const column = Number(/<x:Column>\s*(\d+)/.exec(shape)?.[1] ?? NaN);
    if (Number.isNaN(row) || Number.isNaN(column)) return shape;
    const mapped = map(row, column);
    if (!mapped) return '';
    if (mapped[0] === row && mapped[1] === column) return shape;
    return shape
      .replace(/(<x:Row>)\s*\d+/, `$1${mapped[0]}`)
      .replace(/(<x:Column>)\s*\d+/, `$1${mapped[1]}`)
      .replace(/(<x:Anchor>)([^<]*)/, (_, open: string, text: string) => {
        const n = text.split(',').map(Number);
        const dx = mapped[1] - column;
        const dy = mapped[0] - row;
        for (const i of [0, 4]) n[i] = Math.max(0, n[i]! + dx);
        for (const i of [2, 6]) n[i] = Math.max(0, n[i]! + dy);
        return open + n.join(', ');
      });
  });
}

/**
 * Why a change to rows, columns, or a sheet can't be made here, or null when
 * it can. Checked before the edit happens, so nothing is half done.
 */
export function blockedReason(
  op: StructuralOp | { type: 'removeSheet'; sheet: string },
  pivots: {
    name: string;
    sheetId: string;
    range: Range;
    source?: { sheet?: string; range?: Range };
  }[],
  tables: { name: string; sheetId: string; range: Range; header: boolean }[],
  sheetName: string
): string | null {
  for (const pivot of pivots) {
    const isSource =
      pivot.source?.sheet?.toLowerCase() === sheetName.toLowerCase();
    if (op.type === 'removeSheet') {
      if (pivot.sheetId === op.sheet)
        return `This sheet holds the pivot table “${pivot.name}”. Removing it here would damage the file, so do it in Excel.`;
      if (isSource)
        return `The pivot table “${pivot.name}” reads its data from this sheet. Removing the sheet would break it.`;
      continue;
    }
    if (pivot.sheetId === op.sheet && crosses(pivot.range, op))
      return `This would cut through the pivot table “${pivot.name}”. Pivot tables can’t be changed here, so do it in Excel.`;
    if (
      isSource &&
      pivot.source?.range &&
      (op.axis === 'column' || op.type === 'move'
        ? crosses(pivot.source.range, op)
        : removesHeader(pivot.source.range, op))
    )
      return `The pivot table “${pivot.name}” reads these cells. Changing its columns here would break it, so do it in Excel.`;
  }
  if (op.type !== 'removeSheet')
    for (const table of tables)
      if (
        table.sheetId === op.sheet &&
        table.header &&
        op.axis === 'row' &&
        removesHeader(table.range, op) &&
        mapRange(table.range, op)
      )
        return `Row ${table.range.startRow + 1} holds the headings of the table “${table.name}”. Remove the table first, or delete all of its rows.`;
  return null;
}

function crosses(range: Range, op: StructuralOp): boolean {
  const start = op.axis === 'row' ? range.startRow : range.startColumn;
  const end = op.axis === 'row' ? range.endRow : range.endColumn;
  if (op.type === 'insert') return op.at > start && op.at <= end;
  const hit = op.at <= end && op.at + op.count - 1 >= start;
  if (op.type === 'remove' || hit) return hit;
  return op.to! > start && op.to! <= end;
}

const removesHeader = (range: Range, op: StructuralOp) =>
  op.type !== 'insert' &&
  op.at <= range.startRow &&
  op.at + op.count > range.startRow;

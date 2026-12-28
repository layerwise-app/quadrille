import { readFileSync } from 'node:fs';
import { config } from '~/quadrille.config';
import { openWorkbook, writeWorkbook, type OpenedFile, type WriteInput } from '~/xlsx';
import { OfficePackage, resolveTarget, sheetParts } from '~/xlsx/package';
import { columnIndex, intersects, parseCell, parseRange, type StructuralOp } from '~/xlsx/refs';
import { WorkbookStructure } from '~/xlsx/structure';
import { parseXml, type XmlNode } from '~/xlsx/xml';
import { Zip } from '~/xlsx/zip';

export const file = (name: string) =>
  new Uint8Array(readFileSync(new URL(`../files/${name}.xlsx`, import.meta.url)));
export const sample = (name: string) =>
  new Uint8Array(readFileSync(new URL(`../../public/samples/${name}.xlsx`, import.meta.url)));

export const open = (bytes: Uint8Array): OpenedFile =>
  openWorkbook(bytes, { name: 'Test', limits: config.limits });

export const write = (
  original: Uint8Array,
  snapshot: OpenedFile['snapshot'],
  more: Partial<WriteInput> = {}
) => writeWorkbook({ original, snapshot, ops: [], ...more });

export function sheetNamed(opened: OpenedFile, name: string) {
  const sheet = Object.values(opened.snapshot.sheets).find((s) => s.name === name);
  if (!sheet) throw new Error(`No sheet ${name}`);
  return sheet;
}

/** What the editor holds after rows or columns were added or removed. */
export function after(original: Uint8Array, ...ops: StructuralOp[]) {
  const pack = new OfficePackage(Zip.open(original));
  const structure = new WorkbookStructure(pack, new Map());
  for (const sheet of structure.sheets) structure.ids.set(sheet.part, sheet.id);
  for (const op of ops) structure.apply(op);
  structure.flush();
  return open(pack.save());
}

/** Parts that aren't the same bytes in both files. */
export function differentParts(a: Uint8Array, b: Uint8Array): string[] {
  const [one, two] = [Zip.open(a), Zip.open(b)];
  return [...new Set([...one.names(), ...two.names()])]
    .filter((name) => {
      if (!one.has(name) || !two.has(name)) return true;
      return Buffer.compare(one.bytes(name), two.bytes(name)) !== 0;
    })
    .sort();
}

export const text = (bytes: Uint8Array, part: string) => Zip.open(bytes).text(part);

/** Values and formulas as they stand in the file, by sheet and cell. */
export function cellsIn(bytes: Uint8Array): Map<string, string> {
  const pack = new OfficePackage(Zip.open(bytes));
  const strings =
    (pack.has('xl/sharedStrings.xml')
      ? parseXml(pack.zip.text('xl/sharedStrings.xml')).root.elements('si')
      : []
    ).map(textOf);
  const out = new Map<string, string>();
  for (const sheet of sheetParts(pack)) {
    const rows = parseXml(pack.zip.text(sheet.part)).root.child('sheetData')!;
    for (const row of rows.elements('row'))
      for (const cell of row.elements('c')) {
        const value = cell.child('v')?.text ?? '';
        out.set(
          `${sheet.name}!${cell.get('r')}`,
          [
            cell.child('f') ? `=${cell.child('f')!.text}` : '',
            cell.get('t') === 's' ? strings[Number(value)] : value || textOf(cell.child('is'))
          ].join('|')
        );
      }
  }
  return out;
}

const textOf = (node?: XmlNode): string =>
  !node ? '' : node.local === 't' ? node.text : node.elements().map(textOf).join('');

const ORDER =
  'sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects controls webPublishItems tableParts extLst'.split(' ');

const repeated = (list: (string | undefined)[]) =>
  list.filter((x, i) => x !== undefined && list.indexOf(x) !== i);

/** What would make Excel offer to repair the file. Empty when it's fine. */
export function problems(bytes: Uint8Array): string[] {
  const out: string[] = [];
  const zip = Zip.open(bytes);
  const names = zip.names();
  const lower = new Set(names.map((n) => n.toLowerCase()));
  if (lower.size !== names.length) out.push('a part is there twice');
  const docs = new Map<string, XmlNode>();
  for (const name of names)
    if (/\.(xml|rels|vml)$/.test(name)) {
      try {
        docs.set(name, parseXml(zip.text(name)).root);
      } catch (error) {
        out.push(`${name}: ${String(error)}`);
      }
    }
  const types = docs.get('[Content_Types].xml')!;
  const overrides = types.elements('Override').map((n) => n.get('PartName')!.toLowerCase());
  const defaults = types.elements('Default').map((n) => n.get('Extension')!.toLowerCase());
  for (const x of [...repeated(overrides), ...repeated(defaults)]) out.push(`content type twice: ${x}`);
  for (const x of overrides) if (!lower.has(x.slice(1))) out.push(`content type for a missing part: ${x}`);
  for (const name of names)
    if (
      name !== '[Content_Types].xml' &&
      !overrides.includes(`/${name.toLowerCase()}`) &&
      !defaults.includes(name.split('.').at(-1)!.toLowerCase())
    )
      out.push(`no content type: ${name}`);

  for (const [name, root] of docs) {
    if (!name.endsWith('.rels')) continue;
    const owner = name.replace(/_rels\/([^/]*)\.rels$/, '$1');
    if (owner && !lower.has(owner.toLowerCase())) out.push(`${name} belongs to no part`);
    const ids = root.elements().map((r) => r.get('Id'));
    for (const id of repeated(ids)) out.push(`${name}: ${id} twice`);
    for (const rel of root.elements()) {
      const target = rel.get('Target') ?? '';
      if (rel.get('TargetMode') === 'External' || !target || target.startsWith('#')) continue;
      if (!lower.has(resolveTarget(owner, target).toLowerCase())) out.push(`${name}: ${target} is missing`);
    }
    if (docs.has(owner))
      for (const [, id] of zip.text(owner).matchAll(/\br:(?:id|embed|link|pict)="([^"]+)"/g))
        if (!ids.includes(id)) out.push(`${owner}: ${id} leads nowhere`);
  }

  out.push(...tableProblems(bytes, docs), ...nameProblems(docs));

  const tableIds: (string | undefined)[] = [];
  for (const [name, root] of docs) {
    if (root.local === 'table') tableIds.push(root.get('id'));
    if (root.local === 'wsDr') {
      const ids: (string | undefined)[] = [];
      const walk = (node: XmlNode) => {
        if (node.local === 'cNvPr') ids.push(node.get('id'));
        node.elements().forEach(walk);
      };
      walk(root);
      for (const id of repeated(ids)) out.push(`${name}: shape ${id} twice`);
    }
    if (root.local !== 'worksheet') continue;
    const order = root.elements().map((n) => ORDER.indexOf(n.local));
    if (order.some((x, i) => x < (order[i - 1] ?? 0))) out.push(`${name}: elements out of order`);
    for (const x of repeated(root.elements().map((n) => n.local)))
      if (x !== 'conditionalFormatting') out.push(`${name}: ${x} twice`);
    for (const list of ['mergeCells', 'dataValidations', 'hyperlinks', 'tableParts']) {
      const node = root.child(list);
      if (!node) continue;
      if (!node.elements().length) out.push(`${name}: ${list} is empty`);
      const said = node.get('count');
      if (said && Number(said) !== node.elements().length) out.push(`${name}: ${list} is counted wrong`);
    }
    let lastRow = 0;
    for (const row of root.child('sheetData')!.elements('row')) {
      const at = Number(row.get('r'));
      if (at <= lastRow) out.push(`${name}: row ${at} out of order`);
      lastRow = at;
      let lastColumn = -1;
      for (const cell of row.elements('c')) {
        const [r, c] = parseCell(cell.get('r')!);
        if (r !== at - 1 || c <= lastColumn) out.push(`${name}: ${cell.get('r')} out of order`);
        lastColumn = c;
      }
    }
  }
  for (const id of repeated(tableIds)) out.push(`table ${id} twice`);
  return out;
}

/** Tables as Excel wants them: apart, over plain cells, with equal headings. */
function tableProblems(bytes: Uint8Array, docs: Map<string, XmlNode>): string[] {
  const out: string[] = [];
  const pack = new OfficePackage(Zip.open(bytes));
  const cells = cellsIn(bytes);
  for (const sheet of sheetParts(pack)) {
    const root = docs.get(sheet.part)!;
    const merges = (root.child('mergeCells')?.elements() ?? []).map((m) => m.get('ref')!);
    merges.forEach((ref, i) => {
      if (merges.slice(0, i).some((m) => intersects(parseRange(m), parseRange(ref))))
        out.push(`${sheet.name}: merged cells ${ref} overlap others`);
    });
    const blocked = [...merges, root.child('autoFilter')?.get('ref')].filter((x) => x !== undefined);
    for (const rel of pack.rels(sheet.part)) {
      if (rel.type !== 'table') continue;
      const table = docs.get(rel.target)!;
      const ref = table.get('ref')!;
      const range = parseRange(ref);
      const name = table.get('displayName')!;
      for (const other of blocked)
        if (intersects(parseRange(other), range)) out.push(`${sheet.name}: table ${name} meets ${other}`);
      blocked.push(ref);
      const header = table.get('headerRowCount') !== '0';
      const totals = Number(table.get('totalsRowCount') ?? 0);
      if (range.endRow - range.startRow + 1 <= (header ? 1 : 0) + totals)
        out.push(`${sheet.name}: table ${name} has no row of data`);
      const columns = table.child('tableColumns')!.elements('tableColumn').map((c) => c.get('name')!);
      if (columns.length !== range.endColumn - range.startColumn + 1)
        out.push(`${sheet.name}: table ${name} counts its columns wrong`);
      if (columns.some((c) => !c)) out.push(`${sheet.name}: table ${name} has an empty column name`);
      for (const twice of repeated(columns.map((c) => c.toLowerCase())))
        out.push(`${sheet.name}: table ${name} has ${twice} twice`);
      if (!header) continue;
      columns.forEach((column, i) => {
        const at = `${sheet.name}!${columnLetters(range.startColumn + i)}${range.startRow + 1}`;
        const plain = (t = '') => t.replace(/_x000a_|&#10;|\s/gi, '').replace(/&amp;/g, '&');
        if (plain(cells.get(at)) !== `|${plain(column)}`)
          out.push(`${at} says ${cells.get(at)} and its column ${column}`);
      });
    }
  }
  return out;
}

const columnLetters = (index: number): string =>
  (index > 25 ? columnLetters(Math.floor(index / 26) - 1) : '') + String.fromCharCode(65 + (index % 26));

function nameProblems(docs: Map<string, XmlNode>): string[] {
  const out: string[] = [];
  const root = docs.get('xl/workbook.xml');
  if (!root) return out;
  const sheets = root.child('sheets')!.elements().map((s) => s.get('name')!);
  for (const name of repeated(sheets.map((s) => s.toLowerCase()))) out.push(`sheet ${name} twice`);
  for (const name of sheets)
    if (!name || name.replace(/&\w+;/g, '&').length > 31 || /[\\/?*[\]:]|^'|'$/.test(name))
      out.push(`sheet name ${name}`);
  const names = [
    ...(root.child('definedNames')?.elements() ?? []).map((n) => [n.get('localSheetId') ?? '', n.get('name')!] as const),
    ...[...docs.values()].filter((d) => d.local === 'table').map((d) => ['', d.get('displayName')!] as const)
  ];
  for (const twice of repeated(names.map((n) => n.join('|').toLowerCase()))) out.push(`name ${twice} twice`);
  for (const [, name] of names) {
    const cell = /^([a-z]{1,3})\d+$/i.exec(name);
    if (!/^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u.test(name) || (cell && columnIndex(cell[1]!) < 16384))
      out.push(`name ${name}`);
  }
  return out;
}

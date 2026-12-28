import { cellFormula, cellLink, plainValue, sharedMasters } from './cells';
import { formulaProblem } from './formula-check';
import { isFormat } from './number-format';
import { cellName, columnIndex, intersects, MAX_COL, MAX_ROW, rangeName, type Range } from './refs';
import {
  readResource,
  RESOURCE,
  type Cell,
  type CfRule,
  type DefinedName,
  type DvRule,
  type Filter,
  type Pivot,
  type Snapshot,
  type Table,
  type Tables
} from './types';

/*
 * What Excel doesn't allow in a workbook, though the editor would. A file that
 * breaks 1 of these rules opens as "repaired". The editor stops such changes,
 * and the writer checks them again.
 */

export const MAX_TEXT = 32_767;
export const MAX_SHEET_NAME = 31;
export const MAX_LINK = 2_079;
/** 409.5 points and 255 characters, in pixels */
export const MAX_ROW_HEIGHT = 546;
export const MAX_COLUMN_WIDTH = 1790;

export type Problem = {
  /** Stays the same while the workbook is edited, so old ones can be told */
  key: string;
  message: string;
};

export type SheetFacts = {
  id: string;
  name: string;
  hidden: boolean;
  merges: Range[];
  tables: (Pick<Table, 'id' | 'name' | 'range' | 'options'> & { headings: Heading[] })[];
  pivots: { name: string; range: Range }[];
  filter?: Range;
};
type Heading = { text: string; formula: boolean };
export type BookFacts = {
  sheets: SheetFacts[];
  names: { name: string; localSheetId?: string }[];
};

/** Everything the rules about sheets, tables, merges, and names look at. */
export function factsOf(
  snapshot: Snapshot,
  pivots: Pick<Pivot, 'name' | 'sheetId' | 'range'>[] = []
): BookFacts {
  const tables = readResource<Tables>(snapshot, RESOURCE.tables);
  const filters = readResource<Filter>(snapshot, RESOURCE.filters);
  return {
    sheets: snapshot.sheetOrder.flatMap((id) => {
      const sheet = snapshot.sheets[id];
      if (!sheet) return [];
      const list = tables[id]?.tables ?? [];
      const masters = list.length ? sharedMasters(sheet) : new Map();
      return [
        {
          id,
          name: sheet.name,
          hidden: sheet.hidden === 1,
          merges: sheet.mergeData ?? [],
          tables: list.map((table) => ({
            ...table,
            headings:
              table.options?.showHeader === false
                ? []
                : Array.from(
                    { length: table.range.endColumn - table.range.startColumn + 1 },
                    (_, i) => {
                      const { startRow } = table.range;
                      const column = table.range.startColumn + i;
                      const cell = sheet.cellData[startRow]?.[column];
                      return {
                        // An empty heading shows the column's own name.
                        text:
                          String(plainValue(cell).value) ||
                          (table.columns[i]?.displayName ?? ''),
                        formula: !!cellFormula(cell, startRow, column, masters)
                      };
                    }
                  )
          })),
          pivots: pivots.filter((p) => p.sheetId === id),
          filter: filters[id]?.ref
        }
      ];
    }),
    names: Object.values(readResource<DefinedName>(snapshot, RESOURCE.names)).filter(
      (n) => n?.name
    )
  };
}

const plainRange = ({ startRow, startColumn, endRow, endColumn }: Range) =>
  rangeName({ startRow, startColumn, endRow, endColumn });

/** Everything in a workbook's structure that Excel wouldn't accept. */
export function problemsIn({ sheets, names }: BookFacts): Problem[] {
  const out: Problem[] = [];
  const add = (key: string, message: string) => out.push({ key, message });
  sheets.forEach((sheet, i) => {
    const problem = sheetNameProblem(
      sheet.name,
      sheets.slice(0, i).map((s) => s.name)
    );
    if (problem) add(`sheet:${sheet.id}`, problem);
    sheet.tables.forEach((table, n) => {
      const { id, name, range, options, headings } = table;
      const merge = sheet.merges.find((m) => intersects(m, range));
      if (merge)
        add(
          `merge:${id}`,
          `Excel doesn’t allow merged cells in a table. ${plainRange(merge)} and the table “${name}” overlap.`
        );
      const other = sheet.tables.slice(0, n).find((t) => intersects(t.range, range));
      if (other)
        add(
          `tables:${[id, other.id].sort().join()}`,
          `“${name}” and “${other.name}” would overlap. Excel doesn’t allow a table on top of another.`
        );
      const pivot = sheet.pivots.find((p) => intersects(p.range, range));
      if (pivot)
        add(
          `pivot:${id}`,
          `“${name}” would cover the pivot table “${pivot.name}”. Excel doesn’t allow a table there.`
        );
      if (sheet.filter && intersects(sheet.filter, range))
        add(
          `filter:${id}`,
          `The sheet’s filter and the table “${name}” overlap, which Excel doesn’t allow. Use the filter arrows of the table instead.`
        );
      const own = (options?.showHeader === false ? 0 : 1) + (options?.showFooter ? 1 : 0);
      if (range.endRow - range.startRow + 1 <= own)
        add(`rows:${id}`, 'A table needs at least 1 row of data under its headings.');
      const at = (column: number) => cellName(range.startRow, range.startColumn + column);
      const empty = headings.findIndex((h) => !h.text.trim());
      if (empty >= 0)
        add(
          `heading:${id}`,
          `${at(empty)} is empty. Excel needs a heading for each column of a table.`
        );
      const formula = headings.findIndex((h) => h.formula);
      if (formula >= 0)
        add(
          `formula:${id}`,
          `${at(formula)} is a formula. Excel doesn’t allow formulas in the headings of a table.`
        );
      const long = headings.findIndex((h) => h.text.length > 255);
      if (long >= 0)
        add(`long:${id}`, `${at(long)} is too long. A heading of a table can have 255 characters in Excel.`);
      const texts = headings.map((h) => h.text.toLowerCase());
      const twice = texts.findIndex((text, k) => text.trim() && texts.indexOf(text) < k);
      if (twice >= 0)
        add(
          `twice:${id}`,
          `Another column of this table is already called “${headings[twice]!.text}”. Excel needs a different heading for each.`
        );
    });
  });
  if (sheets.length && sheets.every((s) => s.hidden))
    add('hidden', 'Excel needs at least 1 sheet that isn’t hidden.');
  const taken = new Map<string, string>();
  for (const { id, name } of sheets.flatMap((s) => s.tables)) {
    const problem = nameProblem(name);
    const key = name.toLowerCase();
    if (problem) add(`name:${id}`, problem);
    else if (taken.has(key)) add(`name:${id}`, sameName(name));
    taken.set(key, name);
  }
  const defined = new Set<string>();
  for (const { name, localSheetId = '' } of names) {
    const scope = localSheetId === 'AllDefaultWorkbook' ? '' : localSheetId;
    const key = `${scope}|${name.toLowerCase()}`;
    const problem = /^_xl(nm|fn|pm|ws)\./i.test(name) ? null : nameProblem(name);
    if (problem) add(`defined:${key}`, problem);
    else if (defined.has(key) || (!scope && taken.has(name.toLowerCase())))
      add(`defined:${key}`, sameName(name));
    defined.add(key);
  }
  return out;
}

const sameName = (name: string) =>
  `The name “${name}” is already used in this workbook. Choose another.`;

/** Merged ranges that share cells. */
export function mergeProblem(merges: Range[]): Problem | null {
  const sorted = [...merges].sort((a, b) => a.startRow - b.startRow);
  let open: Range[] = [];
  for (const range of sorted) {
    open = open.filter((m) => m.endRow >= range.startRow);
    const other = open.find((m) => intersects(m, range));
    if (other)
      return {
        key: 'merges',
        message: `${plainRange(other)} is merged already, and Excel doesn’t allow merged cells that overlap.`
      };
    open.push(range);
  }
  return null;
}

/** Why Excel wouldn't take a sheet's name, or null. */
export function sheetNameProblem(name: string, others: string[]): string | null {
  if (!name.trim()) return 'A sheet needs a name.';
  if (name.length > MAX_SHEET_NAME)
    return `A sheet’s name can have 31 characters. This one has ${name.length}.`;
  if (/[\\/?*[\]:]/.test(name))
    return 'A sheet’s name can’t contain \\ / ? * [ ] or :';
  // eslint-disable-next-line no-control-regex
  if (/[\u0000-\u001f]/.test(name)) return 'A sheet’s name has to fit on 1 line.';
  if (/^'|'$/.test(name)) return 'A sheet’s name can’t start or end with an apostrophe.';
  if (/^history$/i.test(name)) return 'Excel keeps the sheet name “History” for itself. Choose another.';
  const same = others.find((other) => other.toLowerCase() === name.toLowerCase());
  return same ? `Another sheet is already called “${same}”.` : null;
}

/** Whether Excel would read a name as a cell, such as Q1 or R2C3. */
export function looksLikeCell(name: string): boolean {
  const cell = /^([a-z]{1,3})(\d+)$/i.exec(name);
  if (cell)
    return (
      columnIndex(cell[1]!) <= MAX_COL &&
      Number(cell[2]) >= 1 &&
      Number(cell[2]) <= MAX_ROW + 1
    );
  return /^(r\d*|c\d*|r\d*c\d*)$/i.test(name);
}

/** Why Excel wouldn't take a name for cells or for a table, or null. */
export function nameProblem(name: string): string | null {
  if (!name) return 'A name can’t be empty.';
  if (name.length > 255) return 'A name can have 255 characters.';
  if (looksLikeCell(name))
    return `“${name}” looks like the address of a cell. Choose another name, such as “${name}_total”.`;
  if (/^(true|false)$/i.test(name)) return `Excel keeps “${name}” for itself. Choose another name.`;
  if (!/^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\?]*$/u.test(name))
    return `“${name}” can’t be a name. Start with a letter or _, and use only letters, numbers, periods, and _.`;
  return null;
}

/** Why Excel wouldn't take what a cell holds, or null. */
export function cellProblem(cell: Cell | null | undefined): string | null {
  if (!cell) return null;
  if (cell.f) {
    const problem = formulaProblem(cell.f);
    if (problem) return problem;
  } else {
    const { type, value } = plainValue(cell);
    if (type === 's' && String(value).length > MAX_TEXT)
      return `This text has ${String(value).length.toLocaleString('en-US')} characters. A cell in Excel holds 32,767.`;
  }
  if (cellLink(cell).length > MAX_LINK)
    return 'A link in Excel can have 2,079 characters. This one is longer.';
  const s = cell.s;
  if (s && typeof s === 'object') {
    if (s.n?.pattern && !isFormat(s.n.pattern))
      return `Excel can’t read the number format ${s.n.pattern}`;
    if (s.fs && (s.fs < 1 || s.fs > 409)) return 'Excel allows text sizes from 1 to 409.';
  }
  return null;
}

/** Why Excel wouldn't take a rule for what cells accept, or null. */
export function validationProblem(rule: DvRule): string | null {
  for (const formula of [rule.formula1, rule.formula2]) {
    if (!formula) continue;
    if (formula.startsWith('=')) {
      const problem = formulaProblem(formula);
      if (problem) return problem;
    } else if (formula.length > 255)
      return 'A list typed into a rule can have 255 characters in Excel. Put the list in cells and choose those.';
  }
  if ((rule.errorTitle?.length ?? 0) > 32 || (rule.promptTitle?.length ?? 0) > 32)
    return 'A rule’s message can have a title of 32 characters in Excel.';
  if ((rule.error?.length ?? 0) > 225 || (rule.prompt?.length ?? 0) > 255)
    return `A rule’s message can have ${(rule.error?.length ?? 0) > 225 ? 225 : 255} characters in Excel.`;
  return null;
}

/** Rules about cells that Excel wouldn't take, by sheet. */
export function ruleProblems(
  validations: Record<string, DvRule[]>,
  formats: Record<string, CfRule[]>
): Problem[] {
  const out: Problem[] = [];
  const add = (key: string, message: string | null) => {
    if (message) out.push({ key, message });
  };
  for (const [id, rules] of Object.entries(validations))
    for (const rule of rules ?? []) add(`dv:${id}:${rule.uid}`, validationProblem(rule));
  for (const [id, rules] of Object.entries(formats))
    for (const { cfId, rule } of rules ?? [])
      if (typeof rule.value === 'string' && rule.value.startsWith('='))
        add(`cf:${id}:${cfId}`, formulaProblem(rule.value));
  return out;
}

/** The nearest name Excel takes, for a file that must be written anyway. */
export function allowedSheetName(name: string, others: string[]): string {
  const clean =
    name
      // eslint-disable-next-line no-control-regex
      .replace(/[\\/?*[\]:\u0000-\u001f]/g, ' ')
      .replace(/^'+|'+$/g, '')
      .trim()
      .slice(0, MAX_SHEET_NAME)
      .trim() || 'Sheet';
  let next = clean;
  for (let n = 2; sheetNameProblem(next, others); n++)
    next = `${clean.slice(0, MAX_SHEET_NAME - String(n).length - 1)} ${n}`;
  return next;
}

import type { XmlDoc, XmlNode } from './xml';
import { parseXml, serializeXml, xml, XML_HEAD } from './xml';
import { FileRefusedError, Zip } from './zip';

const REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export type Relationship = {
  id: string;
  /** Last part of the relationship type, such as table or comments */
  type: string;
  target: string;
  external: boolean;
  node: XmlNode;
};

export const relsPath = (part: string) =>
  part.replace(/([^/]*)$/, '_rels/$1.rels');

export function resolveTarget(part: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const base = part.split('/').slice(0, -1);
  for (const step of target.split('/')) {
    if (step === '..') base.pop();
    else if (step !== '.') base.push(step);
  }
  return base.join('/');
}

export function relativeTarget(part: string, target: string): string {
  const from = part.split('/').slice(0, -1);
  const to = target.split('/');
  while (from.length && to.length > 1 && from[0] === to[0]) {
    from.shift();
    to.shift();
  }
  return '../'.repeat(from.length) + to.join('/');
}

/** An Office file: parts, their relationships, and their content types. */
export class OfficePackage {
  private docs = new Map<string, XmlDoc>();

  constructor(readonly zip: Zip) {}

  has(part: string): boolean {
    return this.docs.has(part) || this.zip.has(part);
  }

  /** The parsed part; parsed once, and written back only if it changed. */
  doc(part: string): XmlDoc {
    let doc = this.docs.get(part);
    if (!doc) {
      try {
        doc = parseXml(
          this.zip.text(part),
          part.includes('worksheets/') || part.includes('/sheet')
            ? 'sheetData'
            : undefined
        );
      } catch (error) {
        if (error instanceof FileRefusedError) throw error;
        throw new FileRefusedError(
          'damaged',
          'This file is damaged and can’t be read. Open it in Excel, save a new copy, and try that one.'
        );
      }
      this.docs.set(part, doc);
    }
    return doc;
  }

  add(part: string, source: string): XmlDoc {
    this.zip.write(part, source);
    this.docs.delete(part);
    return this.doc(part);
  }

  remove(part: string): void {
    this.docs.delete(part);
    this.zip.remove(part);
    const rels = relsPath(part);
    this.docs.delete(rels);
    this.zip.remove(rels);
    for (const node of this.doc('[Content_Types].xml').root.elements(
      'Override'
    ))
      if (node.get('PartName')?.toLowerCase() === `/${part}`.toLowerCase())
        node.remove();
  }

  rels(part: string): Relationship[] {
    const path = relsPath(part);
    if (!this.has(path)) return [];
    return this.doc(path)
      .root.elements('Relationship')
      .map((node) => {
        const external = node.get('TargetMode') === 'External';
        const target = node.get('Target') ?? '';
        return {
          id: node.get('Id') ?? '',
          type: (node.get('Type') ?? '').split('/').pop()!,
          target: external
            ? target
            : (this.zip.resolve(resolveTarget(part, target)) ??
              resolveTarget(part, target)),
          external,
          node
        };
      });
  }

  rel(part: string, id: string | undefined): Relationship | undefined {
    return id === undefined
      ? undefined
      : this.rels(part).find((r) => r.id === id);
  }

  addRel(
    part: string,
    type: string,
    target: string,
    external = false
  ): string {
    const path = relsPath(part);
    if (!this.has(path))
      this.add(
        path,
        `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`
      );
    const root = this.doc(path).root;
    const used = new Set(root.elements().map((n) => n.get('Id')));
    let n = used.size + 1;
    while (used.has(`rId${n}`)) n++;
    const node = xml(`<${root.prefix}Relationship/>`);
    node.set('Id', `rId${n}`);
    node.set('Type', type.includes('/') ? type : `${REL}/${type}`);
    node.set('Target', external ? target : relativeTarget(part, target));
    if (external) node.set('TargetMode', 'External');
    root.append(node);
    return `rId${n}`;
  }

  removeRel(part: string, id: string): void {
    this.rel(part, id)?.node.remove();
  }

  setContentType(part: string, type: string): void {
    const root = this.doc('[Content_Types].xml').root;
    const node = xml(`<${root.prefix}Override/>`);
    node.set('PartName', `/${part}`);
    node.set('ContentType', type);
    root.append(node);
  }

  setDefaultType(extension: string, type: string): void {
    const root = this.doc('[Content_Types].xml').root;
    if (
      root
        .elements('Default')
        .some(
          (n) => n.get('Extension')?.toLowerCase() === extension.toLowerCase()
        )
    )
      return;
    const node = xml(`<${root.prefix}Default/>`);
    node.set('Extension', extension);
    node.set('ContentType', type);
    root.insert(0, node);
  }

  contentType(part: string): string | undefined {
    const root = this.doc('[Content_Types].xml').root;
    const name = `/${part}`.toLowerCase();
    const override = root
      .elements('Override')
      .find((n) => n.get('PartName')?.toLowerCase() === name);
    if (override) return override.get('ContentType');
    const extension = part.split('.').pop()!.toLowerCase();
    return root
      .elements('Default')
      .find((n) => n.get('Extension')?.toLowerCase() === extension)
      ?.get('ContentType');
  }

  /** A part name that isn't taken, such as xl/worksheets/sheet7.xml. */
  freeName(folder: string, stem: string, extension: string): string {
    const taken = new Set(this.zip.names().map((n) => n.toLowerCase()));
    let n = 1;
    while (taken.has(`${folder}/${stem}${n}.${extension}`.toLowerCase())) n++;
    return `${folder}/${stem}${n}.${extension}`;
  }

  save(): Uint8Array {
    for (const [part, doc] of this.docs)
      if (doc.root.isChanged) this.zip.write(part, serializeXml(doc));
    return this.zip.save();
  }

  /** The workbook part, wherever the file keeps it. */
  get workbookPart(): string {
    const found = this.rels('').find((r) => r.type === 'officeDocument');
    if (!found || !this.has(found.target))
      throw new FileRefusedError(
        'not-a-workbook',
        'This isn’t an Excel workbook. Choose a file that ends in .xlsx or .csv.'
      );
    return found.target;
  }
}

const REL_ROOT = relsPath('');
if (REL_ROOT !== '_rels/.rels') throw new Error('Unexpected root path');

export type SheetPart = {
  id: string;
  name: string;
  part: string;
  state: string;
  node: XmlNode;
};

/** Worksheets in tab order; chart sheets and dialogs are left alone. */
export function sheetParts(
  pack: OfficePackage,
  ids: ReadonlyMap<string, string> = new Map()
): SheetPart[] {
  const workbook = pack.workbookPart;
  const rels = pack.rels(workbook);
  const nodes = pack.doc(workbook).root.child('sheets')?.elements('sheet') ?? [];
  return nodes.flatMap((node) => {
    const rel = rels.find((r) => r.id === node.getLocal('id'));
    if (!rel || rel.type !== 'worksheet' || !pack.has(rel.target)) return [];
    return [
      {
        // The sheet ID in the file is stable, whatever order the tabs are in.
        id: ids.get(rel.target) ?? `sheet-${node.get('sheetId') ?? rel.id}`,
        name: node.get('name') ?? 'Sheet',
        part: rel.target,
        state: node.get('state') ?? 'visible',
        node
      }
    ];
  });
}

/**
 * A small XML tree that keeps the source text of everything nobody changed.
 * Writing a tree back only rebuilds the elements that were edited, so unknown
 * extensions, attribute order, and spacing survive.
 */

const ENTITIES: Record<string, string> = {
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  amp: '&'
};

export function decodeXml(text: string): string {
  if (!text.includes('&')) return text;
  return text.replace(
    /&(?:#x([0-9a-fA-F]+)|#(\d+)|(lt|gt|quot|apos|amp));/g,
    (all, hex?: string, dec?: string, name?: string) => {
      if (name) return ENTITIES[name]!;
      const code = hex ? parseInt(hex, 16) : Number(dec);
      return code <= 0x10ffff ? String.fromCodePoint(code) : all;
    }
  );
}

// Characters XML 1.0 can't hold; Excel writes them as _x0007_.
// oxlint-disable-next-line no-control-regex
const CONTROL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;

export function encodeText(text: string): string {
  return text
    .replace(CONTROL, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function encodeAttr(text: string): string {
  return encodeText(text)
    .replace(/"/g, '&quot;')
    .replace(/\n/g, '&#10;')
    .replace(/\t/g, '&#9;')
    .replace(/\r/g, '&#13;');
}

/** Excel's own escape for characters XML can't hold, such as _x000D_. */
export function decodeExcelText(text: string): string {
  if (!text.includes('_x')) return text;
  return text.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) =>
    String.fromCharCode(parseInt(hex, 16))
  );
}

export type XmlChild = XmlNode | string;

export class XmlNode {
  children: XmlChild[] = [];
  parent: XmlNode | null = null;
  private changed = false;
  private attrsChanged = false;

  constructor(
    readonly name: string,
    private attrs: [string, string][],
    private source = '',
    private start = 0,
    private openEnd = 0,
    private end = 0
  ) {}

  /** Element name without its namespace prefix. */
  get local(): string {
    const colon = this.name.indexOf(':');
    return colon < 0 ? this.name : this.name.slice(colon + 1);
  }

  get prefix(): string {
    const colon = this.name.indexOf(':');
    return colon < 0 ? '' : this.name.slice(0, colon + 1);
  }

  finish(end: number) {
    this.end = end;
  }

  get isChanged(): boolean {
    return this.changed || !this.source;
  }

  touch(): void {
    let node: XmlNode | null = this as XmlNode;
    while (node && !node.changed) {
      node.changed = true;
      node = node.parent;
    }
  }

  get(name: string): string | undefined {
    for (const [key, value] of this.attrs)
      if (key === name) return decodeXml(value);
    return undefined;
  }

  /** Reads an attribute whatever prefix the file gave it, such as r:id. */
  getLocal(name: string): string | undefined {
    for (const [key, value] of this.attrs)
      if (key.endsWith(`:${name}`)) return decodeXml(value);
    return undefined;
  }

  attributes(): [string, string][] {
    return this.attrs.map(([k, v]) => [k, decodeXml(v)]);
  }

  set(name: string, value: string | number | undefined): void {
    const index = this.attrs.findIndex(([key]) => key === name);
    if (value === undefined) {
      if (index < 0) return;
      this.attrs.splice(index, 1);
    } else {
      const encoded = encodeAttr(String(value));
      if (index < 0) this.attrs.push([name, encoded]);
      else if (this.attrs[index]![1] === encoded) return;
      else this.attrs[index] = [name, encoded];
    }
    this.attrsChanged = true;
    this.touch();
  }

  elements(local?: string): XmlNode[] {
    const out: XmlNode[] = [];
    for (const child of this.children)
      if (typeof child !== 'string' && (!local || child.local === local))
        out.push(child);
    return out;
  }

  child(local: string): XmlNode | undefined {
    for (const child of this.children)
      if (typeof child !== 'string' && child.local === local) return child;
    return undefined;
  }

  /** Walks a path of element names, such as path('spPr', 'xfrm', 'ext'). */
  path(...names: string[]): XmlNode | undefined {
    let node: XmlNode | undefined = this as XmlNode;
    for (const name of names) node = node?.child(name);
    return node;
  }

  *descendants(local?: string): Generator<XmlNode> {
    for (const child of this.children) {
      if (typeof child === 'string') continue;
      if (!local || child.local === local) yield child;
      yield* child.descendants(local);
    }
  }

  get text(): string {
    let out = '';
    for (const child of this.children)
      out +=
        typeof child === 'string'
          ? child.startsWith('<![CDATA[')
            ? child.slice(9, -3)
            : child.startsWith('<!--')
              ? ''
              : decodeXml(child)
          : child.text;
    return out;
  }

  /** The unparsed content of an element that was read as raw text. */
  get raw(): string {
    return this.children
      .map((c) => (typeof c === 'string' ? c : c.serialize()))
      .join('');
  }

  setText(text: string): void {
    const encoded = encodeText(text);
    if (this.children.length === 1 && this.children[0] === encoded) return;
    this.children = encoded ? [encoded] : [];
    this.touch();
  }

  setRaw(raw: string): void {
    this.children = raw ? [raw] : [];
    this.touch();
  }

  append(node: XmlNode): XmlNode {
    return this.insert(this.children.length, node);
  }

  insert(index: number, node: XmlNode): XmlNode {
    node.parent = this;
    this.children.splice(index, 0, node);
    this.touch();
    return node;
  }

  insertAfter(node: XmlNode, after: XmlNode | undefined): XmlNode {
    return this.insert(after ? this.children.indexOf(after) + 1 : 0, node);
  }

  remove(): void {
    const parent = this.parent;
    if (!parent) return;
    const index = parent.children.indexOf(this);
    if (index >= 0) parent.children.splice(index, 1);
    parent.touch();
    this.parent = null;
  }

  setChildren(children: XmlNode[]): void {
    for (const child of children) child.parent = this;
    this.children = children;
    this.touch();
  }

  serialize(): string {
    if (!this.isChanged) return this.source.slice(this.start, this.end);
    let open: string;
    if (this.attrsChanged || !this.source) {
      open = `<${this.name}`;
      for (const [key, value] of this.attrs) open += ` ${key}="${value}"`;
    } else {
      open = this.source.slice(this.start, this.openEnd).replace(/\/?>$/, '');
    }
    if (!this.children.length) return `${open.trimEnd()}/>`;
    return `${open}>${this.raw}</${this.name}>`;
  }
}

export type XmlDoc = { head: string; root: XmlNode; tail: string };

const ATTR = /([^\s=/<>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

function parseAttrs(text: string): [string, string][] {
  const out: [string, string][] = [];
  ATTR.lastIndex = 0;
  for (let m = ATTR.exec(text); m; m = ATTR.exec(text))
    out.push([m[1]!, m[2] ?? m[3]!.replace(/"/g, '&quot;')]);
  return out;
}

/** End of a tag that starts at `from`, minding `>` inside quotes. */
export function tagEnd(source: string, from: number): number {
  let i = from;
  for (;;) {
    const close = source.indexOf('>', i);
    if (close < 0) throw new Error('Unclosed tag');
    const quote = source.indexOf('"', i);
    const single = source.indexOf("'", i);
    const first =
      quote < 0 ? single : single < 0 ? quote : Math.min(quote, single);
    if (first < 0 || first > close) return close;
    i = source.indexOf(source[first]!, first + 1) + 1;
    if (i === 0) throw new Error('Unclosed attribute');
  }
}

/**
 * Parses a part. Elements named in `opaque` keep their content as one piece
 * of raw text; a worksheet's sheetData is read by its own scanner.
 */
export function parseXml(source: string, opaque?: string): XmlDoc {
  let root: XmlNode | null = null;
  let node: XmlNode | null = null;
  let headEnd = 0;
  let at = 0;
  const length = source.length;
  while (at < length) {
    const open = source.indexOf('<', at);
    if (open < 0) break;
    if (open > at && node) node.children.push(source.slice(at, open));
    const next = source.charCodeAt(open + 1);
    if (next === 0x21 || next === 0x3f) {
      const cdata = source.startsWith('<![CDATA[', open);
      const comment = source.startsWith('<!--', open);
      const mark = cdata ? ']]>' : comment ? '-->' : '>';
      const close = source.indexOf(mark, open);
      if (close < 0) throw new Error('Unclosed markup');
      at = close + mark.length;
      if (node) node.children.push(source.slice(open, at));
      continue;
    }
    if (next === 0x2f) {
      const close = source.indexOf('>', open);
      if (!node || close < 0) throw new Error('Unexpected closing tag');
      node.finish(close + 1);
      at = close + 1;
      node = node.parent;
      if (!node) {
        headEnd = at;
        break;
      }
      continue;
    }
    const close = tagEnd(source, open);
    const empty = source.charCodeAt(close - 1) === 0x2f;
    const body = source.slice(open + 1, empty ? close - 1 : close);
    const space = body.search(/\s/);
    const name = space < 0 ? body : body.slice(0, space);
    const element: XmlNode = new XmlNode(
      name,
      space < 0 ? [] : parseAttrs(body.slice(space)),
      source,
      open,
      close + 1,
      close + 1
    );
    if (node) {
      element.parent = node;
      node.children.push(element);
    } else if (!root) root = element;
    at = close + 1;
    if (empty) {
      if (!node) {
        headEnd = at;
        break;
      }
      continue;
    }
    if (opaque && element.local === opaque) {
      const mark = `</${name}>`;
      const finish = source.indexOf(mark, at);
      if (finish < 0) throw new Error(`Unclosed ${name}`);
      if (finish > at) element.children.push(source.slice(at, finish));
      at = finish + mark.length;
      element.finish(at);
      if (!node) {
        headEnd = at;
        break;
      }
      continue;
    }
    node = element;
  }
  if (!root || !headEnd) throw new Error('No root element');
  const start = source.indexOf(`<${root.name}`);
  return { head: source.slice(0, start), root, tail: source.slice(headEnd) };
}

/** Builds an element from a piece of XML written by this app. */
export function xml(fragment: string): XmlNode {
  const { root } = parseXml(fragment);
  root.parent = null;
  return root;
}

export function serializeXml(doc: XmlDoc): string {
  return doc.head + doc.root.serialize() + doc.tail;
}

export const XML_HEAD =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

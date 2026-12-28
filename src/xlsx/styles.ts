import { isFormat } from './number-format';
import { XmlNode, type XmlDoc, xml, encodeAttr } from './xml';
import type { BorderSide, CellStyle, Color } from './types';

export const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);\\("$"#,##0\\)',
  6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
  7: '"$"#,##0.00_);\\("$"#,##0.00\\)',
  8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0_);\\(#,##0\\)',
  38: '#,##0_);[Red]\\(#,##0\\)',
  39: '#,##0.00_);\\(#,##0.00\\)',
  40: '#,##0.00_);[Red]\\(#,##0.00\\)',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mm:ss.0',
  48: '##0.0E+0',
  49: '@'
};

const BORDER = [
  'none',
  'thin',
  'hair',
  'dotted',
  'dashed',
  'dashDot',
  'dashDotDot',
  'double',
  'medium',
  'mediumDashed',
  'mediumDashDot',
  'mediumDashDotDot',
  'slantDashDot',
  'thick'
];
const HORIZONTAL: Record<string, number> = {
  left: 1,
  center: 2,
  right: 3,
  justify: 4,
  distributed: 6,
  centerContinuous: 2
};
const HORIZONTAL_OUT: Record<number, string> = {
  1: 'left',
  2: 'center',
  3: 'right',
  4: 'justify',
  6: 'distributed'
};
const VERTICAL: Record<string, number> = { top: 1, center: 2, bottom: 3 };
const VERTICAL_OUT: Record<number, string> = {
  1: 'top',
  2: 'center',
  3: 'bottom'
};
const INDENT = 9;

const INDEXED = (
  '000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF' +
  '000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF' +
  '800000008000000080808000800080008080C0C0C0808080' +
  '9999FF993366FFFFCCCCFFFF660066FF80800066CCCCCCFF' +
  '000080FF00FFFFFF0000FFFF8000808000000080800000FF' +
  '00CCFFCCFFFFCCFFCCFFFF9999CCFFFF99CCCC99FFFFCC99' +
  '3366FF33CCCC99CC00FFCC00FF9900FF6600666699969696' +
  '003366339966003300333300993300993366333399333333'
).match(/.{6}/g)!;

const THEME_NAMES = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink'
];
const THEME_DEFAULT = [
  'FFFFFF',
  '000000',
  'EEECE1',
  '1F497D',
  '4F81BD',
  'C0504D',
  '9BBB59',
  '8064A2',
  '4BACC6',
  'F79646',
  '0000FF',
  '800080'
];

export function readThemeColors(theme: XmlNode | undefined): string[] {
  const scheme = theme?.path('themeElements', 'clrScheme');
  return THEME_NAMES.map((name, i) => {
    const color = scheme?.child(name)?.elements()[0];
    return (
      color?.get('lastClr') ??
      (color?.local === 'srgbClr' ? color.get('val') : undefined) ??
      THEME_DEFAULT[i]!
    ).toUpperCase();
  });
}

export function applyTint(hex: string, tint: number): string {
  if (!tint) return hex;
  const [r, g, b] = [0, 2, 4].map(
    (i) => parseInt(hex.slice(i, i + 2), 16) / 255
  ) as [number, number, number];
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const d = max - min;
  let l = (max + min) / 2;
  const s = d ? d / (1 - Math.abs(2 * l - 1)) : 0;
  let h = 0;
  if (d)
    h =
      max === r
        ? ((g - b) / d + 6) % 6
        : max === g
          ? (b - r) / d + 2
          : (r - g) / d + 4;
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const c = (1 - Math.abs(2 * l - 1)) * s;
  const x = c * (1 - Math.abs((h % 2) - 1));
  const m = l - c / 2;
  const sector = [
    [c, x, 0],
    [x, c, 0],
    [0, c, x],
    [0, x, c],
    [x, 0, c],
    [c, 0, x]
  ][Math.floor(h) % 6]!;
  return sector
    .map((n) =>
      Math.round((n + m) * 255)
        .toString(16)
        .padStart(2, '0')
    )
    .join('')
    .toUpperCase();
}

/** Any CSS color Univer stores, as 6 hex digits. */
export function hexColor(color: string): string {
  const m = /rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/.exec(color);
  if (m)
    return m
      .slice(1, 4)
      .map((n) => Number(n).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
  const hex = color.replace('#', '').toUpperCase();
  if (/^[0-9A-F]{3}$/.test(hex)) return hex.replace(/./g, '$&$&');
  return /^[0-9A-F]{6}/.test(hex) ? hex.slice(0, 6) : '000000';
}

const flag = (node: XmlNode | undefined) =>
  !!node && !/^(0|false|none)$/.test(node.get('val') ?? '1');

/** Reads styles.xml into Univer styles, 1 for each cell format in the file. */
export class StyleTable {
  readonly formats: CellStyle[];
  readonly differential: CellStyle[];
  private numberFormats = new Map<number, string>();
  private palette: string[];

  constructor(
    root: XmlNode | undefined,
    readonly theme: string[]
  ) {
    for (const node of root?.child('numFmts')?.elements('numFmt') ?? [])
      this.numberFormats.set(
        Number(node.get('numFmtId')),
        node.get('formatCode') ?? 'General'
      );
    const custom = root
      ?.path('colors', 'indexedColors')
      ?.elements('rgbColor')
      .map((n) => (n.get('rgb') ?? 'FF000000').slice(-6));
    this.palette = custom?.length
      ? [...custom, ...INDEXED.slice(custom.length)]
      : INDEXED;
    const fonts = (root?.child('fonts')?.elements('font') ?? []).map((n) =>
      this.font(n)
    );
    const fills = (root?.child('fills')?.elements('fill') ?? []).map((n) =>
      this.fill(n, false)
    );
    const borders = (root?.child('borders')?.elements('border') ?? []).map(
      (n) => this.border(n)
    );
    this.formats = (root?.child('cellXfs')?.elements('xf') ?? []).map((xf) => {
      const style: CellStyle = {
        ...fonts[Number(xf.get('fontId') ?? 0)],
        ...this.alignment(xf.child('alignment'))
      };
      const bg = fills[Number(xf.get('fillId') ?? 0)];
      if (bg) style.bg = { rgb: bg };
      const bd = borders[Number(xf.get('borderId') ?? 0)];
      if (bd) style.bd = bd;
      const pattern = this.format(Number(xf.get('numFmtId') ?? 0));
      if (pattern !== 'General') style.n = { pattern };
      return style;
    });
    this.differential = (root?.child('dxfs')?.elements('dxf') ?? []).map((n) =>
      this.dxf(n)
    );
  }

  format(id: number): string {
    return this.numberFormats.get(id) ?? BUILTIN_FORMATS[id] ?? 'General';
  }

  color(node: XmlNode | undefined): string | undefined {
    if (!node) return undefined;
    const rgb = node.get('rgb');
    let hex: string | undefined;
    if (rgb) hex = rgb.slice(-6);
    else if (node.get('theme') !== undefined)
      hex = this.theme[Number(node.get('theme'))] ?? '000000';
    else if (node.get('indexed') !== undefined) {
      const index = Number(node.get('indexed'));
      hex = this.palette[index] ?? (index === 65 ? 'FFFFFF' : '000000');
    }
    if (!hex) return undefined;
    return `#${applyTint(hex, Number(node.get('tint') ?? 0)).toUpperCase()}`;
  }

  font(node: XmlNode | undefined): CellStyle {
    const style: CellStyle = {};
    if (!node) return style;
    const name = (node.child('name') ?? node.child('rFont'))?.get('val');
    if (name) style.ff = name;
    const size = Number(node.child('sz')?.get('val'));
    if (size) style.fs = size;
    if (flag(node.child('b'))) style.bl = 1;
    if (flag(node.child('i'))) style.it = 1;
    const underline = node.child('u');
    if (underline && flag(underline))
      style.ul = {
        s: 1,
        ...(underline.get('val')?.startsWith('double') ? { t: 9 } : {})
      };
    if (flag(node.child('strike'))) style.st = { s: 1 };
    const align = node.child('vertAlign')?.get('val');
    if (align === 'subscript') style.va = 2;
    if (align === 'superscript') style.va = 3;
    const color = this.color(node.child('color'));
    if (color) style.cl = { rgb: color };
    return style;
  }

  private fill(node: XmlNode | undefined, dxf: boolean): string | undefined {
    const pattern = node?.child('patternFill');
    if (pattern) {
      const type = pattern.get('patternType');
      const front = this.color(pattern.child('fgColor'));
      const back = this.color(pattern.child('bgColor'));
      if (dxf) return type === 'none' ? undefined : (back ?? front);
      if (!type || type === 'none') return undefined;
      return front ?? back;
    }
    const stop = node?.child('gradientFill')?.child('stop');
    return stop && this.color(stop.child('color'));
  }

  private border(node: XmlNode | undefined): CellStyle['bd'] | undefined {
    if (!node) return undefined;
    const out: NonNullable<CellStyle['bd']> = {};
    const side = (name: string): BorderSide | undefined => {
      const child = node.child(name);
      const s = BORDER.indexOf(child?.get('style') ?? 'none');
      if (!child || s < 1) return undefined;
      return { s, cl: { rgb: this.color(child.child('color')) ?? '#000000' } };
    };
    for (const [key, name] of [
      ['t', 'top'],
      ['r', 'right'],
      ['b', 'bottom'],
      ['l', 'left']
    ] as const) {
      const value =
        side(name) ??
        (key === 'l' ? side('start') : key === 'r' ? side('end') : undefined);
      if (value) out[key] = value;
    }
    const diagonal = side('diagonal');
    if (diagonal) {
      if (/^(1|true)$/.test(node.get('diagonalDown') ?? ''))
        out.tl_br = diagonal;
      if (/^(1|true)$/.test(node.get('diagonalUp') ?? '')) out.bl_tr = diagonal;
    }
    return Object.keys(out).length ? out : undefined;
  }

  /** Lines between the cells of a table style's part */
  innerLines(dxf: XmlNode): { v?: BorderSide; h?: BorderSide } | undefined {
    const node = dxf.child('border');
    const line = (name: string): BorderSide | undefined => {
      const child = node?.child(name);
      const s = BORDER.indexOf(child?.get('style') ?? 'none');
      return child && s > 0
        ? { s, cl: { rgb: this.color(child.child('color')) ?? '#000000' } }
        : undefined;
    };
    const v = line('vertical');
    const h = line('horizontal');
    return v || h ? { ...(v && { v }), ...(h && { h }) } : undefined;
  }

  private alignment(node: XmlNode | undefined): CellStyle {
    const style: CellStyle = {};
    if (!node) return style;
    const h = HORIZONTAL[node.get('horizontal') ?? ''];
    if (h) style.ht = h;
    const v = VERTICAL[node.get('vertical') ?? ''];
    if (v) style.vt = v;
    if (/^(1|true)$/.test(node.get('wrapText') ?? '')) style.tb = 3;
    const turn = Number(node.get('textRotation') ?? 0);
    if (turn === 255) style.tr = { a: 0, v: 1 };
    else if (turn) style.tr = { a: turn > 90 ? turn - 90 : -turn };
    const indent = Number(node.get('indent') ?? 0);
    if (indent) style.pd = { l: indent * INDENT };
    return style;
  }

  dxf(node: XmlNode): CellStyle {
    const style = this.font(node.child('font'));
    const bg = this.fill(node.child('fill'), true);
    if (bg) style.bg = { rgb: bg };
    const bd = this.border(node.child('border'));
    if (bd) style.bd = bd;
    const pattern = node.child('numFmt')?.get('formatCode');
    if (pattern) style.n = { pattern };
    return style;
  }
}

const FONT_KEYS = ['ff', 'fs', 'bl', 'it', 'ul', 'st', 'cl', 'va'] as const;
const ALIGN_KEYS = ['ht', 'vt', 'tb', 'tr', 'pd'] as const;

const rgb = (color: Color | null | undefined) =>
  color?.rgb ? hexColor(color.rgb) : '';

/** The value that matters for 1 style key, so equal looks compare equal. */
function keyValue(style: CellStyle, key: keyof CellStyle): string {
  switch (key) {
    case 'ff':
      return style.ff ?? '';
    case 'fs':
      return String(style.fs ?? '');
    case 'bl':
    case 'it':
      return style[key] ? '1' : '';
    case 'ul':
      return style.ul?.s ? (style.ul.t === 9 ? 'double' : 'single') : '';
    case 'st':
      return style.st?.s ? '1' : '';
    case 'va':
      return style.va && style.va > 1 ? String(style.va) : '';
    case 'cl': {
      const color = rgb(style.cl);
      return color === '000000' ? '' : color;
    }
    case 'bg':
      return rgb(style.bg);
    case 'bd':
      return (['t', 'r', 'b', 'l', 'tl_br', 'bl_tr'] as const)
        .map((side) => {
          const b = style.bd?.[side];
          return b?.s ? `${b.s}${rgb(b.cl) || '000000'}` : '';
        })
        .join('|');
    case 'ht':
    case 'vt':
      return style[key] ? String(style[key]) : '';
    case 'tb':
      return style.tb === 3 ? '3' : '';
    case 'tr':
      return style.tr?.v ? 'v' : style.tr?.a ? String(style.tr.a) : '';
    case 'pd':
      return String(Math.round((style.pd?.l ?? 0) / INDENT) || '');
    case 'n':
      return /^general$/i.test(style.n?.pattern ?? 'General')
        ? ''
        : style.n!.pattern;
  }
}

const STYLE_KEYS = [
  ...FONT_KEYS,
  ...ALIGN_KEYS,
  'bg',
  'bd',
  'n'
] as (keyof CellStyle)[];

const keyCache = new WeakMap<CellStyle, string>();
/** 1 string for everything a style shows. */
export function styleKey(style: CellStyle | null | undefined): string {
  if (!style) return '';
  let key = keyCache.get(style);
  if (key === undefined) {
    key = STYLE_KEYS.map((k) => keyValue(style, k)).join(';');
    keyCache.set(style, key);
  }
  return key;
}

export const changedStyleKeys = (a: CellStyle, b: CellStyle) =>
  STYLE_KEYS.filter((k) => keyValue(a, k) !== keyValue(b, k));

const STYLE_NAMES: Record<string, string> = {
  ff: 'font',
  fs: 'text size',
  bl: 'bold',
  it: 'italic',
  ul: 'underline',
  st: 'strikethrough',
  va: 'text position',
  cl: 'text color',
  bg: 'fill',
  bd: 'borders',
  ht: 'alignment',
  vt: 'vertical alignment',
  tb: 'wrapping',
  tr: 'rotation',
  pd: 'indent',
  n: 'number format'
};
export const describeStyleChange = (a: CellStyle, b: CellStyle) =>
  changedStyleKeys(a, b)
    .map((k) => STYLE_NAMES[k])
    .join(', ');

const colorXml = (tag: string, color: Color | null | undefined, p: string) =>
  color?.rgb ? `<${p}${tag} rgb="FF${hexColor(color.rgb)}"/>` : '';

export function fontXml(style: CellStyle, p = '', nameTag = 'name'): string {
  return (
    (style.bl ? `<${p}b/>` : '') +
    (style.it ? `<${p}i/>` : '') +
    (style.st?.s ? `<${p}strike/>` : '') +
    (style.ul?.s
      ? style.ul.t === 9
        ? `<${p}u val="double"/>`
        : `<${p}u/>`
      : '') +
    (style.va && style.va > 1
      ? `<${p}vertAlign val="${style.va === 2 ? 'subscript' : 'superscript'}"/>`
      : '') +
    (style.fs ? `<${p}sz val="${Math.min(409, Math.max(1, style.fs))}"/>` : '') +
    colorXml('color', style.cl, p) +
    (style.ff ? `<${p}${nameTag} val="${encodeAttr(style.ff)}"/>` : '')
  );
}

function borderXml(style: CellStyle, p: string, dxf: boolean): string {
  const bd = style.bd ?? {};
  const side = (name: string, value: BorderSide | null | undefined) =>
    value?.s
      ? `<${p}${name} style="${BORDER[value.s] ?? 'thin'}">${colorXml('color', value.cl ?? { rgb: '#000000' }, p)}</${p}${name}>`
      : dxf
        ? ''
        : `<${p}${name}/>`;
  const diagonal = bd.tl_br ?? bd.bl_tr;
  return `<${p}border${bd.bl_tr?.s ? ' diagonalUp="1"' : ''}${bd.tl_br?.s ? ' diagonalDown="1"' : ''}>${side('left', bd.l)}${side('right', bd.r)}${side('top', bd.t)}${side('bottom', bd.b)}${side('diagonal', diagonal)}</${p}border>`;
}

/** Adds formats to styles.xml without touching the ones already there. */
export class StyleWriter {
  private cache = new Map<string, number>();
  private p: string;

  constructor(
    private doc: XmlDoc,
    private table: StyleTable
  ) {
    this.p = doc.root.prefix;
  }

  private list(name: string, before: string[]): XmlNode {
    const root = this.doc.root;
    const found = root.child(name);
    if (found) return found;
    const node = xml(`<${this.p}${name} count="0"></${this.p}${name}>`);
    const next = root.elements().find((n) => before.includes(n.local));
    return root.insert(
      next ? root.children.indexOf(next) : root.children.length,
      node
    );
  }

  private add(list: XmlNode, item: XmlNode): number {
    const index = list.elements().length;
    list.append(item);
    list.set('count', index + 1);
    return index;
  }

  /** The format for a cell that had `base` and now looks like `after`. */
  format(base: number, after: CellStyle): number {
    const key = `${base}/${styleKey(after)}`;
    const cached = this.cache.get(key);
    if (cached !== undefined) return cached;
    const index = this.create(base, after);
    this.cache.set(key, index);
    return index;
  }

  private create(base: number, after: CellStyle): number {
    const p = this.p;
    const before = this.table.formats[base] ?? {};
    const changed = new Set(changedStyleKeys(before, after));
    if (!changed.size) return base;
    const list = this.list('cellXfs', ['cellStyles', 'dxfs']);
    const source = list.elements('xf')[base];
    const xf = xml(source ? (source.serialize()) : `<${p}xf xfId="0"/>`);
    const setPart = (id: string, apply: string, index: number) => {
      xf.set(id, index);
      xf.set(apply, 1);
    };
    if (FONT_KEYS.some((k) => changed.has(k))) {
      const fonts = this.list('fonts', ['fills']);
      const old = fonts.elements('font')[Number(xf.get('fontId') ?? 0)];
      setPart(
        'fontId',
        'applyFont',
        this.add(fonts, this.font(old, after, changed))
      );
    }
    if (changed.has('bg')) {
      const fills = this.list('fills', ['borders']);
      setPart(
        'fillId',
        'applyFill',
        after.bg?.rgb
          ? this.add(
              fills,
              xml(
                `<${p}fill><${p}patternFill patternType="solid">${colorXml('fgColor', after.bg, p)}<${p}bgColor indexed="64"/></${p}patternFill></${p}fill>`
              )
            )
          : 0
      );
    }
    if (changed.has('bd')) {
      const borders = this.list('borders', ['cellStyleXfs', 'cellXfs']);
      setPart(
        'borderId',
        'applyBorder',
        this.add(borders, xml(borderXml(after, p, false)))
      );
    }
    if (changed.has('n'))
      setPart(
        'numFmtId',
        'applyNumberFormat',
        this.numberFormat(
          after.n && isFormat(after.n.pattern) ? after.n.pattern : 'General'
        )
      );
    if (ALIGN_KEYS.some((k) => changed.has(k))) {
      let node = xf.child('alignment');
      if (!node) node = xf.insert(0, xml(`<${p}alignment/>`));
      if (changed.has('ht'))
        node.set('horizontal', HORIZONTAL_OUT[after.ht ?? 0]);
      if (changed.has('vt')) node.set('vertical', VERTICAL_OUT[after.vt ?? 0]);
      if (changed.has('tb'))
        node.set('wrapText', after.tb === 3 ? 1 : undefined);
      if (changed.has('tr')) {
        const a = after.tr?.a ?? 0;
        node.set(
          'textRotation',
          after.tr?.v ? 255 : a ? (a > 0 ? 90 + a : -a) : undefined
        );
      }
      if (changed.has('pd')) {
        const indent = Math.round((after.pd?.l ?? 0) / INDENT);
        node.set('indent', indent || undefined);
        // Excel only applies an indent to left- or right-aligned text.
        if (indent && !node.get('horizontal')) node.set('horizontal', 'left');
      }
      if (!node.attributes().length) node.remove();
      xf.set('applyAlignment', 1);
    }
    const index = this.add(list, xf);
    this.table.formats[index] = after;
    return index;
  }

  private font(
    old: XmlNode | undefined,
    after: CellStyle,
    changed: Set<string>
  ): XmlNode {
    const p = this.p;
    const fresh = xml(
      `<${p}font>${fontXml({ ...after, ff: after.ff ?? 'Calibri', fs: after.fs ?? 11 }, p)}</${p}font>`
    );
    if (!old) return fresh;
    // Unchanged properties keep their own XML, such as theme colors.
    const tags: Record<string, string> = {
      b: 'bl',
      i: 'it',
      strike: 'st',
      u: 'ul',
      vertAlign: 'va',
      sz: 'fs',
      color: 'cl',
      name: 'ff',
      family: 'ff',
      charset: 'ff',
      scheme: 'ff'
    };
    const order = [
      'b',
      'i',
      'strike',
      'condense',
      'extend',
      'outline',
      'shadow',
      'u',
      'vertAlign',
      'sz',
      'color',
      'name',
      'family',
      'charset',
      'scheme'
    ];
    const kept = order.flatMap((tag) => {
      const from = changed.has(tags[tag] ?? '') ? fresh : old;
      const node = from.child(tag);
      return node ? [xml((node.serialize()))] : [];
    });
    const font = xml(`<${p}font></${p}font>`);
    font.setChildren(kept);
    return font;
  }

  private numberFormat(pattern: string): number {
    for (const [id, code] of Object.entries(BUILTIN_FORMATS))
      if (code === pattern && this.table.format(Number(id)) === pattern)
        return Number(id);
    const list = this.list('numFmts', ['fonts', 'fills']);
    let max = 163;
    for (const node of list.elements('numFmt')) {
      const id = Number(node.get('numFmtId'));
      if (node.get('formatCode') === pattern) return id;
      max = Math.max(max, id);
    }
    this.add(
      list,
      xml(
        `<${this.p}numFmt numFmtId="${max + 1}" formatCode="${encodeAttr(pattern)}"/>`
      )
    );
    return max + 1;
  }

  /** Adds a format for conditional formatting and returns its index. */
  differential(style: CellStyle): number {
    const p = this.p;
    const list = this.list('dxfs', ['tableStyles', 'colors', 'extLst']);
    const font = fontXml({ ...style, ff: undefined, fs: undefined }, p);
    const format = style.n?.pattern
      ? `<${p}numFmt numFmtId="${this.numberFormat(style.n.pattern)}" formatCode="${encodeAttr(style.n.pattern)}"/>`
      : '';
    return this.add(
      list,
      xml(
        `<${p}dxf>${font ? `<${p}font>${font}</${p}font>` : ''}${format}${
          style.bg?.rgb
            ? `<${p}fill><${p}patternFill patternType="solid">${colorXml('fgColor', style.bg, p)}${colorXml('bgColor', style.bg, p)}</${p}patternFill></${p}fill>`
            : ''
        }${style.bd && Object.values(style.bd).some((b) => b?.s) ? borderXml({ bd: { ...style.bd, tl_br: null, bl_tr: null } }, p, true).replace(/<[^>]*diagonal\/>/, '') : ''}</${p}dxf>`
      )
    );
  }
}

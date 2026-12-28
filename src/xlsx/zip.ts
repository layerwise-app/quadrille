import { deflateSync, Inflate } from 'fflate';

/** Why a file can't be opened, in words the person can act on. */
export class FileRefusedError extends Error {
  constructor(
    readonly reason:
      | 'too-large'
      | 'zip-bomb'
      | 'too-many-cells'
      | 'too-many-merges'
      | 'legacy-xls'
      | 'macro-file'
      | 'password'
      | 'not-a-workbook'
      | 'damaged',
    message: string
  ) {
    super(message);
    this.name = 'FileRefusedError';
  }
}

type Entry = {
  name: string;
  method: number;
  flags: number;
  crc: number;
  compressedSize: number;
  size: number;
  time: number;
  /** Raw compressed bytes; copied to the output untouched. */
  raw: Uint8Array;
};

const decoder = new TextDecoder('utf-8');
const encoder = new TextEncoder();

const CRC_TABLE = /* @__PURE__ */ (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

export function crc32(data: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < data.length; i++)
    c = CRC_TABLE[(c ^ data[i]!) & 0xff]! ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

const damaged = () =>
  new FileRefusedError(
    'damaged',
    'This file is damaged and can’t be read. Open it in Excel, save a new copy, and try that one.'
  );

/**
 * A zip package that remembers every entry's compressed bytes. Entries nobody
 * writes to are copied to the output exactly as they came in.
 */
export class Zip {
  private entries = new Map<string, Entry>();
  private pending = new Map<string, Uint8Array>();
  private cache = new Map<string, string>();
  /** Parts whose content differs from the file that was opened. */
  readonly touched = new Set<string>();

  static empty(): Zip {
    return new Zip();
  }

  static open(
    data: Uint8Array,
    limits: { maxUnzippedBytes: number } = { maxUnzippedBytes: 400_000_000 }
  ): Zip {
    const zip = new Zip();
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    let end = data.length - 22;
    const stop = Math.max(0, end - 65535);
    while (end >= stop && view.getUint32(end, true) !== 0x06054b50) end--;
    if (end < stop || end < 0) throw damaged();
    const count = view.getUint16(end + 10, true);
    let at = view.getUint32(end + 16, true);
    if (at === 0xffffffff || count === 0xffff) throw damaged();
    let total = 0;
    for (let i = 0; i < count; i++) {
      if (at + 46 > data.length || view.getUint32(at, true) !== 0x02014b50)
        throw damaged();
      const flags = view.getUint16(at + 8, true);
      const compressedSize = view.getUint32(at + 20, true);
      const size = view.getUint32(at + 24, true);
      const nameLength = view.getUint16(at + 28, true);
      const local = view.getUint32(at + 42, true);
      const name = decoder
        .decode(data.subarray(at + 46, at + 46 + nameLength))
        .replace(/\\/g, '/')
        .replace(/^\//, '');
      total += size;
      // Checked from the directory, before a single part is unpacked.
      if (total > limits.maxUnzippedBytes) throw tooMuch(limits);
      if (flags & 1)
        throw new FileRefusedError(
          'password',
          'This file is locked with a password. Remove the password in Excel (File, Info, Protect Workbook), save it, and open it again.'
        );
      if (local + 30 > data.length || view.getUint32(local, true) !== 0x04034b50)
        throw damaged();
      const start =
        local +
        30 +
        view.getUint16(local + 26, true) +
        view.getUint16(local + 28, true);
      if (start + compressedSize > data.length) throw damaged();
      if (!name.endsWith('/'))
        zip.entries.set(name, {
          name,
          method: view.getUint16(at + 10, true),
          flags: flags & 0x0800,
          crc: view.getUint32(at + 16, true),
          compressedSize,
          size,
          time: view.getUint32(at + 12, true),
          raw: data.subarray(start, start + compressedSize)
        });
      at +=
        46 +
        nameLength +
        view.getUint16(at + 30, true) +
        view.getUint16(at + 32, true);
    }
    return zip;
  }

  names(): string[] {
    const names = [...this.entries.keys()];
    for (const name of this.pending.keys())
      if (!this.entries.has(name)) names.push(name);
    return names;
  }

  /** Part names are case-insensitive in the packaging standard. */
  resolve(name: string): string | undefined {
    if (this.entries.has(name) || this.pending.has(name)) return name;
    const lower = name.toLowerCase();
    return this.names().find((n) => n.toLowerCase() === lower);
  }

  has(name: string): boolean {
    return this.resolve(name) !== undefined;
  }

  bytes(name: string): Uint8Array {
    const key = this.resolve(name);
    if (key === undefined) throw damaged();
    const written = this.pending.get(key);
    if (written) return written;
    const entry = this.entries.get(key)!;
    if (entry.method === 0) return entry.raw;
    if (entry.method !== 8) throw damaged();
    return inflate(entry);
  }

  text(name: string): string {
    const key = this.resolve(name) ?? name;
    const cached = this.cache.get(key);
    if (cached !== undefined) return cached;
    const bytes = this.bytes(key);
    const text =
      bytes[0] === 0xff && bytes[1] === 0xfe
        ? new TextDecoder('utf-16le').decode(bytes)
        : decoder.decode(bytes);
    // Worksheets are read once and can be large, so they aren't kept.
    if (text.length < 2_000_000) this.cache.set(key, text);
    return text;
  }

  write(name: string, content: string | Uint8Array): void {
    const key = this.resolve(name) ?? name;
    this.pending.set(
      key,
      typeof content === 'string' ? encoder.encode(content) : content
    );
    this.cache.delete(key);
    this.touched.add(key);
  }

  remove(name: string): void {
    const key = this.resolve(name);
    if (key === undefined) return;
    this.pending.delete(key);
    this.entries.delete(key);
    this.cache.delete(key);
    this.touched.add(key);
  }

  save(): Uint8Array {
    const now = new Date();
    const time =
      ((((now.getFullYear() - 1980) << 9) |
        ((now.getMonth() + 1) << 5) |
        now.getDate()) *
        65536 +
        ((now.getHours() << 11) |
          (now.getMinutes() << 5) |
          (now.getSeconds() >> 1))) >>>
      0;
    const out: Entry[] = this.names().map((name) => {
      const written = this.pending.get(name);
      if (!written) return this.entries.get(name)!;
      const raw = deflateSync(written, { level: 6 });
      return {
        name,
        method: 8,
        flags: 0x0800,
        crc: crc32(written),
        compressedSize: raw.length,
        size: written.length,
        time,
        raw
      };
    });
    // [Content_Types].xml goes first, as Excel writes it.
    out.sort(
      (a, b) =>
        Number(b.name === '[Content_Types].xml') -
        Number(a.name === '[Content_Types].xml')
    );
    const names = out.map((entry) => encoder.encode(entry.name));
    const size = out.reduce(
      (sum, entry, i) => sum + 76 + names[i]!.length * 2 + entry.raw.length,
      22
    );
    const result = new Uint8Array(size);
    const view = new DataView(result.buffer);
    const offsets: number[] = [];
    let at = 0;
    out.forEach((entry, i) => {
      offsets.push(at);
      view.setUint32(at, 0x04034b50, true);
      view.setUint16(at + 4, 20, true);
      writeEntry(view, at + 6, entry, names[i]!.length);
      result.set(names[i]!, at + 30);
      result.set(entry.raw, at + 30 + names[i]!.length);
      at += 30 + names[i]!.length + entry.raw.length;
    });
    const directory = at;
    out.forEach((entry, i) => {
      view.setUint32(at, 0x02014b50, true);
      view.setUint16(at + 4, 20, true);
      view.setUint16(at + 6, 20, true);
      writeEntry(view, at + 8, entry, names[i]!.length);
      view.setUint32(at + 42, offsets[i]!, true);
      result.set(names[i]!, at + 46);
      at += 46 + names[i]!.length;
    });
    view.setUint32(at, 0x06054b50, true);
    view.setUint16(at + 8, out.length, true);
    view.setUint16(at + 10, out.length, true);
    view.setUint32(at + 12, at - directory, true);
    view.setUint32(at + 16, directory, true);
    return result;
  }
}

function writeEntry(view: DataView, at: number, entry: Entry, name: number) {
  view.setUint16(at, entry.flags, true);
  view.setUint16(at + 2, entry.method, true);
  view.setUint32(at + 4, entry.time, true);
  view.setUint32(at + 8, entry.crc, true);
  view.setUint32(at + 12, entry.compressedSize, true);
  view.setUint32(at + 16, entry.size, true);
  view.setUint16(at + 20, name, true);
}

function tooMuch(limits: { maxUnzippedBytes: number }) {
  return new FileRefusedError(
    'zip-bomb',
    `This file unpacks to more than ${Math.round(limits.maxUnzippedBytes / 1_000_000)} MB, so it wasn’t opened. If it’s a real workbook, split it into smaller files.`
  );
}

/** Unpacks in steps and stops as soon as a part grows past its stated size. */
function inflate(entry: Entry): Uint8Array {
  const out = new Uint8Array(entry.size);
  let at = 0;
  const stream = new Inflate((chunk) => {
    if (at + chunk.length > entry.size)
      throw new FileRefusedError(
        'zip-bomb',
        'This file unpacks to more than it says it does, so it wasn’t opened.'
      );
    out.set(chunk, at);
    at += chunk.length;
  });
  try {
    const step = 1 << 16;
    for (let i = 0; i < entry.raw.length; i += step)
      stream.push(
        entry.raw.subarray(i, i + step),
        i + step >= entry.raw.length
      );
  } catch (error) {
    if (error instanceof FileRefusedError) throw error;
    throw damaged();
  }
  if (at !== entry.size) throw damaged();
  return out;
}

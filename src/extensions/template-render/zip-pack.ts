import { Buffer } from 'buffer';
import JSZip from 'jszip';
import {
  knownBytes,
  readFast,
  readFastAsync,
} from '../../helper/archive/jszip-fast-read';
import { bytesEqual } from '../bytes';

/**
 * What parts were packed to, by name: packing the same content again (the
 * same text, or for a part set as bytes the same bytes) takes the CRC and
 * compressed bytes from here.
 */
export type PackCache = {
  get(name: string, content: Buffer | string): Packed | undefined;
  set(name: string, content: Buffer | string, packed: Packed): void;
};

/** A part as deflated: CRC and size of its bytes, the compressed bytes. */
export type Packed = { crc: number; size: number; data: Buffer };

/** Raw deflate (no zlib header) of a part. */
export type DeflateRaw = (content: Buffer, name: string) => Promise<Buffer>;

/**
 * Packs a JSZip into a .pptx, deflating with `deflateRaw` (Node's zlib in
 * ./zip-writer.ts, CompressionStream in ./zip-writer.browser.ts): the job of
 * `zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })`,
 * about four times faster. JSZip deflates in JavaScript (pako), with a
 * fresh compressor per part and a macrotask per chunk; a deck has dozens of
 * small XML parts, so most of that time is overhead.
 *
 * Parts taken over unchanged from the template keep their compressed bytes,
 * as with JSZip; stored pictures and other binary parts also stay stored,
 * and pictures the render adds (JPEG, PNG, GIF) are stored as PowerPoint
 * does (JSZip deflated them, for about 1 % less, at most of the time it
 * took to pack a deck with photos). No ZIP64, which JSZip cannot write
 * either: a deck above 4 GB or 65535 parts is an error.
 *
 * A part with the same bytes as a deflated part of `template` (a copied
 * chart, a slide without tags, a master written back unchanged) takes that
 * part's compressed bytes instead of being deflated again, if the template
 * part has been unpacked before. In the browser each deflate needs a
 * stream of its own, which took most of the time of packing a deck.
 */
export const packPptx = async (
  zip: JSZip,
  deflateRaw: DeflateRaw,
  crc32: (data: Buffer) => number = crc32Table,
  template?: JSZip,
  cache?: PackCache,
): Promise<Buffer> => {
  const names = partNames(zip);
  await repairChecksums(zip, names, crc32);
  const same = template ? sameBytes(template) : undefined;

  // Each outstanding zlib stream holds native buffers, even when it is
  // waiting for a worker. Bound the number of open streams per deck.
  const entries = new Array<Entry>(names.length);
  let next = 0;
  const worker = async () => {
    while (next < names.length) {
      const index = next++;
      entries[index] = await entryOf(
        zip.files[names[index]],
        deflateRaw,
        crc32,
        same,
        cache,
      );
    }
  };
  await Promise.all(Array.from({ length: Math.min(8, names.length) }, worker));

  const size = entries.reduce(
    (sum, e) => sum + 30 + e.name.length + e.data.length,
    0,
  );
  if (size > 0xfffffffe) {
    throw new Error(`the deck has ${size} bytes, a .pptx can hold 4 GB`);
  }
  const long = entries.find((e) => e.name.length > 0xffff);
  if (long) {
    throw new Error(
      `a part name has ${long.name.length} bytes, a .pptx can hold ${0xffff}`,
    );
  }

  // one buffer, headers written through a DataView: the `buffer` package
  // allocates and writes in JavaScript, which took a share of packing
  const directory = entries.reduce((sum, e) => sum + 46 + e.name.length, 0);
  const out = Buffer.alloc(size + directory + 22);
  const view = new DataView(out.buffer, out.byteOffset, out.byteLength);
  let offset = 0;
  let at = size;
  for (const entry of entries) {
    view.setUint32(offset, 0x04034b50, true);
    writeCommon(view, offset + 4, entry);
    out.set(entry.name, offset + 30);
    out.set(entry.data, offset + 30 + entry.name.length);

    view.setUint32(at, 0x02014b50, true);
    view.setUint16(at + 4, 20, true); // made by: 2.0, MS-DOS
    writeCommon(view, at + 6, entry);
    // comment length, disk number, internal and external attributes: 0
    view.setUint32(at + 42, offset, true);
    out.set(entry.name, at + 46);

    offset += 30 + entry.name.length + entry.data.length;
    at += 46 + entry.name.length;
  }
  view.setUint32(at, 0x06054b50, true);
  view.setUint16(at + 8, entries.length, true);
  view.setUint16(at + 10, entries.length, true);
  view.setUint32(at + 12, directory, true);
  view.setUint32(at + 16, offset, true);
  return out;
};

type Entry = {
  name: Uint8Array;
  /** The bytes as stored. */
  data: Uint8Array;
  method: 0 | 8;
  crc: number;
  size: number;
  date: Date;
};

/** The fields local and central headers share, from `at` on. */
const writeCommon = (view: DataView, at: number, entry: Entry): void => {
  view.setUint16(at, 20, true); // version needed: 2.0
  view.setUint16(at + 2, 0x0800, true); // names are UTF-8
  view.setUint16(at + 4, entry.method, true);
  const { date } = entry;
  view.setUint16(
    at + 6,
    (date.getUTCHours() << 11) |
      (date.getUTCMinutes() << 5) |
      (date.getUTCSeconds() >> 1),
    true,
  );
  view.setUint16(
    at + 8,
    (Math.max(date.getUTCFullYear() - 1980, 0) << 9) |
      ((date.getUTCMonth() + 1) << 5) |
      date.getUTCDate(),
    true,
  );
  view.setUint32(at + 10, entry.crc >>> 0, true);
  view.setUint32(at + 14, entry.data.length, true);
  view.setUint32(at + 18, entry.size, true);
  view.setUint16(at + 22, entry.name.length, true);
  view.setUint16(at + 24, 0, true); // extra field length
};

/** JSZip's view of a part loaded from a file and not changed since. */
type Loaded = {
  compressedSize: number;
  uncompressedSize: number;
  crc32: number;
  compression: { magic: string };
  compressedContent: Uint8Array;
};

const isLoaded = (data: unknown): data is Loaded =>
  !!data &&
  typeof data === 'object' &&
  'compressedContent' in data &&
  'compression' in data &&
  (data as Loaded).compressedContent instanceof Uint8Array &&
  (data as Loaded).compressedContent.length === (data as Loaded).compressedSize;

const DEFLATE = '\x08\x00';
const STORE = '\x00\x00';

/**
 * JSZip's loaded data whose bytes match the CRC of their zip header. It is
 * shared by all copies of a part (../part-copy).
 */
export const crcChecked = new WeakSet<object>();

/**
 * Parts kept as compressed in the template take their CRC over, and JSZip
 * never checks it: a part with a wrong one is packed again from its bytes.
 * One at a time, a part can inflate to 1 GB. Rejects for a part that cannot
 * be read, which would be as unreadable in the deck.
 */
const repairChecksums = async (
  zip: JSZip,
  names: string[],
  crc32: (data: Buffer) => number,
): Promise<void> => {
  for (const name of names) {
    const file = zip.files[name];
    const data = (file as unknown as { _data: unknown })._data;
    if (!isLoaded(data) || crcChecked.has(data)) continue;
    let bytes: Uint8Array;
    try {
      bytes =
        knownBytes(file) ??
        ((await readFastAsync(file, 'nodebuffer', false)) as Buffer) ??
        (await file.async('uint8array'));
    } catch (error) {
      throw new Error(
        `${name}: damaged in the template (${(error as Error).message})`,
        { cause: error },
      );
    }
    if (crc32(bufferOf(bytes)) >>> 0 === data.crc32 >>> 0) crcChecked.add(data);
    else zip.file(name, bytes, { date: file.date });
  }
};

/** Parts that deflate well. */
const XML = /\.(xml|rels|vml)$/i;

/** Formats that are compressed already: deflate hardly shrinks them. */
const COMPRESSED = /\.(jpe?g|png|gif|webp|mp4|m4v|mov|mp3|m4a|zip)$/i;

const bufferOf = (data: Uint8Array): Buffer =>
  Buffer.from(data.buffer, data.byteOffset, data.byteLength);

// The `buffer` package encodes UTF-8 in JavaScript, TextEncoder natively.
// Both write U+FFFD for a lone surrogate, as Node does.
const encoder = new TextEncoder();

/** A part's name as UTF-8; byte by byte for ASCII, the usual case. */
const utf8Name = (name: string): Uint8Array => {
  const bytes = new Uint8Array(name.length);
  for (let i = 0; i < name.length; i++) {
    const c = name.charCodeAt(i);
    if (c > 0x7f) return encoder.encode(name);
    bytes[i] = c;
  }
  return bytes;
};

/** Compressed bytes of a template part with these bytes, if known. */
type SameBytes = (content: Buffer, crc: number) => Uint8Array | undefined;

/**
 * Finds deflated parts of `template` by CRC and size and compares the
 * bytes with the part as unpacked before (it never unpacks one here). The
 * CRC of the zip header only narrows the search: the entry gets its own.
 */
const sameBytes = (template: JSZip): SameBytes => {
  let index: Map<string, Loaded[]> | undefined;
  const parts = new Map<Loaded, JSZip.JSZipObject>();
  return (content, crc) => {
    if (!index) {
      index = new Map();
      for (const file of Object.values(template.files)) {
        const data = (file as unknown as { _data: unknown })._data;
        if (!isLoaded(data) || data.compression.magic !== DEFLATE) continue;
        const key = `${data.crc32 >>> 0}:${data.uncompressedSize}`;
        const bucket = index.get(key);
        if (bucket) bucket.push(data);
        else index.set(key, [data]);
        parts.set(data, file);
      }
    }
    for (const data of index.get(`${crc}:${content.length}`) ?? []) {
      const known = knownBytes(parts.get(data));
      if (known && bytesEqual(known, content)) return data.compressedContent;
    }
    return undefined;
  };
};

/**
 * The text a part was set to with `zip.file(name, string)`. JSZip's
 * browser build keeps it as a promise, and reading it through JSZip waits
 * a macrotask per chunk. With a lone surrogate (JSZip encodes it its own
 * way) it is left to JSZip.
 */
const writtenText = async (
  file: JSZip.JSZipObject,
  data: unknown,
): Promise<string | undefined> => {
  if (binary(file)) return undefined;
  if (typeof data === 'string') return data;
  if (!(data instanceof Promise)) return undefined;
  const value: unknown = await data;
  return typeof value === 'string' && !/[\uD800-\uDFFF]/.test(value)
    ? value
    : undefined;
};

/** Whether a string part holds bytes (one per character), not text. */
const binary = (file: JSZip.JSZipObject): boolean =>
  !!(file as unknown as { _dataBinary?: boolean })._dataBinary;

/** The parts, without folder entries; `[Content_Types].xml` first. */
const partNames = (zip: JSZip): string[] => {
  const names = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  // PowerPoint expects nothing about the order, but this is the usual one
  const first = names.indexOf('[Content_Types].xml');
  if (first > 0) names.unshift(...names.splice(first, 1));
  if (names.length > 0xffff) {
    throw new Error(
      `the deck has ${names.length} parts, a .pptx can hold ${0xffff}`,
    );
  }
  return names;
};

/**
 * JSZip's own packing, which deflates in JavaScript (pako), with the same
 * entries as packPptx.
 */
export const generateWithJszip = async (zip: JSZip): Promise<Buffer> => {
  // the same part objects: unchanged parts keep their compressed bytes
  const parts = new JSZip();
  const names = partNames(zip);
  await repairChecksums(zip, names, crc32Table);
  names.forEach((name) => (parts.files[name] = zip.files[name]));
  // 'uint8array': JSZip refuses 'nodebuffer' without a global Buffer
  const bytes = await parts.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
  });
  return bufferOf(bytes);
};

const entryOf = async (
  file: JSZip.JSZipObject,
  deflateRaw: DeflateRaw,
  crc32: (data: Buffer) => number,
  same?: SameBytes,
  cache?: PackCache,
): Promise<Entry> => {
  const name = utf8Name(file.name);
  const date = file.date ?? new Date();
  // internal, but what JSZip itself reuses for unchanged parts
  const data = (file as unknown as { _data: unknown })._data;
  // Deflated parts as they are. Stored media too: PowerPoint stores
  // pictures and videos, which deflate hardly shrinks
  if (
    isLoaded(data) &&
    (data.compression.magic === DEFLATE ||
      (data.compression.magic === STORE && !XML.test(file.name)))
  ) {
    return {
      name,
      data: data.compressedContent,
      method: data.compression.magic === DEFLATE ? 8 : 0,
      crc: data.crc32,
      size: data.uncompressedSize,
      date,
    };
  }
  // other stored parts are deflated, as JSZip does with 'DEFLATE'
  const text = await writtenText(file, data);
  const stored = COMPRESSED.test(file.name);
  // text compares without encoding it first
  const unchanged =
    text === undefined || stored ? undefined : cache?.get(file.name, text);
  if (unchanged) return { name, method: 8, ...unchanged, date };
  const content =
    isLoaded(data) && data.compression.magic === STORE
      ? bufferOf(data.compressedContent)
      : text !== undefined
        ? bufferOf(encoder.encode(text))
        : ((readFast(file, 'nodebuffer', false) as Buffer | undefined) ??
          bufferOf(await file.async('uint8array')));
  // pictures and videos added by the render (IMAGE): already compressed
  if (stored) {
    const crc = crc32(content);
    return { name, data: content, method: 0, crc, size: content.length, date };
  }
  let packed = text === undefined ? cache?.get(file.name, content) : undefined;
  if (!packed) {
    const crc = crc32(content);
    const known = same?.(content, crc);
    packed = {
      crc,
      size: content.length,
      data: known ? bufferOf(known) : await deflateRaw(content, file.name),
    };
    cache?.set(file.name, text ?? content, packed);
  }
  return { name, method: 8, ...packed, date };
};

let tables: Int32Array[] | undefined;

/** The CRC table, and seven more to take eight bytes at a time. */
const crcTables = (): Int32Array[] => {
  if (tables) return tables;
  const first = Int32Array.from({ length: 256 }, (_, n) => {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c;
  });
  const all = [first];
  for (let k = 1; k < 8; k++) {
    all.push(all[k - 1].map((c) => first[c & 0xff] ^ (c >>> 8)));
  }
  tables = all;
  return all;
};

/** CRC-32 of a part, from tables (slicing by 8). */
export const crc32Table = (data: Uint8Array): number => {
  const [t0, t1, t2, t3, t4, t5, t6, t7] = crcTables();
  const n = data.length;
  let crc = -1;
  let i = 0;
  for (; i + 8 <= n; i += 8) {
    const low =
      crc ^
      (data[i] |
        (data[i + 1] << 8) |
        (data[i + 2] << 16) |
        (data[i + 3] << 24));
    crc =
      t7[low & 0xff] ^
      t6[(low >>> 8) & 0xff] ^
      t5[(low >>> 16) & 0xff] ^
      t4[low >>> 24] ^
      t3[data[i + 4]] ^
      t2[data[i + 5]] ^
      t1[data[i + 6]] ^
      t0[data[i + 7]];
  }
  for (; i < n; i++) crc = t0[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  return (crc ^ -1) >>> 0;
};

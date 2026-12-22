import { Buffer } from 'buffer';
import JSZip from 'jszip';

/** Browser counterpart of jszip-fast-read.ts. */
export const SYNC_INFLATE_MAX = 1024 * 1024;

/** As in Node: the largest part a template may hold, by its zip header. */
export const MAX_PART_SIZE = 1024 ** 3;

const checkSize = (file: JSZip.JSZipObject): void => {
  const size = (file as unknown as { _data?: { uncompressedSize?: unknown } })
    ._data?.uncompressedSize;
  // JSZip reads the header size as signed: 2 GiB and more come out negative
  if (
    Number.isInteger(size) &&
    ((size as number) < 0 || (size as number) > MAX_PART_SIZE)
  ) {
    throw new Error(
      `${file.name}: the zip header gives more than the ` +
        `${MAX_PART_SIZE} bytes a part may have (zip bomb?)`,
    );
  }
};

// JSZip replaces the object on write. The source and output archives share
// unchanged objects, so a replacement automatically invalidates the entry.
const parts = new WeakMap<JSZip.JSZipObject, string | Buffer>();
// Loaded parts to keep in `parts` once read, see keepReads in Node's version.
const keptReads = new WeakSet<JSZip.JSZipObject>();
// Their text, decoded once: the same string each render also makes the
// parse cache's lookup cheap (its hash is computed once).
const texts = new WeakMap<JSZip.JSZipObject, string>();
const encoder = new TextEncoder();
const utf8 = new TextDecoder('utf-8', { ignoreBOM: true });

export const rememberWritten = (
  file: JSZip.JSZipObject | undefined,
  data: string | Buffer,
): void => {
  if (file && (typeof data === 'string' || Buffer.isBuffer(data)))
    parts.set(file, data);
};

/** Keeps the XML parts of `zip` unpacked once they are read. */
export const keepReads = (zip: JSZip): void =>
  Object.values(zip.files).forEach((file) => {
    if (/\.(xml|rels)$/i.test(file.name)) keptReads.add(file);
  });

/** As in Node: `to` shares what was read of `from`. */
export const shareReads = (
  from: JSZip.JSZipObject,
  to?: JSZip.JSZipObject,
): boolean => {
  const bytes = parts.get(from);
  if (!keptReads.has(from) || bytes === undefined) return false;
  if (to) {
    keptReads.add(to);
    parts.set(to, bytes);
    const text = texts.get(from);
    if (text !== undefined) texts.set(to, text);
  }
  return true;
};

/** As in Node: whether keepReads named the part. */
export const isKept = (file: object): boolean =>
  keptReads.has(file as JSZip.JSZipObject);

/** As in Node: the bytes of a kept, loaded part read before. */
export const knownBytes = (
  file: JSZip.JSZipObject | undefined,
): Uint8Array | undefined => {
  if (!file || !keptReads.has(file)) return undefined;
  const data = parts.get(file);
  return typeof data === 'string' ? undefined : data;
};

const asBuffer = (bytes: Uint8Array): Buffer =>
  Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);

export const readFast = (
  file: JSZip.JSZipObject,
  type: 'string' | 'nodebuffer',
  copy = true,
): string | Buffer | undefined => {
  checkSize(file);
  const data = parts.get(file);
  if (data === undefined) return undefined;
  if (typeof data === 'string') {
    return type === 'string' ? data : asBuffer(encoder.encode(data));
  }
  if (type === 'string') return textOf(file, data);
  return copy ? Buffer.from(data) : data;
};

/** `bytes` (the part's) decoded, kept for a part keepReads names. */
const textOf = (file: JSZip.JSZipObject, bytes: Uint8Array): string => {
  if (!keptReads.has(file)) return utf8.decode(bytes);
  let text = texts.get(file);
  if (text === undefined) {
    text = utf8.decode(bytes);
    texts.set(file, text);
  }
  return text;
};

type Loaded = {
  uncompressedSize: number;
  compressedContent: Uint8Array;
  compression: { magic: string };
};

const tooLarge = (file: JSZip.JSZipObject, size: number) =>
  new Error(
    `${file.name}: inflates to more than the ${size} bytes the ` +
      'zip header gives (corrupt file or zip bomb)',
  );

/** JSZip's StreamHelper; public in JSZip, missing from its types. */
type StreamHelper = {
  on(event: 'data', fn: (chunk: Uint8Array) => void): StreamHelper;
  on(event: 'error', fn: (error: Error) => void): StreamHelper;
  on(event: 'end', fn: () => void): StreamHelper;
  pause(): StreamHelper;
  resume(): StreamHelper;
};

/**
 * A part loaded from the file, inflated by JSZip as a stream that stops
 * past the size of its header. JSZip itself compares the sizes only after
 * inflating everything: a zip bomb with a false size (225 KB, header 4 KB)
 * took 387 MB first.
 */
const readBounded = (
  file: JSZip.JSZipObject,
  size: number,
): Promise<Uint8Array> =>
  new Promise((resolve, reject) => {
    const chunks: Uint8Array[] = [];
    let total = 0;
    const stream = (
      file as unknown as { internalStream(type: string): StreamHelper }
    ).internalStream('uint8array');
    stream
      .on('data', (chunk: Uint8Array) => {
        total += chunk.length;
        if (total > size) {
          stream.pause();
          reject(tooLarge(file, size));
          return;
        }
        chunks.push(chunk);
      })
      .on('error', reject)
      .on('end', () => {
        const bytes = new Uint8Array(total);
        let at = 0;
        for (const chunk of chunks) {
          bytes.set(chunk, at);
          at += chunk.length;
        }
        resolve(bytes);
      })
      .resume();
  });

/** As in Node, but inflated by JSZip, which stops at the first data. */
export const readPrefix = (
  file: JSZip.JSZipObject,
): Promise<Uint8Array | undefined> =>
  new Promise((resolve, reject) => {
    const data = (file as unknown as { _data?: Loaded })._data;
    const content = data?.compressedContent;
    if (!(content instanceof Uint8Array)) {
      resolve(undefined);
      return;
    }
    if (data.compression?.magic !== '\x08\x00') {
      resolve(content.subarray(0, 512));
      return;
    }
    const stream = (
      file as unknown as { internalStream(type: string): StreamHelper }
    ).internalStream('uint8array');
    stream
      .on('data', (chunk: Uint8Array) => {
        if (!chunk.length) return;
        stream.pause();
        resolve(chunk);
      })
      .on('error', reject)
      .on('end', () => resolve(new Uint8Array(0)))
      .resume();
  });

/**
 * Native raw deflate when available. Older browsers use bounded JSZip, and
 * so do streams the native decoder refuses: JSZip and Node's zlib ignore
 * bytes after the end of the deflate data, DecompressionStream does not.
 */
const inflate = async (
  file: JSZip.JSZipObject,
  data: Loaded,
): Promise<Uint8Array> => {
  const { compressedContent: bytes, uncompressedSize: size } = data;
  let stream: DecompressionStream;
  try {
    stream = new DecompressionStream('deflate-raw');
  } catch {
    return readBounded(file, size);
  }
  // Each write can expand in full before the first read. Bound the input
  // as well, even for an entry claiming a tiny uncompressed size.
  const writer = stream.writable.getWriter();
  const write = async () => {
    for (let at = 0; at < bytes.length; at += 4096) {
      await writer.write(
        bytes.subarray(at, at + 4096) as Uint8Array<ArrayBuffer>,
      );
    }
    await writer.close();
  };
  const writing = write();
  // A read error or cancellation also rejects the concurrent writer.
  writing.catch((): void => undefined);
  const reader = stream.readable.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      total += value.length;
      if (total > size) break;
      chunks.push(value);
    }
    if (total <= size) await writing;
  } catch {
    return readBounded(file, size);
  }
  if (total > size) {
    // not awaited: the size is what the caller needs to hear about
    reader.cancel().catch((): void => undefined);
    throw tooLarge(file, size);
  }
  if (total !== size)
    throw new Error(file.name + ': incorrect uncompressed size');
  return chunks.length === 1 ? chunks[0] : Buffer.concat(chunks, total);
};

export const readFastAsync = async (
  file: JSZip.JSZipObject,
  type: 'string' | 'nodebuffer',
  copy = true,
): Promise<string | Buffer | undefined> => {
  const fast = readFast(file, type, copy);
  if (fast !== undefined) return fast;
  const data = (file as unknown as { _data?: Loaded })._data;
  const size = data?.uncompressedSize;
  if (data?.compressedContent instanceof Uint8Array && Number.isInteger(size)) {
    if (
      data.compression?.magic === '\x00\x00' &&
      data.compressedContent.length === size
    ) {
      // STORE is a view into the template. Never give it out for mutation.
      const bytes = data.compressedContent;
      if (type === 'string') return utf8.decode(bytes);
      return copy ? Buffer.from(bytes) : asBuffer(bytes);
    }
    const bytes = asBuffer(
      data.compression?.magic === '\x08\x00'
        ? await inflate(file, data)
        : await readBounded(file, size),
    );
    // Keep original bytes: untrustedTemplate must see UTF-16 BOMs and
    // invalid UTF-8 even if a previous render requested the part as text.
    const cache = size <= SYNC_INFLATE_MAX && keptReads.has(file);
    if (cache) parts.set(file, bytes);
    if (type === 'string') return cache ? textOf(file, bytes) : utf8.decode(bytes);
    return cache && copy ? Buffer.from(bytes) : bytes;
  }
  // JSZip stores direct zip.file(name, xml) writes as promises.
  if (
    data instanceof Promise &&
    !(file as unknown as { _dataBinary?: boolean })._dataBinary
  ) {
    const value = await data;
    if (typeof value === 'string')
      return type === 'string' ? value : asBuffer(encoder.encode(value));
  }
  if (type === 'string') return undefined;
  return asBuffer(await file.async('uint8array'));
};

/** What JSZip.loadAsync would read of a zip, before it does. */
export type ZipDirectory = {
  entries: number;
  /** Bytes of all entry names and comments, as JSZip decodes them. */
  names: number;
  /** Two entries point at the same local header. */
  shared: boolean;
};

const CENTRAL_HEADER = 0x02014b50;
const END = 0x06054b50;
const ZIP64_END = 0x06064b50;
const ZIP64_LOCATOR = 0x07064b50;
const ZIP64_FIELD = 0x0001;

const bytesOf = (content: unknown): Uint8Array | undefined => {
  if (ArrayBuffer.isView(content)) {
    const { buffer, byteOffset, byteLength } = content;
    return new Uint8Array(buffer, byteOffset, byteLength);
  }
  // not instanceof: the buffer may come from another realm
  return Object.prototype.toString.call(content) === '[object ArrayBuffer]'
    ? new Uint8Array(content as ArrayBuffer)
    : undefined;
};

/**
 * Walks the central directory exactly as JSZip does (the last end record,
 * ZIP64, data before the zip, 64-bit numbers cut to 32 bits), so that both
 * see the same entries. JSZip decodes and keeps the name of every entry
 * from its local header: 60,000 entries of 47 bytes that share one header
 * with a 64 KB name take gigabytes. Undefined for what JSZip refuses.
 */
export const readZipDirectory = (
  content: unknown,
): ZipDirectory | undefined => {
  const bytes = bytesOf(content);
  if (!bytes) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const i32 = (at: number) => view.getInt32(at, true);
  const is = (at: number, signature: number) =>
    at >= 0 && at + 4 <= bytes.length && i32(at) === signature;
  const lastIndexOf = (signature: number) => {
    let at = bytes.length - 4;
    while (at >= 0 && (bytes[at] !== 0x50 || i32(at) !== signature)) at--;
    return at;
  };
  try {
    const end = lastIndexOf(END);
    if (end < 0) return undefined;
    let size = i32(end + 12);
    let offset = i32(end + 16);
    let expected = 0;
    const zip64 =
      [4, 6, 8, 10].some((at) => u16(end + at) === 0xffff) ||
      size === -1 ||
      offset === -1;
    if (zip64) {
      const locator = lastIndexOf(ZIP64_LOCATOR);
      if (locator < 0) return undefined;
      let record = i32(locator + 8);
      if (!is(record, ZIP64_END)) record = lastIndexOf(ZIP64_END);
      if (record < 0) return undefined;
      size = i32(record + 40);
      offset = i32(record + 48);
      expected = 20 + 12 + i32(record + 4);
    }
    // data before the zip shifts all offsets
    const zero = Math.max(end - (offset + size + expected), 0);

    const directory = { entries: 0, names: 0, shared: false };
    const headers = new Set<number>();
    for (let at = zero + offset; is(at, CENTRAL_HEADER);) {
      const extra = at + 46 + u16(at + 28);
      const comment = u16(at + 32);
      const next = extra + u16(at + 30);
      let header = i32(at + 42);
      if (header === -1) {
        // the sizes come first in the ZIP64 field, if they are there
        const before = [20, 24].filter((f) => i32(at + f) === -1).length;
        for (let field = extra; field + 4 < next;) {
          if (u16(field) === ZIP64_FIELD) header = i32(field + 4 + 8 * before);
          field += 4 + u16(field + 2);
        }
      }
      directory.entries++;
      directory.names += u16(at + 28) + u16(zero + header + 26) + comment;
      directory.shared ||= headers.has(header);
      headers.add(header);
      at = next + comment;
    }
    return directory;
  } catch (error) {
    // an offset outside the file: JSZip reports it
    if (error instanceof RangeError) return undefined;
    throw error;
  }
};

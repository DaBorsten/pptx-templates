import { Buffer } from 'buffer';
import JSZip from 'jszip';

/**
 * Browser build of ./jszip-fast-read.ts (chosen by the `browser` field of
 * package.json): same exports, without the fast path, which inflates with
 * Node's zlib. JSZip reads every part.
 *
 * One difference: JSZip refuses `'nodebuffer'` where there is no global
 * `Buffer` ("nodebuffer is not supported by this platform"), so
 * readFastAsync reads those parts as `'uint8array'` itself and returns a
 * Buffer of the `buffer` package. The callers' fallback to
 * `file.async(type)` is then only taken for strings.
 */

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

/** Nothing to remember: JSZip reads written parts as well. */
export const rememberWritten = (
  _file: JSZip.JSZipObject | undefined,
  _data: string | Buffer,
): void => {};

/** Always undefined: JSZip reads the part. */
export const readFast = (
  file: JSZip.JSZipObject,
  _type: 'string' | 'nodebuffer',
  _copy = true,
): string | Buffer | undefined => {
  checkSize(file);
  return undefined;
};

/** Undefined for a string (JSZip reads it); a Buffer read by JSZip. */
export const readFastAsync = async (
  file: JSZip.JSZipObject,
  type: 'string' | 'nodebuffer',
  _copy = true,
): Promise<string | Buffer | undefined> => {
  checkSize(file);
  if (type === 'string') return undefined;
  const bytes = await file.async('uint8array');
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
};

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
 * Buffer of the `buffer` package. Parts loaded from the file it reads in
 * any case, never past the size of their zip header; the callers'
 * fallback to `file.async(type)` is only taken for strings written since.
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

type Loaded = { uncompressedSize?: unknown; compressedContent?: unknown };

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
          reject(
            new Error(
              `${file.name}: inflates to more than the ${size} bytes the ` +
                'zip header gives (corrupt file or zip bomb)',
            ),
          );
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

// keeps a BOM, as Node's Buffer#toString does; the archive removes it
const utf8 = new TextDecoder('utf-8', { ignoreBOM: true });

/**
 * A loaded part read with readBounded; undefined for a string written by
 * this library (JSZip returns it); a Buffer read by JSZip otherwise.
 */
export const readFastAsync = async (
  file: JSZip.JSZipObject,
  type: 'string' | 'nodebuffer',
  _copy = true,
): Promise<string | Buffer | undefined> => {
  checkSize(file);
  const data = (file as unknown as { _data?: Loaded })._data;
  const size = data?.uncompressedSize;
  let bytes: Uint8Array;
  if (data?.compressedContent instanceof Uint8Array && Number.isInteger(size)) {
    bytes = await readBounded(file, size as number);
    if (type === 'string') return utf8.decode(bytes);
  } else {
    if (type === 'string') return undefined;
    bytes = await file.async('uint8array');
  }
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
};

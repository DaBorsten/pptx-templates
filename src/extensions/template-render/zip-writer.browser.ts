import { Buffer } from 'buffer';
import JSZip from 'jszip';
import { crc32Table, generateWithJszip, packPptx } from './zip-pack';

/**
 * Browser build of ./zip-writer.ts (chosen by the `browser` field of
 * package.json): the same packing, deflating with the browser's native
 * CompressionStream('deflate-raw') (Chrome 103, Firefox 113, Safari 16.4).
 * Where that is missing, JSZip packs the deck with pako, about four times
 * slower; the entries are the same either way.
 */
export const generatePptx = (zip: JSZip, template?: JSZip): Promise<Buffer> =>
  deflateRawSupported()
    ? packPptx(zip, deflateRaw, crc32Table, template)
    : generateWithJszip(zip);

export const crc32 = crc32Table;

export const deflateRawSupported = (): boolean => {
  if (typeof CompressionStream !== 'function') return false;
  try {
    new CompressionStream('deflate-raw');
    return true;
  } catch {
    return false;
  }
};

export const deflateRaw = async (content: Buffer): Promise<Buffer> => {
  const stream = new CompressionStream('deflate-raw');
  const writer = stream.writable.getWriter();
  // not awaited: the readable side must be drained at the same time
  const written = writer
    .write(content as Uint8Array<ArrayBuffer>)
    .then(() => writer.close());
  // an error also fails reader.read(), which throws it; no unhandled rejection
  written.catch((): void => undefined);
  const chunks: Uint8Array[] = [];
  const reader = stream.readable.getReader();
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
  }
  await written;
  return Buffer.concat(chunks);
};

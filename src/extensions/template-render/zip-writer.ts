import { Buffer } from 'buffer';
import zlib from 'zlib';
import JSZip from 'jszip';
import { crc32Table, packPptx } from './zip-pack';

/** Packs a JSZip into a .pptx with Node's zlib (see ./zip-pack.ts). */
export const generatePptx = (zip: JSZip, template?: JSZip): Promise<Buffer> =>
  packPptx(zip, deflateRaw, crc32, template);

export const deflateRawSupported = (): boolean => true;

// deflating runs on the thread pool, several parts at a time
export const deflateRaw = (content: Buffer): Promise<Buffer> =>
  new Promise((resolve, reject) =>
    zlib.deflateRaw(content, (error, result) =>
      error ? reject(error) : resolve(result),
    ),
  );

/** zlib.crc32 where Node has it (20.15, 22.2), else a table. */
export const crc32 = (data: Buffer): number => {
  const native = (zlib as { crc32?: (data: Buffer) => number }).crc32;
  return native ? native(data) : crc32Table(data);
};

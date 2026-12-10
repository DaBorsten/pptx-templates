import { Buffer } from 'buffer';
import JSZip from 'jszip';

/**
 * Browser build of ./zip-writer.ts (chosen by the `browser` field of
 * package.json): JSZip packs the deck, deflating with the pako it brings.
 * Slower than Node's zlib, same entries in the same order: no folder
 * entries, `[Content_Types].xml` first.
 */
export const generatePptx = async (zip: JSZip): Promise<Buffer> => {
  const names = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  const first = names.indexOf('[Content_Types].xml');
  if (first > 0) names.unshift(...names.splice(first, 1));
  // the same part objects: unchanged parts keep their compressed bytes
  const parts = new JSZip();
  names.forEach((name) => (parts.files[name] = zip.files[name]));
  const bytes = await parts.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
  });
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
};

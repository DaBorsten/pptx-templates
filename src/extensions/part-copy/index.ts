import type JSZip from 'jszip';
import type IArchive from '../../interfaces/iarchive';
import { knownBytes, shareReads } from '../../helper/archive/jszip-fast-read';
import { crc32Table } from '../template-render/zip-pack';

/**
 * Loaded parts whose bytes, as read, match the CRC of their zip header:
 * a copy takes that CRC over. JSZip checks it only with `checkCRC32`.
 */
const crcChecked = new WeakSet<object>();

/**
 * Copies a deflated part between two zip archives (renderDeck's template
 * and output) as JSZip's own compressed object, the way a part that never
 * changes is kept: nothing is read, copied or deflated again, and reading
 * the copy gives the text read of the original. Only for a part of a kept
 * template read before: reading it checked its size against a zip bomb.
 * False if it cannot: copy it by reading and writing it.
 */
export const copyLoadedPart = (
  source: IArchive,
  sourceFile: string,
  target: IArchive,
  targetFile: string,
): boolean => {
  const from = (source as unknown as { archive?: JSZip }).archive?.files?.[
    sourceFile
  ];
  const zip = (target as unknown as { archive?: JSZip }).archive;
  const data = (from as unknown as { _data?: unknown })?._data as
    | {
        compressedContent?: unknown;
        compressedSize?: number;
        crc32?: number;
        compression?: { magic?: string };
      }
    | undefined;
  if (
    !zip ||
    typeof zip.file !== 'function' ||
    !(data?.compressedContent instanceof Uint8Array) ||
    data.compressedContent.length !== data.compressedSize ||
    data.compression?.magic !== '\x08\x00' ||
    !shareReads(from)
  ) {
    return false;
  }
  if (!crcChecked.has(from)) {
    const bytes = knownBytes(from);
    if (!bytes || crc32Table(bytes) !== data.crc32 >>> 0) return false;
    crcChecked.add(from);
  }
  // what ArchiveJszip.write() does with bytes, with JSZip's compressed object
  zip.file(targetFile, data as unknown as Uint8Array);
  shareReads(from, zip.files[targetFile]);
  return true;
};

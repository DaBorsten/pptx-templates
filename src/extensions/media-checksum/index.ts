import { Buffer } from 'buffer';
import { sha1 } from '../../platform';

/**
 * SHA-1 of parts loaded from a file, by JSZip's object for the part. A
 * loaded part's bytes never change: writing a part makes a new object.
 * renderDeck keeps a template's zip between renders, and its root and
 * source archives share the objects, so each picture is hashed once
 * instead of twice per render (JavaScript SHA-1 in the browser).
 */
const checksums = new WeakMap<object, string>();

/** JSZip's object for `file`, if loaded from the zip and not written. */
const loadedPart = (archive: unknown, file: string): object | undefined => {
  const zip = (archive as { archive?: unknown })?.archive as
    { files?: Record<string, { _data?: unknown }> } | undefined;
  const part = zip?.files?.[file];
  const data = part?._data as { compressedContent?: unknown } | undefined;
  return data?.compressedContent instanceof Uint8Array ? part : undefined;
};

/**
 * SHA-1 (hex) of a part of `archive`, as MediaDeduplicator.checksum
 * computes it. `read` returns the part's bytes; it is only called when
 * the checksum is not known.
 */
export const partChecksum = async (
  archive: unknown,
  file: string,
  read: () => Buffer | Promise<Buffer>,
): Promise<string> => {
  const part = loadedPart(archive, file);
  const known = part && checksums.get(part);
  if (known) return known;
  const checksum = sha1(await read());
  if (part) checksums.set(part, checksum);
  return checksum;
};

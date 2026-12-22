import type IArchive from '../../interfaces/iarchive';
import type { XmlDocument } from '../../types/xml-types';
import { serializeXml } from '../../helper/xml-serializer';
import { isKept } from '../../helper/archive/jszip-fast-read';

/**
 * Masters whose layout IDs are in order already, by JSZip's object for the
 * part and the first ID: the number of layouts. normalizeSlideMasterIds
 * parsed every master and wrote it back unchanged on every run; a kept
 * template (renderDeck) would do so on every render. A loaded part's bytes
 * never change, writing it makes a new object.
 */
const inOrder = new WeakMap<object, Map<number, number>>();

/** The part as loaded, if `archive` holds it unchanged and unparsed. */
const loadedPart = (archive: IArchive, file: string): object | undefined => {
  const { archive: zip, fromBuffer } = archive as unknown as {
    archive?: { files?: Record<string, { _data?: unknown }> };
    fromBuffer?: (file: string) => unknown;
  };
  if (typeof fromBuffer !== 'function' || fromBuffer.call(archive, file)) {
    return undefined;
  }
  const part = zip?.files?.[file];
  const data = part?._data as { compressedContent?: unknown } | undefined;
  return data?.compressedContent instanceof Uint8Array ? part : undefined;
};

/**
 * How many layout IDs a master has that numbers them from `firstId` on
 * already, if known: the master can stay as it is.
 */
export const layoutsInOrder = (
  archive: IArchive,
  file: string,
  firstId: number,
): number | undefined => {
  const part = loadedPart(archive, file);
  return part && inOrder.get(part)?.get(firstId);
};

/**
 * Remembers a master that normalizing left as it was: no ID changed, and
 * it serializes to the text it was read from. Call before anything else
 * changes `xml`; `part` is the object read before parsing it.
 */
export const rememberInOrder = async (
  archive: IArchive,
  file: string,
  part: object | undefined,
  firstId: number,
  layouts: number,
  xml: XmlDocument,
): Promise<void> => {
  // only a template kept between renders reads its masters again
  if (!part || !isKept(part)) return;
  const text = (await archive.read(file, 'string')) as string;
  // read again: still the loaded part, not written in between
  if (
    (archive as unknown as { archive?: { files?: Record<string, object> } })
      .archive?.files?.[file] !== part
  ) {
    return;
  }
  // U+FFFD: bytes that were not UTF-8 (the part would be written fixed).
  // PowerPoint writes CRLF after the declaration, the parser makes it LF.
  if (
    text.includes('\uFFFD') ||
    serializeXml(xml) !== text.replace(/\r\n?/g, '\n')
  ) {
    return;
  }
  const known = inOrder.get(part) ?? new Map<number, number>();
  known.set(firstId, layouts);
  inOrder.set(part, known);
};

/** The loaded part before parsing (see rememberInOrder). */
export const masterPart = loadedPart;

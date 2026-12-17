import { DOMParser, ParseError } from '@xmldom/xmldom';
import { XmlDocument } from '../types/xml-types';
import { cloneDocument } from './xml-clone';
import { MAX_DEPTH, parseXmlFast } from './xml-fast-parse';

type Handler = new (...args: unknown[]) => {
  startElement(...args: unknown[]): void;
  endElement(...args: unknown[]): void;
};

// an option of DOMParser, its default missing from the types
const { domHandler: DefaultHandler } = new DOMParser() as unknown as {
  domHandler: Handler;
};

/** xmldom's handler of parser events, stopping at MAX_DEPTH. */
class BoundedHandler extends DefaultHandler {
  private depth = 0;

  startElement(...args: unknown[]): void {
    // only a ParseError ends the parsing, xmldom goes on after others
    if (++this.depth > MAX_DEPTH) {
      throw new ParseError(`XML nested more than ${MAX_DEPTH} levels deep`);
    }
    super.startElement(...args);
  }

  endElement(...args: unknown[]): void {
    this.depth--;
    super.endElement(...args);
  }
}

/**
 * An XML part parsed with xmldom, or by parseXmlFast with the same result.
 * Throws for more than MAX_DEPTH levels.
 */
export const parseXml = (xml: string): XmlDocument =>
  parseXmlFast(xml) ??
  (new DOMParser({ domHandler: BoundedHandler }).parseFromString(
    xml,
    'application/xml',
  ) as unknown as XmlDocument);

/**
 * Parses XML parts, and copies the result for a part it has parsed before
 * instead of parsing it again: copying (cloneDocument) takes about a
 * quarter of the time. A slide added several times, or the many identical
 * `.rels` parts of a deck, are read again and again.
 *
 * Memory: a text parsed for the first time leaves only its checksum (a
 * text seen once keeps nothing else). The second parse of the same text
 * keeps the text and an untouched copy of its document, which the third
 * and later ones copy. A parsed document takes about 25 bytes per
 * character of XML, up to 80 if it consists of tiny tags, so the copies kept
 * are limited to LIMIT characters of text (about 100 MB, 320 MB for tiny
 * tags, a few MB for usual templates), and texts
 * above MAX_TEXT are always parsed. A checksum that matches by chance only
 * keeps a copy that is never used: copies are looked up by the full text.
 */
export class XmlParseCache {
  /** Longer texts are always parsed. */
  static readonly MAX_TEXT = 1_000_000;
  /** Characters of the texts whose parsed copy is kept. */
  static readonly LIMIT = 4_000_000;
  /** Checksums of texts seen once (about 100 bytes each). */
  static readonly MAX_SEEN = 100_000;

  private readonly seenOnce = new Set<string>();
  private readonly copies = new Map<string, XmlDocument>();
  private chars = 0;

  /** Characters of text whose parsed copy is kept (for tests). */
  get keptChars(): number {
    return this.chars;
  }

  parse(xmlString: string): XmlDocument {
    const known = this.copies.get(xmlString);
    if (known) {
      const copy = cloneDocument(known);
      if (copy) return copy;
    }
    const parsed = parseXml(xmlString);
    // OOXML allows no DTD: PowerPoint refuses a part that keeps one
    const doc = parsed as unknown as {
      doctype?: unknown;
      removeChild(child: unknown): void;
    };
    if (doc.doctype) {
      doc.removeChild(doc.doctype);
      doc.doctype = null; // xmldom keeps the reference
    }
    if (!known && xmlString.length <= XmlParseCache.MAX_TEXT) {
      this.remember(xmlString, parsed);
    }
    return parsed;
  }

  private remember(xmlString: string, parsed: XmlDocument): void {
    const checksum = checksumOf(xmlString);
    if (!this.seenOnce.has(checksum)) {
      if (this.seenOnce.size < XmlParseCache.MAX_SEEN) {
        this.seenOnce.add(checksum);
      }
      return;
    }
    if (this.chars + xmlString.length > XmlParseCache.LIMIT) return;
    // copied before the caller changes `parsed`
    const pristine = cloneDocument(parsed);
    if (!pristine) return;
    this.seenOnce.delete(checksum);
    this.copies.set(xmlString, pristine);
    this.chars += xmlString.length;
  }
}

/**
 * A 64-bit hash of the text (cyrb53's mixing, two 32-bit halves) and its
 * length. Not SHA-1: a collision only means a text seen once counts as
 * seen twice, `copies` is keyed by the text itself. SHA-1 (JavaScript in
 * the browser, a crypto call per text in Node) took a tenth of a render.
 */
const checksumOf = (text: string): string => {
  let h1 = 0xdeadbeef;
  let h2 = 0x41c6ce57;
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507);
  h1 ^= Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507);
  h2 ^= Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return `${(h2 >>> 0).toString(36)}.${(h1 >>> 0).toString(36)}.${text.length}`;
};

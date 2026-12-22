import type { XmlDocument, XmlElement } from '../../types/xml-types';

/**
 * `getElementsByTagName(tag)` of a document as an array, kept until the
 * document changes: xmldom counts every change of its tree in `_inc`, as
 * its live lists do to know when to search again. Copying one slide looks
 * up the relationships of the same rels part a dozen times, and each
 * lookup walked the part and built a list.
 */
const lists = new WeakMap<
  object,
  Map<string, { inc: unknown; items: XmlElement[] }>
>();

export const elementsOf = (doc: XmlDocument, tag: string): XmlElement[] => {
  const node = doc as unknown as {
    _inc?: unknown;
    ownerDocument?: { _inc?: unknown };
  };
  const inc = node._inc || node.ownerDocument?._inc;
  const known = inc === undefined ? undefined : lists.get(doc)?.get(tag);
  if (known && known.inc === inc) return known.items;
  const items = Array.from(doc.getElementsByTagName(tag));
  if (inc !== undefined) {
    const byTag = lists.get(doc) ?? new Map();
    byTag.set(tag, { inc, items });
    lists.set(doc, byTag);
  }
  return items;
};

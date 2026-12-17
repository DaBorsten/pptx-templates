/**
 * A faster `node.cloneNode(deep)` for xmldom nodes, with the same result.
 *
 * xmldom 0.9 copies the scalar properties of each node with a `for … in`
 * loop over the whole prototype chain (about 80 keys per element), which
 * made cloning most of the time `flow()` takes; it also validates every
 * insertion, though a copy of a valid tree is valid. This builds the copies
 * with constructors that set the same own properties (copiesByName checks
 * that they are the ones xmldom sets) and links them directly. With an
 * xmldom whose nodes have other properties, it copies the scalar ones onto
 * a node made by the document's own factory and attaches attributes and
 * children with `setAttributeNode` and `appendChild`, as xmldom does.
 *
 * Elements, attributes and text nodes of XML documents take the fast path.
 * Anything else (comments, CDATA, processing instructions, HTML documents)
 * and any error on the way fall back to xmldom's own `cloneNode`.
 */

import {
  type Attrs,
  AttributeNode,
  attach,
  copiesByName,
  type DomDocument,
  type DomNode,
  ELEMENT_NODE,
  ElementNode,
  link,
  type LinkedNode,
  type Source,
  TEXT_NODE,
  TextNode,
  XmlDocumentNode,
} from './xml-nodes';

export { copiesByName };

/** Documents whose factories behave as xmldom's cloneNode (no HTML rules). */
const isPlainXml = (doc: DomDocument | null): doc is DomDocument =>
  !!doc &&
  doc.type !== 'html' &&
  doc.contentType !== 'text/html' &&
  doc.contentType !== 'application/xhtml+xml';

/** What xmldom's cloneNode copies: own properties that are not objects. */
const copyScalars = (source: DomNode, target: DomNode): void => {
  const from = source as unknown as Record<string, unknown>;
  const to = target as unknown as Record<string, unknown>;
  for (const key of Object.keys(from)) {
    const value = from[key];
    if (typeof value !== 'object' && value != to[key]) to[key] = value;
  }
};

/** One element or text node, its attributes, not its children. */
const copyNode = (doc: DomDocument, node: DomNode): LinkedNode | undefined => {
  if (node.nodeType === TEXT_NODE) return new TextNode(doc, node);
  if (node.nodeType !== ELEMENT_NODE) return undefined;
  const copy = new ElementNode(doc, node);
  const from = node.attributes as unknown as Attrs;
  for (let i = 0; i < from.length; i++) {
    attach(copy, new AttributeNode(doc, from[i], copy));
  }
  return copy;
};

const linkedClone = (doc: DomDocument, root: DomNode): DomNode | undefined => {
  const top = copyNode(doc, root);
  if (!top) return undefined;
  // depth-first without recursion: [source parent, its copy]
  const stack: [DomNode, LinkedNode][] = [[root, top]];
  while (stack.length) {
    const [source, target] = stack.pop();
    for (let child = source.firstChild; child; child = child.nextSibling) {
      let copy = copyNode(doc, child);
      if (!copy) {
        // comments, CDATA, processing instructions: no children
        copy = child.cloneNode(true) as unknown as LinkedNode;
        copy.ownerDocument = doc;
      }
      link(target, copy);
      if (child.firstChild) stack.push([child, copy]);
    }
  }
  return top as unknown as DomNode;
};

/** One node without its children, or undefined: use xmldom's cloneNode. */
const cloneShallow = (doc: DomDocument, node: DomNode): DomNode | undefined => {
  if (node.nodeType === TEXT_NODE) {
    const copy = doc.createTextNode(node.data);
    copyScalars(node, copy);
    return copy;
  }
  if (node.nodeType !== ELEMENT_NODE) return undefined;
  const copy = doc.createElement(node.tagName);
  copyScalars(node, copy);
  const attrs = node.attributes;
  for (let i = 0; i < attrs.length; i++) {
    const attr = attrs.item(i);
    const attrCopy = doc.createAttribute(attr.name);
    copyScalars(attr, attrCopy);
    copy.setAttributeNode(attrCopy);
  }
  return copy;
};

const fastClone = (
  doc: DomDocument,
  root: DomNode,
  deep: boolean,
  fast: boolean,
): DomNode => {
  if (fast) {
    const copy = deep
      ? linkedClone(doc, root)
      : (copyNode(doc, root) as unknown as DomNode | undefined);
    return copy ?? root.cloneNode(deep);
  }
  const top = cloneShallow(doc, root) ?? root.cloneNode(deep);
  if (!deep || root.nodeType !== ELEMENT_NODE) return top;
  const stack: [DomNode, DomNode][] = [[root, top]];
  while (stack.length) {
    const [source, target] = stack.pop();
    for (let child = source.firstChild; child; child = child.nextSibling) {
      const shallow = cloneShallow(doc, child);
      if (shallow) {
        target.appendChild(shallow);
        if (child.firstChild) stack.push([child, shallow]);
      } else {
        target.appendChild(child.cloneNode(true));
      }
    }
  }
  return top;
};

/** `node.cloneNode(deep)`, faster for elements and text of XML documents. */
export const cloneXml = <T>(node: T, deep = false): T => {
  const dom = node as unknown as DomNode;
  const doc = dom.ownerDocument;
  if (!isPlainXml(doc)) return dom.cloneNode(deep) as unknown as T;
  try {
    return fastClone(doc, dom, deep, copiesByName()) as unknown as T;
  } catch {
    return dom.cloneNode(deep) as unknown as T;
  }
};

/**
 * A copy of a parsed XML document, as parsing its source again would give
 * (same nodes, attributes, namespaces and serialization), or undefined:
 * parse it. Only for `application/xml` documents whose children are the
 * XML declaration, whitespace and the root element, as in OOXML parts.
 */
export const cloneDocument = <T>(source: T): T | undefined => {
  const doc = source as unknown as DomDocument & {
    nodeType: number;
    firstChild: DomNode | null;
    doctype?: unknown;
  };
  if (
    doc?.nodeType !== 9 ||
    doc.contentType !== 'application/xml' ||
    doc.type !== 'xml' ||
    doc.doctype ||
    !copiesByName()
  ) {
    return undefined;
  }
  try {
    const copy = new XmlDocumentNode();
    for (let child = doc.firstChild; child; child = child.nextSibling) {
      if (child.nodeType === ELEMENT_NODE || child.nodeType === TEXT_NODE) {
        const node = linkedClone(copy, child) as unknown as LinkedNode;
        link(copy, node);
        if (child.nodeType === ELEMENT_NODE) copy.documentElement = node;
      } else if (child.nodeType === 7) {
        const pi = child as unknown as Source;
        const node = copy.createProcessingInstruction(
          pi.target as string,
          pi.data as string,
        );
        const own = node as unknown as Source;
        // a declaration without data has null, the factory makes ''
        if (pi._data !== own._data) own._data = pi._data;
        if (pi.length !== own.length) own.length = pi.length;
        own.lineNumber = pi.lineNumber;
        own.columnNumber = pi.columnNumber;
        link(copy, node);
      } else {
        return undefined;
      }
    }
    return copy as unknown as T;
  } catch {
    return undefined;
  }
};

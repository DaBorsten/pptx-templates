import { XMLSerializer } from '@xmldom/xmldom';

/**
 * `new XMLSerializer().serializeToString(node)` of @xmldom/xmldom 0.9, with
 * the same output, about a third faster.
 *
 * xmldom walks the tree with closures and copies the list of visible
 * namespaces for every element (`namespaces.slice()`), which made
 * serializing a large share of writing a slide. This is the same algorithm
 * (default options: no node filter, not `requireWellFormed`) on one
 * namespace stack that each element pushes to and truncates again, looked
 * up by name if it is long: with thousands of declarations on one element, walking the
 * list for each child took quadratic time (279 KB of template: 46 s).
 *
 * Elements, text, documents and fragments are written here; comments,
 * CDATA sections, processing instructions, doctypes and entity references
 * are handed to xmldom one by one (they do not depend on namespaces).
 * HTML documents, and an attribute as the node to serialize, go to xmldom
 * as a whole.
 */

const ELEMENT_NODE = 1;
const ATTRIBUTE_NODE = 2;
const TEXT_NODE = 3;
const DOCUMENT_NODE = 9;
const DOCUMENT_FRAGMENT_NODE = 11;

const NS_XML = 'http://www.w3.org/XML/1998/namespace';
const NS_XMLNS = 'http://www.w3.org/2000/xmlns/';
const NS_HTML = 'http://www.w3.org/1999/xhtml';

/** The parts of an xmldom node this file reads. */
type SNode = {
  nodeType: number;
  nodeName: string;
  tagName?: string;
  prefix?: string | null;
  localName?: string | null;
  namespaceURI?: string | null;
  name?: string;
  value?: string;
  data?: string;
  firstChild: SNode | null;
  nextSibling: SNode | null;
  ownerDocument?: { type?: string } | null;
  documentElement?: SNode | null;
  type?: string;
  attributes?: { length: number; item(i: number): SNode };
  lookupPrefix?(uri: string): string | null;
};

type Namespace = { prefix: string | null; namespace: string };

const pushTo = <K, V>(map: Map<K, V[]>, key: K, value: V): void => {
  const values = map.get(key);
  if (values) values.push(value);
  else map.set(key, [value]);
};

/** Up to so many declarations, walking the list beats maps. */
const MAX_WALKED = 16;

/** Namespaces by name, for a part with many declarations. */
class NamespaceIndex {
  readonly byPrefix = new Map<string | null, string[]>();
  readonly byUri = new Map<string, (string | null)[]>();
  /** How many default declarations of a URI are visible, also shadowed. */
  readonly defaults = new Map<string, number>();

  push({ prefix, namespace }: Namespace): void {
    pushTo(this.byPrefix, prefix, namespace);
    pushTo(this.byUri, namespace, prefix);
    if (prefix === '') {
      this.defaults.set(namespace, (this.defaults.get(namespace) ?? 0) + 1);
    }
  }

  pop({ prefix, namespace }: Namespace): void {
    this.byPrefix.get(prefix).pop();
    this.byUri.get(namespace).pop();
    if (prefix === '') {
      this.defaults.set(namespace, this.defaults.get(namespace) - 1);
    }
  }
}

/** The visible namespaces, innermost last. */
class Namespaces {
  readonly list: Namespace[] = [];
  private index?: NamespaceIndex;

  push(prefix: string | null, namespace: string): void {
    const declared = { prefix, namespace };
    this.list.push(declared);
    if (this.index) this.index.push(declared);
    else if (this.list.length > MAX_WALKED) {
      this.index = new NamespaceIndex();
      this.list.forEach((ns) => this.index.push(ns));
    }
  }

  truncate(length: number): void {
    while (this.list.length > length) {
      const declared = this.list.pop();
      this.index?.pop(declared);
    }
  }

  uriOf(prefix: string): string | undefined {
    if (this.index) return this.index.byPrefix.get(prefix)?.at(-1);
    const { list } = this;
    for (let i = list.length - 1; i >= 0; i--) {
      if (list[i].prefix === prefix) return list[i].namespace;
    }
    return undefined;
  }

  prefixOf(uri: string): string | null | undefined {
    if (this.index) return this.index.byUri.get(uri)?.at(-1);
    const { list } = this;
    for (let i = list.length - 1; i >= 0; i--) {
      if (list[i].namespace === uri) return list[i].prefix;
    }
    return undefined;
  }

  hasDefault(uri: string): boolean {
    if (this.index) return this.index.defaults.get(uri) > 0;
    return this.list.some((ns) => ns.prefix === '' && ns.namespace === uri);
  }
}

// elements in the HTML namespace that may be closed right away (xmldom)
const HTML_VOID =
  /^(area|base|br|col|embed|hr|img|input|link|meta|param|source|track|wbr)$/i;

const encode = (c: string): string =>
  (c == '<' && '&lt;') ||
  (c == '>' && '&gt;') ||
  (c == '&' && '&amp;') ||
  (c == '"' && '&quot;') ||
  '&#' + c.charCodeAt(0) + ';';

// replace() only where needed: most values have nothing to escape
const ATTRIBUTE_SPECIAL = /[<>&"\t\n\r]/;
const TEXT_SPECIAL = /[<&>]/;

const attribute = (name: string, value: string): string =>
  ' ' +
  name +
  '="' +
  (ATTRIBUTE_SPECIAL.test(value)
    ? value.replace(/[<>&"\t\n\r]/g, encode)
    : value) +
  '"';

/** xmldom's needNamespaceDefine, for XML documents. */
const needsDefine = (node: SNode, namespaces: Namespaces): boolean => {
  const prefix = node.prefix || '';
  const uri = node.namespaceURI;
  if (!uri) return false;
  if ((prefix === 'xml' && uri === NS_XML) || uri === NS_XMLNS) return false;
  return namespaces.uriOf(prefix) !== uri;
};

let fallbackSerializer: XMLSerializer | undefined;
const xmldom = (node: SNode): string => {
  fallbackSerializer ??= new XMLSerializer();
  return fallbackSerializer.serializeToString(node as never);
};

// Built with +=: measured faster than pushing to an array and joining,
// also counting the copy V8 makes when the result is first read flat
const write = (node: SNode, namespaces: Namespaces): string => {
  switch (node.nodeType) {
    case ELEMENT_NODE:
      return element(node, namespaces);
    case TEXT_NODE:
      return TEXT_SPECIAL.test(node.data)
        ? node.data.replace(/[<&>]/g, encode)
        : node.data;
    case DOCUMENT_NODE:
    case DOCUMENT_FRAGMENT_NODE: {
      let out = '';
      for (let c = node.firstChild; c; c = c.nextSibling) {
        out += write(c, namespaces);
      }
      return out;
    }
    case ATTRIBUTE_NODE:
      return attribute(node.name, node.value);
    default:
      // comment, CDATA, processing instruction, doctype, entity reference
      return xmldom(node);
  }
};

const element = (n: SNode, namespaces: Namespaces): string => {
  const attrs = n.attributes;
  const len = attrs.length;
  const nodeName = n.tagName;

  let prefixedNodeName = nodeName;
  if (!n.prefix && n.namespaceURI) {
    let defaultNS: string | undefined;
    for (let ai = 0; ai < len; ai++) {
      if (attrs.item(ai).name === 'xmlns') {
        defaultNS = attrs.item(ai).value;
        break;
      }
    }
    if (!defaultNS && namespaces.hasDefault(n.namespaceURI)) {
      defaultNS = n.namespaceURI;
    }
    if (defaultNS !== n.namespaceURI) {
      const visible = namespaces.prefixOf(n.namespaceURI);
      if (visible) prefixedNodeName = visible + ':' + nodeName;
    }
  }

  let out = '<' + prefixedNodeName;
  // xmldom copies the list per element; pushing onto the same list and
  // truncating it afterwards gives every lookup the same entries
  const base = namespaces.list.length;
  for (let i = 0; i < len; i++) {
    const attr = attrs.item(i);
    if (attr.prefix == 'xmlns') {
      namespaces.push(attr.localName, attr.value);
    } else if (attr.nodeName == 'xmlns') {
      namespaces.push('', attr.value);
    }
  }
  for (let i = 0; i < len; i++) {
    const attr = attrs.item(i);
    if (needsDefine(attr, namespaces)) {
      const attrPrefix = attr.prefix || '';
      const uri = attr.namespaceURI;
      out += attribute(attrPrefix ? 'xmlns:' + attrPrefix : 'xmlns', uri);
      namespaces.push(attrPrefix, uri);
    }
    out += attribute(attr.name, attr.value);
  }
  if (nodeName === prefixedNodeName && needsDefine(n, namespaces)) {
    const nodePrefix = n.prefix || '';
    const uri = n.namespaceURI;
    out += attribute(nodePrefix ? 'xmlns:' + nodePrefix : 'xmlns', uri);
    namespaces.push(nodePrefix, uri);
  }

  if (
    !n.firstChild &&
    (n.namespaceURI !== NS_HTML || HTML_VOID.test(nodeName))
  ) {
    if (namespaces.list.length > base) namespaces.truncate(base);
    return out + '/>';
  }
  out += '>';
  for (let c = n.firstChild; c; c = c.nextSibling) {
    out += write(c, namespaces);
  }
  if (namespaces.list.length > base) namespaces.truncate(base);
  return out + '</' + prefixedNodeName + '>';
};

/** `new XMLSerializer().serializeToString(node)`, faster. */
export const serializeXml = (node: unknown): string => {
  const n = node as SNode;
  const doc = n.nodeType === DOCUMENT_NODE ? n : n.ownerDocument;
  if (!doc || doc.type === 'html' || n.nodeType === ATTRIBUTE_NODE) {
    return xmldom(n);
  }
  // nodeSerializeToString: the namespace of the root element without a
  // prefix of its own counts as declared
  const refNode = (n.nodeType === DOCUMENT_NODE && n.documentElement) || n;
  const namespaces = new Namespaces();
  const uri = refNode.namespaceURI;
  if (uri && refNode.prefix == null && refNode.lookupPrefix(uri) == null) {
    namespaces.push(null, uri);
  }
  try {
    return write(n, namespaces);
  } catch (error) {
    // a tree deeper than the call stack
    if (error instanceof RangeError) return xmldom(n);
    throw error;
  }
};

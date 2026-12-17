import { DOMImplementation, DOMParser } from '@xmldom/xmldom';

export const ELEMENT_NODE = 1;
export const TEXT_NODE = 3;

/** The parts of an xmldom node used to copy and build trees. */
export type DomNode = {
  nodeType: number;
  ownerDocument: DomDocument | null;
  firstChild: DomNode | null;
  nextSibling: DomNode | null;
  tagName?: string;
  data?: string;
  name?: string;
  value?: string;
  localName?: string;
  prefix?: string | null;
  namespaceURI?: string | null;
  attributes?: { length: number; item(i: number): DomNode | null };
  cloneNode(deep?: boolean): DomNode;
  appendChild(child: DomNode): DomNode;
  setAttributeNode?(attr: DomNode): DomNode | null;
};

export type DomDocument = {
  type?: string;
  contentType?: string;
  createElement(tagName: string): DomNode;
  createAttribute(name: string): DomNode;
  createTextNode(data: string): DomNode;
};

/*
 * Constructors of xmldom nodes, for xml-clone.ts and xml-fast-parse.ts.
 * Each sets every own property xmldom gives that kind of node, in one go:
 * the nodes of a kind share one shape, which V8 creates and reads fast.
 * Their prototypes are xmldom's own, set by copiesByName, so methods and
 * `instanceof` work as on parsed nodes. Call copiesByName first.
 */
export type Source = Record<string, unknown>;

/*
 * `Object.create(null)`, which xmldom uses for its maps, makes a hash table
 * at once: three per element. Instances of this have nothing to inherit
 * either, and V8 keeps them as small plain objects.
 */
function Dictionary() {}
Dictionary.prototype = Object.create(null);
const EmptyMap = Dictionary as unknown as new <T>() => Record<string, T>;

function NodeListCopy(this: { length: number }) {
  this.length = 0;
}

function AttributesCopy(this: Source, owner: object) {
  this._nsIndex = new EmptyMap();
  this._noNsIndex = new EmptyMap();
  this._ownerElement = owner;
  this.length = 0;
}

function ElementCopy(this: Source, doc: DomDocument, from: Source) {
  this._nsMap = new EmptyMap();
  this.attributes = new Attributes(this);
  this.childNodes = new NodeList();
  this.ownerDocument = doc;
  this.nodeName = from.nodeName;
  this.tagName = from.tagName;
  this.namespaceURI = from.namespaceURI;
  this.prefix = from.prefix;
  this.localName = from.localName;
  this.previousSibling = null;
  this.nextSibling = null;
  this.parentNode = null;
  this.lineNumber = from.lineNumber;
  this.columnNumber = from.columnNumber;
  this.firstChild = null;
  this.lastChild = null;
}

function AttributeCopy(
  this: Source,
  doc: DomDocument,
  from: Source,
  owner: object,
) {
  this.namespaceURI = from.namespaceURI;
  this.prefix = from.prefix;
  this.ownerElement = owner;
  this.ownerDocument = doc;
  this.childNodes = noChildren;
  this.nodeName = from.nodeName;
  this.name = from.name;
  this.specified = from.specified;
  this.localName = from.localName;
  this.lineNumber = from.lineNumber;
  this.columnNumber = from.columnNumber;
  this.nodeValue = from.nodeValue;
  this.value = from.value;
}

function TextCopy(this: Source, doc: DomDocument, from: Source) {
  this.ownerDocument = doc;
  this.childNodes = noChildren;
  this._data = from._data;
  this.length = from.length;
  this.previousSibling = null;
  this.nextSibling = null;
  this.parentNode = null;
  this.lineNumber = from.lineNumber;
  this.columnNumber = from.columnNumber;
}

function DocumentCopy(this: Source) {
  this.ownerDocument = this;
  this.contentType = 'application/xml';
  this.type = 'xml';
  this.implementation = new DOMImplementation();
  this.childNodes = new NodeList();
  this.doctype = null;
  this.firstChild = null;
  this.lastChild = null;
  this._inc = 1;
  this.documentElement = null;
}

const NodeList = NodeListCopy as unknown as new () => Children;
const Attributes = AttributesCopy as unknown as new (owner: object) => Attrs;
/** An empty `application/xml` document. */
export const XmlDocumentNode =
  DocumentCopy as unknown as new () => LinkedDocument;
export const ElementNode = ElementCopy as unknown as new (
  doc: DomDocument,
  from: NodeFields,
) => LinkedNode;
export const AttributeNode = AttributeCopy as unknown as new (
  doc: DomDocument,
  from: NodeFields,
  owner: object,
) => DomNode;
export const TextNode = TextCopy as unknown as new (
  doc: DomDocument,
  from: NodeFields,
) => LinkedNode;

/** The children of every attribute and text: they never have any. */
let noChildren: Children;

type Children = { length: number; [index: number]: DomNode };
export type Attrs = Children & {
  _nsIndex: Record<string, Record<string, DomNode>>;
  _noNsIndex: Record<string, DomNode>;
};
export type LinkedNode = Omit<DomNode, 'attributes'> & {
  childNodes: Children;
  attributes: Attrs;
  _nsMap: Record<string, string>;
  lastChild: LinkedNode | null;
  previousSibling: LinkedNode | null;
  parentNode: LinkedNode | null;
};

export type LinkedDocument = LinkedNode &
  DomDocument & {
    documentElement: LinkedNode | null;
    createProcessingInstruction(target: string, data: string): LinkedNode;
  };

/** What the constructors read of a node to copy. */
export type NodeFields = {
  [
    K in
      | 'nodeName'
      | 'tagName'
      | 'namespaceURI'
      | 'prefix'
      | 'localName'
      | 'name'
      | 'specified'
      | 'nodeValue'
      | 'value'
      | '_data'
      | 'length'
      | 'lineNumber'
      | 'columnNumber'
  ]?: unknown;
};

export const NS_XMLNS = 'http://www.w3.org/2000/xmlns/';

/**
 * Whether the constructors above set exactly the own properties xmldom
 * gives its nodes: checked once per process on a parsed sample
 * (namespaces, prefixed attributes, text) and nodes made by the factories.
 * If not (another xmldom version), xmldom's own methods have to be used.
 * A process-wide fact about the installed xmldom, not per-render state.
 */
let byName: boolean | undefined;

export const copiesByName = (): boolean => {
  if (byName !== undefined) return byName;
  byName = false;
  try {
    const sample = new DOMParser().parseFromString(
      '<a:r xmlns:a="urn:a" xmlns:r="urn:r" r:id="1" b="x"><a:t>t</a:t></a:r>',
      'application/xml',
    ) as unknown as { documentElement: LinkedNode } & DomDocument;
    const root = sample.documentElement;
    const child = root.firstChild as unknown as LinkedNode;
    const text = child.firstChild as unknown as LinkedNode;
    const attr = root.attributes[2];
    const samples: [unknown, object[]][] = [
      [NodeListCopy, [root.childNodes]],
      [AttributesCopy, [root.attributes]],
      [ElementCopy, [root, child, sample.createElement('a:p')]],
      [AttributeCopy, [attr, sample.createAttribute('x')]],
      [TextCopy, [text, sample.createTextNode('t')]],
      [DocumentCopy, [sample]],
    ];
    for (const [copy, [node]] of samples) {
      (copy as { prototype: object }).prototype = Object.getPrototypeOf(node);
    }
    noChildren = Object.freeze(new NodeList());
    const copies: object[] = [
      new NodeList(),
      new Attributes(root),
      new ElementNode(sample, root as unknown as DomNode),
      new AttributeNode(sample, attr, root),
      new TextNode(sample, text as unknown as DomNode),
      new XmlDocumentNode(),
    ];
    byName = samples.every(([, nodes], i) => {
      const known = new Set(Object.keys(copies[i]));
      return nodes.every((node) =>
        Object.keys(node).every((key) => known.has(key) || /^\d+$/.test(key)),
      );
    });
  } catch {
    byName = false;
  }
  return byName;
};

/** Adds an attribute the element lacks: setAttributeNode without checks. */
export const attach = (element: LinkedNode, attr: DomNode): void => {
  const map = element.attributes;
  const { namespaceURI: ns, localName } = attr;
  map[map.length++] = attr;
  if (ns) (map._nsIndex[ns] ??= new EmptyMap<DomNode>())[localName] = attr;
  else map._noNsIndex[localName] = attr;
  if (ns === NS_XMLNS) {
    element._nsMap[attr.prefix ? localName : ''] = attr.value;
  }
};

/** appendChild without its checks, for a tree nobody else has seen yet. */
export const link = (parent: LinkedNode, child: LinkedNode): void => {
  const last = parent.lastChild;
  child.parentNode = parent;
  if (last) {
    child.previousSibling = last;
    last.nextSibling = child as unknown as DomNode;
  } else {
    parent.firstChild = child as unknown as DomNode;
  }
  parent.lastChild = child;
  const { childNodes } = parent;
  childNodes[childNodes.length++] = child as unknown as DomNode;
};

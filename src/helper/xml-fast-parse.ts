import { XmlDocument } from '../types/xml-types';
import {
  attach,
  AttributeNode,
  copiesByName,
  type DomNode,
  ElementNode,
  link,
  type LinkedNode,
  NS_XMLNS,
  TextNode,
  XmlDocumentNode,
} from './xml-nodes';

/**
 * `new DOMParser().parseFromString(xml, 'application/xml')` of
 * @xmldom/xmldom 0.9 for the XML that OOXML parts consist of, with the same
 * nodes, about four times faster: an XML declaration, elements, attributes,
 * text, and the predefined and numeric character references.
 *
 * Undefined for everything else, so that xmldom decides: comments, CDATA,
 * DTDs, processing instructions, more than MAX_DEPTH levels, names with characters outside ASCII, and
 * all XML that is not well-formed (xmldom repairs, warns or throws).
 */
export const parseXmlFast = (xml: string): XmlDocument | undefined => {
  // comments, CDATA, DTDs: found at once, not after most of the work
  if (xml.includes('<!') || !copiesByName()) return undefined;
  return parse(normalizeLineEndings(xml)) as unknown as XmlDocument | undefined;
};

/**
 * Elements a part may nest, as in libxml2; real decks stay far below. With a
 * namespace declared on every level, the time grows with the square of the
 * depth in both parsers: 1.4 MB took 15 seconds. parseXml rejects more.
 * shortcut: fixed, not an option; make it one when a real deck needs more.
 */
export const MAX_DEPTH = 256;

/**
 * Line ends of XML 1.0, which OOXML is. xmldom's own function follows XML
 * 1.1, where U+0085, U+2028 and U+2029 in a text are line ends too.
 */
export const normalizeLineEndings = (xml: string): string =>
  xml.includes('\r') ? xml.replace(/\r\n?/g, '\n') : xml;

const NS_XML = 'http://www.w3.org/XML/1998/namespace';

const DECLARATION =
  /^<\?xml[ \t\n]+(version=(["'])1\.\d+\2(?:[ \t\n]+encoding=(["'])[A-Za-z][\w.-]*\3)?(?:[ \t\n]+standalone=(["'])(?:yes|no)\4)?)\?>/;
const QNAME = /^(?:([A-Za-z_][\w.-]*):)?([A-Za-z_][\w.-]*)$/;

type Name = { prefix: string | null; local: string };
type Namespaces = Record<string, string>;

const REFERENCE = /&(?:(amp|lt|gt|quot|apos)|#(\d{1,7})|#x([\da-fA-F]{1,6}));/g;
const PREDEFINED: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
};

/** `text` with its references resolved; undefined: one xmldom must judge. */
const decode = (text: string): string | undefined => {
  if (!text.includes('&')) return text;
  if (text.replace(REFERENCE, '').includes('&')) return undefined;
  let valid = true;
  const result = text.replace(REFERENCE, (_, name, decimal, hex) => {
    if (name) return PREDEFINED[name];
    const code = decimal ? parseInt(decimal, 10) : parseInt(hex, 16);
    if (!code || code > 0x10ffff || (code >= 0xd800 && code < 0xe000)) {
      valid = false;
      return '';
    }
    return String.fromCodePoint(code);
  });
  return valid ? result : undefined;
};

const isSpace = (code: number): boolean =>
  code === 32 || code === 10 || code === 9;

const parse = (source: string): LinkedNode | undefined => {
  // xmldom warns about a replacement character
  if (source.includes('\ufffd')) return undefined;
  const doc = new XmlDocumentNode();

  const names = new Map<string, Name>();
  const nameOf = (qName: string): Name | undefined => {
    let name = names.get(qName);
    if (!name) {
      const match = QNAME.exec(qName);
      if (!match) return undefined;
      name = { prefix: match[1] ?? null, local: match[2] };
      names.set(qName, name);
    }
    return name;
  };

  // line and column of a position; positions are asked for in order
  let line = 0;
  let lineStart = 0;
  let lineEnd = 0;
  const columnOf = (at: number): number => {
    while (at >= lineEnd) {
      lineStart = lineEnd;
      const next = source.indexOf('\n', lineEnd);
      lineEnd = next < 0 ? Infinity : next + 1;
      line++;
    }
    return at - lineStart + 1;
  };

  const addText = (parent: LinkedNode, from: number, to: number): boolean => {
    const text = decode(source.slice(from, to));
    if (text === undefined) return false;
    const columnNumber = columnOf(from);
    link(
      parent,
      new TextNode(doc, {
        _data: text,
        length: text.length,
        lineNumber: line,
        columnNumber,
      }),
    );
    return true;
  };

  let at = 0;
  const declaration = DECLARATION.exec(source);
  if (declaration) {
    const node = doc.createProcessingInstruction('xml', declaration[1]);
    const columnNumber = columnOf(0);
    link(doc, Object.assign(node, { lineNumber: line, columnNumber }));
    at = declaration[0].length;
  }
  const root = source.indexOf('<', at);
  if (root < 0) return undefined;
  if (root > at) {
    for (let i = at; i < root; i++) {
      if (!isSpace(source.charCodeAt(i))) return undefined;
    }
    addText(doc, at, root);
    at = root;
  }

  // the open elements, and the namespaces each of them declares or inherits
  let parent: LinkedNode = doc;
  let namespaces: Namespaces = Object.assign(Object.create(null), {
    xml: NS_XML,
  });
  const outer: Namespaces[] = [];

  for (;;) {
    // at a '<'
    if (source.charCodeAt(at + 1) === 47) {
      if (parent === doc) return undefined;
      const end = source.indexOf('>', at);
      const name = parent.tagName;
      // anything but `</name>` is an error, or has a space xmldom can judge
      if (end - at - 2 !== name.length || !source.startsWith(name, at + 2)) {
        return undefined;
      }
      at = end + 1;
      parent = parent.parentNode;
      namespaces = outer.pop();
    } else {
      const columnNumber = columnOf(at);
      const lineNumber = line;
      let p = at + 1;
      let code = source.charCodeAt(p);
      // up to a space, '/' or '>'; NaN at the end of the text
      while (code > 32 && code !== 47 && code !== 62) {
        code = source.charCodeAt(++p);
      }
      const tagName = source.slice(at + 1, p);
      const tag = nameOf(tagName);
      if (!tag || tag.prefix === 'xmlns' || tagName === 'xmlns') {
        return undefined;
      }
      const element = new ElementNode(doc, {
        nodeName: tagName,
        tagName,
        namespaceURI: null,
        prefix: tag.prefix,
        localName: tag.local,
        lineNumber,
        columnNumber,
      });

      let own: Namespaces | undefined;
      const attributes: DomNode[] = [];
      for (;;) {
        const before = p;
        while (isSpace(code)) code = source.charCodeAt(++p);
        if (code === 62 || code === 47) break;
        if (p === before) return undefined;
        const equals = source.indexOf('=', p);
        if (equals < 0) return undefined;
        const name = source.slice(p, equals);
        const parts = nameOf(name);
        const quote = source[equals + 1];
        if (!parts || (quote !== '"' && quote !== "'")) return undefined;
        const end = source.indexOf(quote, equals + 2);
        if (end < 0) return undefined;
        const raw = source.slice(equals + 2, end);
        if (raw.includes('<')) return undefined;
        const value = decode(
          /[\t\n]/.test(raw) ? raw.replace(/[\t\n]/g, ' ') : raw,
        );
        if (value === undefined) return undefined;

        const declares =
          parts.prefix === 'xmlns'
            ? parts.local
            : name === 'xmlns'
              ? ''
              : undefined;
        if (declares !== undefined) {
          // rebinding xml or xmlns, undeclaring a prefix: errors
          if (
            /^xml/i.test(declares) ||
            value === NS_XML ||
            value === NS_XMLNS ||
            (declares && !value)
          ) {
            return undefined;
          }
          // inherits, not copied; a lookup walks at most MAX_DEPTH levels
          own ??= Object.create(namespaces) as Namespaces;
          own[declares] = value;
        }
        const column = columnOf(equals + 1);
        attributes.push(
          new AttributeNode(
            doc,
            {
              namespaceURI: declares === undefined ? null : NS_XMLNS,
              prefix: parts.prefix,
              nodeName: name,
              name,
              specified: true,
              localName: parts.local,
              lineNumber: line,
              columnNumber: column,
              nodeValue: value,
              value,
            },
            element,
          ),
        );
        p = end + 1;
        code = source.charCodeAt(p);
      }
      const closed = code === 47;
      if (closed && source.charCodeAt(++p) !== 62) return undefined;

      const visible = own ?? namespaces;
      if (tag.prefix !== null && !visible[tag.prefix]) return undefined;
      element.namespaceURI = visible[tag.prefix ?? ''] || null;
      for (const attr of attributes) {
        if (attr.prefix !== null && attr.prefix !== 'xmlns') {
          attr.namespaceURI = visible[attr.prefix];
          if (!attr.namespaceURI) return undefined;
        }
        // the same attribute twice
        const map = element.attributes;
        const { namespaceURI: ns, localName } = attr;
        if ((ns ? map._nsIndex[ns] : map._noNsIndex)?.[localName]) {
          return undefined;
        }
        attach(element, attr);
      }

      link(parent, element);
      if (parent === doc) doc.documentElement = element;
      at = p + 1;
      if (outer.length >= MAX_DEPTH) return undefined;
      if (!closed) {
        outer.push(namespaces);
        namespaces = visible;
        parent = element;
      }
    }

    if (parent === doc) {
      // xmldom drops white space after the root element
      for (let i = at; i < source.length; i++) {
        if (!isSpace(source.charCodeAt(i))) return undefined;
      }
      return doc;
    }
    const next = source.indexOf('<', at);
    if (next < 0) return undefined;
    if (next > at && !addText(parent, at, next)) return undefined;
    at = next;
  }
};

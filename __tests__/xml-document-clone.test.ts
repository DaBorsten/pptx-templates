import fs from 'fs';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { cloneDocument } from '../src/helper/xml-clone';
import { parseXml } from '../src/helper/xml-parse-cache';
import {
  MAX_DEPTH,
  normalizeLineEndings,
  parseXmlFast,
} from '../src/helper/xml-fast-parse';

/**
 * cloneDocument stands in for parsing the same XML again (the parse cache
 * of Archive.parseXml); the copy must be what a new parse gives.
 */

// xmldom internals (_nsMap, own fields) are compared field by field
// eslint-disable-next-line @typescript-eslint/no-explicit-any
type AnyNode = Record<string, any>;

/**
 * The scalar properties as they read: own ones and the ones of the
 * prototype (a parsed element has its own `prefix: null`, a copy reads
 * the same null from the prototype, as xmldom's cloneNode makes it).
 */
const PROTOTYPE_SCALARS = [
  'nodeName',
  'nodeType',
  'tagName',
  'localName',
  'prefix',
  'namespaceURI',
  'name',
  'value',
  'nodeValue',
  'data',
  'target',
  'specified',
];
const scalars = (node: AnyNode): string =>
  JSON.stringify(
    [...new Set([...Object.keys(node), ...PROTOTYPE_SCALARS])]
      .filter((k) => k !== '_inc')
      .filter((k) => typeof node[k] !== 'object' || node[k] === null)
      // links to no node: own or inherited null, both read as null
      .filter((k) => !/^(first|last)Child$|Sibling$/.test(k) || node[k])
      .sort()
      .map((k) => [k, node[k]]),
  );

const ownMap = (map: AnyNode | undefined) =>
  map ? JSON.stringify(Object.keys(map).map((k) => [k, map[k]])) : '-';

const difference = (
  a: AnyNode,
  b: AnyNode,
  docA: AnyNode,
  docB: AnyNode,
  at: string,
): string | undefined => {
  if (scalars(a) !== scalars(b)) return `${at}: ${scalars(a)} / ${scalars(b)}`;
  if (a.ownerDocument !== docA || b.ownerDocument !== docB) {
    return `${at}: ownerDocument`;
  }
  if (ownMap(a._nsMap) !== ownMap(b._nsMap)) return `${at}: _nsMap`;
  if (a.attributes) {
    if (a.attributes.length !== b.attributes.length) return `${at}: attrs`;
    for (let i = 0; i < a.attributes.length; i++) {
      const x = a.attributes.item(i);
      const y = b.attributes.item(i);
      if (y.ownerElement !== b) return `${at}: ownerElement`;
      const d = difference(x, y, docA, docB, `${at}@${x.name}`);
      if (d) return d;
    }
    // lookups by name and namespace, as code uses them
    for (let i = 0; i < a.attributes.length; i++) {
      const x = a.attributes.item(i);
      if (b.getAttribute(x.name) !== a.getAttribute(x.name)) {
        return `${at}: getAttribute(${x.name})`;
      }
      if (
        x.namespaceURI &&
        b.getAttributeNS(x.namespaceURI, x.localName) !==
          a.getAttributeNS(x.namespaceURI, x.localName)
      ) {
        return `${at}: getAttributeNS(${x.name})`;
      }
    }
  }
  const ca = Array.from((a.childNodes ?? []) as AnyNode[]);
  const cb = Array.from((b.childNodes ?? []) as AnyNode[]);
  if (ca.length !== cb.length) return `${at}: child count`;
  for (let i = 0; i < ca.length; i++) {
    if (cb[i].parentNode !== b) return `${at}/${i}: parentNode`;
    if (
      cb[i].previousSibling !== (cb[i - 1] ?? null) ||
      cb[i].nextSibling !== (cb[i + 1] ?? null)
    ) {
      return `${at}/${i}: siblings`;
    }
    const d = difference(ca[i], cb[i], docA, docB, `${at}/${i}`);
    if (d) return d;
  }
  return undefined;
};

const expectSameAsParse = (xml: string, at: string) => {
  expectSame(xml, at, (parse) => cloneDocument(parse()) as AnyNode);
};

const expectSame = (
  xml: string,
  at: string,
  make: (parse: () => AnyNode) => AnyNode,
) => {
  const parse = () =>
    new DOMParser({ normalizeLineEndings }).parseFromString(
      xml,
      'application/xml',
    ) as unknown as AnyNode;
  const parsed = parse();
  const copy = make(parse);
  expect(copy).toBeDefined();
  expect(difference(parsed, copy, parsed, copy, at)).toBeUndefined();
  for (const key of ['contentType', 'type', 'doctype']) {
    expect([at, key, copy[key]]).toEqual([at, key, parsed[key]]);
  }
  expect(copy.ownerDocument === copy).toBe(parsed.ownerDocument === parsed);
  expect(copy.implementation).toBeTruthy();
  expect(copy.documentElement?.tagName).toBe(parsed.documentElement?.tagName);
  expect(copy.documentElement).toBe(copy.lastChild);
  const s = new XMLSerializer();
  expect(s.serializeToString(copy as never)).toBe(
    s.serializeToString(parsed as never),
  );
  // namespaces resolve the same from every element
  const elsA = Array.from(parsed.getElementsByTagName('*')) as AnyNode[];
  const elsB = Array.from(copy.getElementsByTagName('*')) as AnyNode[];
  expect(elsB.length).toBe(elsA.length);
  for (let i = 0; i < elsA.length; i += Math.ceil(elsA.length / 30)) {
    const prefix = elsA[i].prefix ?? null;
    expect(elsB[i].lookupNamespaceURI(prefix)).toBe(
      elsA[i].lookupNamespaceURI(prefix),
    );
    expect(elsB[i].lookupPrefix(elsA[i].namespaceURI)).toBe(
      elsA[i].lookupPrefix(elsA[i].namespaceURI),
    );
  }
};

test('cloneDocument gives what parsing again gives, for every template part', async () => {
  const dir = `${__dirname}/pptx-templates`;
  let compared = 0;
  for (const file of fs.readdirSync(dir).filter((f) => f.endsWith('.pptx'))) {
    const zip = await JSZip.loadAsync(fs.readFileSync(`${dir}/${file}`));
    for (const part of Object.keys(zip.files)) {
      if (!/\.(xml|rels)$/.test(part)) continue;
      expectSameAsParse(
        await zip.file(part).async('string'),
        `${file}:${part}`,
      );
      compared++;
    }
  }
  expect(compared).toBeGreaterThan(1000);
}, 120_000);

test('cloneDocument: declaration, whitespace, default namespaces', () => {
  expectSameAsParse(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<Types xmlns="urn:t"><Default Extension="xml" ContentType="a/b"/>' +
      '<inner xmlns="" xmlns:q="urn:q" q:a="1">text &amp; more</inner></Types>',
    'default namespace',
  );
  expectSameAsParse('<root/>', 'no declaration');
  // other children: parse instead
  const withComment = new DOMParser().parseFromString(
    '<!-- c --><root/>',
    'application/xml',
  );
  expect(cloneDocument(withComment)).toBeUndefined();
  const html = new DOMParser().parseFromString('<p/>', 'text/html');
  expect(cloneDocument(html)).toBeUndefined();
});

/** parseXmlFast gives the same document as xmldom, or leaves it to it. */
const expectFastSame = (xml: string, at: string): boolean => {
  const fast = parseXmlFast(xml) as unknown as AnyNode | undefined;
  if (fast) expectSame(xml, at, () => fast);
  return !!fast;
};

test('parseXmlFast gives what xmldom gives, for every template part', async () => {
  const dir = `${__dirname}/pptx-templates`;
  let fast = 0;
  const left: string[] = [];
  for (const file of fs.readdirSync(dir).filter((f) => f.endsWith('.pptx'))) {
    const zip = await JSZip.loadAsync(fs.readFileSync(`${dir}/${file}`));
    for (const part of Object.keys(zip.files)) {
      if (!/\.(xml|rels)$/.test(part)) continue;
      const at = `${file}:${part}`;
      const xml = await zip.file(part).async('string');
      if (expectFastSame(xml.replace(/^\uFEFF/, ''), at)) fast++;
      else left.push(at);
    }
  }
  expect(fast).toBeGreaterThan(1000);
  expect(left.length).toBeLessThan(fast / 50);
}, 120_000);

test.each([
  '<a/>',
  '<?xml version="1.0"?><a b = "1"/>',
  `<a b='x "y"' c="&lt;&#65;&#x1F600;&quot;"> &amp;&gt;\r\n\t<b/>\u2028x</a>\r\n`,
  '<a xmlns="urn:a" xmlns:p="urn:p"><p:b p:c="1" c="2"><d xmlns=""/></p:b></a>',
  '<a xml:space="preserve" b="1\n2\t3"> </a >',
  '<a\n  b="1"\n  c="2"\n>\n<b/>\n</a>',
])('parseXmlFast gives what xmldom gives: %j', (xml) => {
  expectFastSame(xml, xml);
});

test.each([
  '',
  'text',
  '<a>',
  '<a></b>',
  '<a><b></a></b>',
  '<a/><b/>',
  '<a/>text',
  '<a b="1" b="2"/>',
  '<a b="1"c="2"/>',
  '<a b=1/>',
  '<a b/>',
  '<a b="<"/>',
  '<a>&nbsp;</a>',
  '<a>&#0;</a>',
  '<a>a & b</a>',
  '<p:a/>',
  '<a p:b="1"/>',
  '<a xmlns:p="urn:p" xmlns:q="urn:p" p:b="1" q:b="2"/>',
  '<a xmlns:xml="urn:x"/>',
  '<a xmlns:p=""/>',
  '<a><!-- c --></a>',
  '<a><![CDATA[x]]></a>',
  '<!DOCTYPE a [<!ENTITY e "x">]><a/>',
  '<a><?pi x?></a>',
  ' <?xml version="1.0"?><a/>',
  '<?xml version="1.0" foo="1"?><a/>',
  '<ä/>',
  '<a><xmlns/></a>',
  '<a>\uFFFD</a>',
])('parseXmlFast leaves it to xmldom: %j', (xml) => {
  expect(parseXmlFast(xml)).toBeUndefined();
});

test.each(['', '<!-- left to xmldom -->'])(
  'parseXml stops at MAX_DEPTH levels: %j',
  (comment) => {
    const nested = (levels: number) =>
      comment + '<a xmlns:q="u">'.repeat(levels) + '</a>'.repeat(levels);
    const leaf = '<a xmlns:q="u"></a>';
    const closed = (levels: number) => nested(levels).replace(leaf, '<a/>');
    for (const make of [nested, closed]) {
      expect(parseXml(make(MAX_DEPTH)).documentElement).toBeDefined();
      expect(() => parseXml(make(MAX_DEPTH + 1))).toThrow(/levels deep/);
    }
    // siblings do not add up
    expect(() =>
      parseXml(`${comment}<r>${'<a><b/></a>'.repeat(1000)}</r>`),
    ).not.toThrow();
  },
);

test('parseXmlFast never accepts damaged XML xmldom reads differently', () => {
  const base =
    '<?xml version="1.0" encoding="UTF-8"?>\n<p:a xmlns:p="urn:p" xmlns:r="urn:r" ' +
    'r:id="1" b="x&amp;y"><p:b>t &lt; u</p:b><c d=\'1\'/>\n</p:a>';
  const inserts = ['<', '>', '/', '"', "'", '&', '=', ' ', ':', ';', 'a', '\n'];
  let seed = 1;
  const random = (n: number) => {
    seed = (seed * 48271) % 2147483647;
    return seed % n;
  };
  let accepted = 0;
  for (let i = 0; i < 4000; i++) {
    const at = random(base.length);
    const xml =
      base.slice(0, at) +
      inserts[random(inserts.length)] +
      base.slice(at + random(3));
    const fast = parseXmlFast(xml) as unknown as AnyNode | undefined;
    if (!fast) continue;
    accepted++;
    const problems: string[] = [];
    const parsed = new DOMParser({
      onError: (_level, message) => void problems.push(message),
    }).parseFromString(xml, 'application/xml') as unknown as AnyNode;
    expect([xml, problems]).toEqual([xml, []]);
    expect(difference(parsed, fast, parsed, fast, xml)).toBeUndefined();
  }
  expect(accepted).toBeGreaterThan(100);
});

test.each(['', '<!-- left to xmldom -->'])(
  'only CR and CRLF are line ends, as in XML 1.0: %j',
  (comment) => {
    const doc = parseXml(`${comment}<a>1\r\n2\r3\u00854\u20285\u20296</a>`);
    expect(doc.documentElement.textContent).toBe(
      '1\n2\n3\u00854\u20285\u20296',
    );
  },
);

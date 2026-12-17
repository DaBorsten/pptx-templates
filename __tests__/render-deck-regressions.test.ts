import fs from 'fs';
import { deflateRawSync } from 'zlib';
import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';
import {
  checkTemplate,
  countFlowPages,
  renderDeck,
  XmlRelationshipHelper,
} from '../src/index';
import { packPptx } from '../src/extensions/template-render/zip-pack';
import { checkPptxInvariants } from './helpers/pptx-invariants';

const load = () =>
  JSZip.loadAsync(
    fs.readFileSync(__dirname + '/pptx-templates/SlideWithImages.pptx'),
  );
const first = 'ppt/slides/slide1.xml';
const rels = (part: string) =>
  part.replace('slides/', 'slides/_rels/') + '.rels';
const read = (zip: JSZip, part: string) => zip.file(part).async('string');
const pack = (zip: JSZip) => zip.generateAsync({ type: 'nodebuffer' });
const elements = async (zip: JSZip, part: string, name: string) =>
  Array.from(
    new DOMParser()
      .parseFromString(await read(zip, part), 'application/xml')
      .getElementsByTagName(name),
  );

// Follow presentation order independently of part numbers and ZIP order.
const paths = async (zip: JSZip) => {
  const relationships = await elements(
    zip,
    'ppt/_rels/presentation.xml.rels',
    'Relationship',
  );
  const ids = await elements(zip, 'ppt/presentation.xml', 'p:sldId');
  return ids.map(
    (id) =>
      'ppt/' +
      relationships
        .find((r) => r.getAttribute('Id') === id.getAttribute('r:id'))
        .getAttribute('Target'),
  );
};
const texts = async (zip: JSZip) =>
  Promise.all(
    (await paths(zip)).map(async (p) =>
      (await elements(zip, p, 'a:t')).map((t) => t.textContent).join(''),
    ),
  );

const tagged = async (text: string) => {
  const zip = await load();
  zip.file(
    first,
    (await read(zip, first)).replace(
      '<a:t>jpg</a:t>',
      () => '<a:t>' + text + '</a:t>',
    ),
  );
  return pack(zip);
};

test('external pictures are checked with XML-normalized attributes', async () => {
  const zip = await load();
  zip.file(
    first,
    (await read(zip, first)).replace('r:embed="rId2"', 'r:link="rId2"'),
  );
  zip.file(
    rels(first),
    (await read(zip, rels(first))).replace(
      'Target="../media/image1.jpg"',
      'Target="https://example.invalid/photo.jpg" TargetMode="Ext&#101;rnal"',
    ),
  );
  const input = await pack(zip);
  expect(await checkTemplate(input)).toEqual([
    expect.objectContaining({ feature: 'linkedFiles', part: rels(first) }),
  ]);
  await expect(
    renderDeck(input, {}, { untrustedTemplate: true }),
  ).rejects.toThrow(/linkedFiles/);
  expect(await checkTemplate(input, { allow: ['linkedFiles'] })).toEqual([]);
});

test('security checks distinguish real XML elements from comments', async () => {
  const zip = await load();
  const part = '[Content_Types].xml';
  zip.file(
    part,
    (await read(zip, part)).replace(
      '</Types>',
      '<!-- <Default ContentType="activeX"/> --><Default Extension="bin" ContentType="application/vnd.ms-office.vba&#80;roject"/></Types>',
    ),
  );
  expect((await checkTemplate(await pack(zip))).map((f) => f.feature)).toEqual([
    'macros',
  ]);
});

test('a malformed relationship part cannot pass the upload check', async () => {
  const zip = await load();
  zip.file(rels(first), '<Relationships><Relationship></Relationships>');
  await expect(checkTemplate(await pack(zip))).rejects.toThrow(
    /slide1.xml.rels/,
  );
});

test('checking action attributes does not build a DOM for uploaded parts', async () => {
  const zip = await load();
  zip.file(
    'customXml/item1.xml',
    '<data>' +
      '<transaction/>'.repeat(2000) +
      '<link label="a > b" action="unsupported"/>' +
      '<![CDATA[<fake action="ignored"/>]]></data>',
  );
  const input = await pack(zip);
  const parse = jest.spyOn(DOMParser.prototype, 'parseFromString');
  try {
    expect(await checkTemplate(input)).toEqual([
      {
        feature: 'actions',
        part: 'customXml/item1.xml',
        detail: 'action unsupported',
      },
    ]);
    expect(parse).not.toHaveBeenCalled();
  } finally {
    parse.mockRestore();
  }
});

test.each(['le', 'be'])('checks UTF-16%s parts by BOM', async (endian) => {
  const zip = await load();
  const encode = (xml: string) => {
    const bytes = Buffer.from('\uFEFF' + xml, 'utf16le');
    return endian === 'le' ? bytes : bytes.swap16();
  };
  zip.file('customXml/item1.xml', encode('<data>transaction</data>'));
  expect(await checkTemplate(await pack(zip))).toEqual([]);
  zip.file('customXml/item1.xml', encode('<link action="unsupported"/>'));
  expect((await checkTemplate(await pack(zip))).map((f) => f.feature)).toEqual([
    'actions',
  ]);
});

test('legacy VML with HTML line breaks still checks actions', async () => {
  const zip = await load();
  const part = 'ppt/drawings/vmlDrawing1.vml';
  zip.file(part, '<xml><br>transaction</xml>');
  expect(await checkTemplate(await pack(zip))).toEqual([]);
  zip.file(part, '<xml><br><link action="unsupported"/></xml>');
  expect((await checkTemplate(await pack(zip))).map((f) => f.feature)).toEqual([
    'actions',
  ]);
});

test('Strict slide relationships preserve both slides and tag rendering', async () => {
  const zip = await JSZip.loadAsync(await tagged('{{title}}'));
  const part = 'ppt/_rels/presentation.xml.rels';
  zip.file(
    part,
    (await read(zip, part)).replaceAll(
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"',
      'http://purl.oclc.org/ooxml/officeDocument/relationships/slide"',
    ),
  );
  const output = await renderDeck(await pack(zip), { title: 'Strict' });
  const actual = await texts(await JSZip.loadAsync(output));
  expect(actual).toHaveLength(2);
  expect(actual[0]).toBe('Strict');
});

test('renderDeck preserves the order of rearranged slides', async () => {
  const zip = await load();
  const pres = 'ppt/presentation.xml';
  const original = await texts(zip);
  zip.file(
    pres,
    (await read(zip, pres)).replace(
      /(<p:sldId [^>]+>)(<p:sldId [^>]+>)/,
      '$2$1',
    ),
  );
  const output = await renderDeck(await pack(zip), {});
  expect(await texts(await JSZip.loadAsync(output))).toEqual(
    original.reverse(),
  );
});

test.each(['{{LINK 3}}', '{{HTML html}}'])(
  '%s targets an output position even when part 3 exists',
  async (tag) => {
    const input = await tagged(tag);
    const data = { html: '<a href="3">Third</a>' };
    const output = await renderDeck(input, data, { slides: [1, 1, 1] });
    const zip = await JSZip.loadAsync(output);
    const slides = await paths(zip);
    const links = await elements(zip, rels(slides[0]), 'Relationship');
    expect(
      links
        .find((r) => r.getAttribute('Type').endsWith('/slide'))
        .getAttribute('Target'),
    ).toBe('../' + slides[2].slice(4));
    await expect(renderDeck(input, data, { slides: [1] })).rejects.toThrow(
      /link to slide 3/,
    );
  },
);

test('the last expression must fit the remaining output budget', async () => {
  const input = await tagged("{{'z'.repeat(32)}}");
  const render = (evaluationOutput: number) =>
    renderDeck(
      input,
      {},
      {
        slides: [1],
        limits: { evaluationOutput },
      },
    );
  await expect(render(31)).rejects.toThrow(/evaluationOutput/);
  expect(await texts(await JSZip.loadAsync(await render(32)))).toEqual([
    'z'.repeat(32),
  ]);
});

test('the deck step budget stops the current expression before a call', async () => {
  const call = jest.fn(() => 'called');
  await expect(
    renderDeck(
      await tagged('{{call()}}'),
      { call },
      {
        slides: [1],
        limits: { evaluationSteps: 1 },
      },
    ),
  ).rejects.toThrow(/evaluationSteps/);
  expect(call).not.toHaveBeenCalled();
});

test('flow counts XML character references in the function name', async () => {
  const input = await tagged(
    [
      '{{FOR i IN fl&#111;w(items, 1, { measure: false })}}',
      '{{i}}',
      '{{END-FOR}}',
    ].join('</a:t></a:r></a:p><a:p><a:r><a:t>'),
  );
  const data = { items: ['Alice', 'Bob', 'Cora'] };
  expect(await countFlowPages(input, 1, data)).toBe(3);
  const output = await renderDeck(input, data, { slides: [1] });
  expect(await texts(await JSZip.loadAsync(output))).toEqual(data.items);
});

test('the flow measurement and the output share the deck budget', async () => {
  const input = await tagged(
    [
      "{{'z'.repeat(100)}}",
      '{{FOR i IN flow(items, 1, { measure: false })}}',
      '{{i}}',
      '{{END-FOR}}',
    ].join('</a:t></a:r></a:p><a:p><a:r><a:t>'),
  );
  const data = { items: ['a'] };
  const limits = { evaluationOutput: 150 };
  expect(await countFlowPages(input, 1, data, { limits })).toBe(1);
  await expect(
    renderDeck(input, data, { slides: [1], limits }),
  ).rejects.toThrow(/evaluationOutput/);
});

test.each(['89504e470d0a1a0a', 'ffd8ff', '474946383961'])(
  'IMAGE refuses a signature without dimensions (%s)',
  async (hex) => {
    const input = await tagged('{{IMAGE photo}}');
    await expect(
      renderDeck(input, { photo: Buffer.from(hex, 'hex') }, { slides: [1] }),
    ).rejects.toThrow(/IMAGE/);
  },
);

test('IMAGE checks dimensions even with an explicit size', async () => {
  const photo = fs.readFileSync(__dirname + '/media/test.png');
  photo.writeUInt32BE(0, 16);
  const input = await tagged('{{IMAGE photo}}');
  await expect(
    renderDeck(
      input,
      {
        photo: { data: photo, width: 4, height: 2 },
      },
      { slides: [1] },
    ),
  ).rejects.toThrow(/dimensions/);
});

test('IMAGE reads JPEGs with padding between segments', async () => {
  const zip = await load();
  const jpeg = await zip.file('ppt/media/image1.jpg').async('nodebuffer');
  const next = 4 + jpeg.readUInt16BE(4);
  const photo = Buffer.concat([
    jpeg.subarray(0, next),
    Buffer.alloc(2),
    jpeg.subarray(next),
  ]);
  const output = await renderDeck(
    await tagged('{{IMAGE photo}}'),
    { photo },
    { slides: [1] },
  );
  const result = await JSZip.loadAsync(output);
  const pictures = result.file(/^ppt\/media\/.*\.jpe?g$/);
  const bytes = await Promise.all(pictures.map((p) => p.async('nodebuffer')));
  expect(bytes.some((b) => b.equals(photo))).toBe(true);
});

test('compression bounds outstanding work and preserves part order and bytes', async () => {
  const zip = new JSZip();
  const names = Array.from({ length: 40 }, (_, i) => i + '.xml');
  names.forEach((name) => zip.file(name, name));
  let active = 0;
  let peak = 0;
  const stored = await JSZip.loadAsync(await pack(zip));
  const output = await packPptx(stored, async (data) => {
    peak = Math.max(peak, ++active);
    await Promise.resolve();
    active--;
    return deflateRawSync(data);
  });
  expect(peak).toBeGreaterThan(1);
  expect(peak).toBeLessThanOrEqual(8);
  const loaded = await JSZip.loadAsync(output, { checkCRC32: true });
  expect(Object.keys(loaded.files)).toEqual(names);
  expect(await Promise.all(names.map((name) => read(loaded, name)))).toEqual(
    names,
  );
});

test('many LINK tags share an ID counter with HTML and images', async () => {
  const input = await tagged(
    '{{FOR i IN links}}{{LINK i}}{{END-FOR}}{{HTML html}}{{LINK last}}{{IMAGE photo}}',
  );
  const links = Array.from(
    { length: 100 },
    (_, i) => 'https://example.invalid/' + i,
  );
  const spy = jest.spyOn(XmlRelationshipHelper, 'getMaxId');
  try {
    const output = await renderDeck(
      input,
      {
        links,
        last: 'https://example.invalid/last',
        html: '<a href="https://example.invalid/html">HTML</a>',
        photo: fs.readFileSync(__dirname + '/media/test.png'),
      },
      { slides: [1] },
    );
    const zip = await JSZip.loadAsync(output);
    const all = await elements(
      zip,
      rels((await paths(zip))[0]),
      'Relationship',
    );
    expect(new Set(all.map((r) => r.getAttribute('Id'))).size).toBe(all.length);
    expect(
      all.filter((r) => r.getAttribute('Type').endsWith('/hyperlink')),
    ).toHaveLength(102);
    expect((await checkPptxInvariants(output)).errors).toEqual([]);
    expect(spy.mock.calls.length).toBeLessThan(10);
  } finally {
    spy.mockRestore();
  }
});

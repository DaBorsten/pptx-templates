import { Buffer } from 'buffer';
import fs from 'fs';
import path from 'path';
import JSZip from 'jszip';
import { checkTemplate, renderDeck } from '../src/index';

const REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const LAYOUT = 'ppt/slideLayouts/slideLayout2.xml';
const LAYOUT_RELS = 'ppt/slideLayouts/_rels/slideLayout2.xml.rels';

const deck = (name = 'SlideWithNotes.pptx') =>
  JSZip.loadAsync(
    fs.readFileSync(path.join(__dirname, 'pptx-templates', name)),
  );
const text = (zip: JSZip, name: string) => zip.file(name).async('string');
const edit = async (
  zip: JSZip,
  name: string,
  change: (xml: string) => string | Buffer,
) => zip.file(name, change(await text(zip, name)));
const pack = (zip: JSZip) =>
  zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
const addRel = (zip: JSZip, rels: string, attributes: string) =>
  edit(zip, rels, (xml) =>
    xml.replace(
      '</Relationships>',
      `<Relationship ${attributes}/></Relationships>`,
    ),
  );
const names = (zip: JSZip, pattern: RegExp) =>
  Object.keys(zip.files).filter((name) => pattern.test(name));
const rejected = (pptx: Buffer, error: RegExp) =>
  expect(renderDeck(pptx, {}, { untrustedTemplate: true })).rejects.toThrow(
    error,
  );

describe('parts with another name', () => {
  const renamed = async (
    extension: string,
    change: (xml: string) => string,
  ) => {
    const zip = await deck();
    const layout = LAYOUT.replace('.xml', `.${extension}`);
    const rels = LAYOUT_RELS.replace('.xml.', `.${extension}.`);
    zip.file(layout, change(await text(zip, LAYOUT)));
    zip.file(rels, await text(zip, LAYOUT_RELS));
    zip.remove(LAYOUT);
    zip.remove(LAYOUT_RELS);
    for (const part of [
      'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      '[Content_Types].xml',
    ]) {
      await edit(zip, part, (xml) =>
        xml.replace('slideLayout2.xml', `slideLayout2.${extension}`),
      );
    }
    return pack(zip);
  };
  const macro = (xml: string) =>
    xml.replace(
      /<p:cNvPr ([^>]*?)\/>/,
      '<p:cNvPr $1><a:hlinkClick r:id="" action="ppaction://macro?name=Evil"/></p:cNvPr>',
    );

  test.each(['dat', 'png', 'svg'])('actions in a .%s layout', async (ext) => {
    const pptx = await renamed(ext, macro);
    expect(await checkTemplate(pptx)).toEqual([
      expect.objectContaining({
        feature: 'actions',
        part: LAYOUT.replace('xml', ext),
      }),
    ]);
    await rejected(pptx, /ppaction:\/\/macro\?name=Evil \(actions\)/);
  });

  test('a DTD in a .dat layout', async () => {
    const pptx = await renamed('dat', (xml) =>
      xml.replace('?>', '?><!DOCTYPE p:sldLayout>'),
    );
    await rejected(pptx, /slideLayout2\.dat: DTD \(dtd\)/);
  });

  test('a harmless .dat layout passes', async () => {
    const pptx = await renamed('dat', (xml) => xml);
    expect(await checkTemplate(pptx)).toEqual([]);
  });
});

test('a picture may be an SVG with a DTD, in another encoding', async () => {
  const zip = await deck();
  zip.file(
    'ppt/media/a.svg',
    Buffer.from(
      '<?xml version="1.0" encoding="iso-8859-1"?><!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd" [<!ENTITY ns_svg "http://www.w3.org/2000/svg">]><svg xmlns="&ns_svg;"><title>\xe4 action="x"</title></svg>',
      'latin1',
    ),
  );
  expect(await checkTemplate(await pack(zip))).toEqual([]);
  // no such exception for a declared encoding that can hide other markup
  zip.file(
    'ppt/media/a.svg',
    '<?xml version="1.0" encoding="UTF-7"?><!--+AC0ALQA+ --><svg/>',
  );
  await expect(checkTemplate(await pack(zip))).rejects.toThrow(/encoding/);
});

test('web extension task panes are reported as webExtensions', async () => {
  const zip = await deck();
  const MS = 'http://schemas.microsoft.com/office/2011/relationships';
  await addRel(
    zip,
    '_rels/.rels',
    `Id="rId9" Type="${MS}/webextensiontaskpanes" Target="ppt/webextensions/taskpanes.xml"`,
  );
  zip.file('ppt/webextensions/taskpanes.xml', '<taskpanes/>');
  zip.file(
    'ppt/webextensions/_rels/taskpanes.xml.rels',
    `<Relationships><Relationship Id="rId1" Type="${MS}/webextension" Target="webextension1.xml"/></Relationships>`,
  );
  zip.file('ppt/webextensions/webextension1.xml', '<webextension/>');
  const pptx = await pack(zip);
  expect(
    (await checkTemplate(pptx)).map((f) => `${f.feature} ${f.part}`),
  ).toEqual([
    'webExtensions _rels/.rels',
    'webExtensions ppt/webextensions/_rels/taskpanes.xml.rels',
  ]);
  await rejected(pptx, /\(webExtensions\)/);
  expect(await checkTemplate(pptx, { allow: ['webExtensions'] })).toEqual([]);
});

describe('encodings', () => {
  const withRels = async (change: (xml: string) => string | Buffer) => {
    const zip = await deck();
    await edit(zip, LAYOUT_RELS, change);
    return pack(zip);
  };
  const declare = (encoding: string) => (xml: string) =>
    xml.replace('encoding="UTF-8"', `encoding="${encoding}"`);

  test('a declared encoding that is not the one of the bytes is refused', async () => {
    const hidden = Buffer.from(
      `--><Relationship Id="rId99" Type="${REL}/image" Target="file:///\\\\server.invalid\\a.png" TargetMode="External"/><!--`,
      'utf16le',
    )
      .swap16()
      .toString('base64')
      .replace(/=+$/, '');
    const utf7 = await withRels((xml) =>
      declare('UTF-7')(xml).replace(
        '</Relationships>',
        `<!--+${hidden} --></Relationships>`,
      ),
    );
    await rejected(utf7, /slideLayout2\.xml\.rels: .*encoding.*UTF-7/);
    const padded = await withRels((xml) =>
      declare('UTF-7')(xml).replace(
        ' encoding',
        ' '.repeat(5000) + ' encoding',
      ),
    );
    await rejected(padded, /encoding UTF-7/);
    const noVersion = await withRels((xml) =>
      declare('UTF-7')(xml).replace(' version="1.0"', ''),
    );
    await rejected(noVersion, /encoding UTF-7/);
    for (const encoding of ['windows-1252', 'UTF-16']) {
      const pptx = await withRels(declare(encoding));
      await rejected(pptx, /encoding/);
    }
    const utf16 = await withRels((xml) =>
      Buffer.from(`\ufeff${xml}`, 'utf16le'),
    );
    await rejected(utf16, /encoding.*UTF-8/);
  });

  test('UTF-8 and UTF-16 as declared pass', async () => {
    for (const change of [
      declare('utf-8'),
      (xml: string) => `\ufeff${xml}`,
      (xml: string) => xml.replace(/<\?xml[^>]*\?>/, ''),
      (xml: string) =>
        Buffer.from(`\ufeff${declare('UTF-16')(xml)}`, 'utf16le'),
    ]) {
      expect(await checkTemplate(await withRels(change))).toEqual([]);
    }
  });
});

describe('actions xmldom reads without white space before them', () => {
  const slide = async (link: string) => {
    const zip = await deck();
    await edit(zip, 'ppt/slides/slide1.xml', (xml) =>
      xml.replace(/<p:cNvPr ([^>]*?)\/>/, `<p:cNvPr $1>${link}</p:cNvPr>`),
    );
    return pack(zip);
  };
  test.each([
    '<a:hlinkClick r:id=""action="ppaction://program"/>',
    '<a:hlinkClick r:id=""\u0085action="ppaction://program"/>',
    '<a:hlinkClick r:id="" action\u0085="ppaction://program"/>',
  ])('%j', async (link) => {
    const pptx = await slide(link);
    await expect(checkTemplate(pptx)).rejects.toThrow(/slide1\.xml/);
    await rejected(pptx, /slide1\.xml/);
  });
});

test('an embedded document of a layout in ppt/charts is found', async () => {
  const embed = async (target: string, extra?: string) => {
    const zip = await deck();
    const rels = target.replace(/([^/]+)$/, '_rels/$1.rels');
    zip.file(target, await text(zip, LAYOUT));
    zip.file(rels, await text(zip, LAYOUT_RELS));
    zip.file('ppt/embeddings/a.xlsx', 'x');
    await addRel(
      zip,
      rels,
      `Id="rId99" Type="${REL}/package" Target="../embeddings/a.xlsx"`,
    );
    if (extra) zip.file(extra, '<c:chartSpace xmlns:c="urn:c"/>');
    return checkTemplate(await pack(zip));
  };
  const finding = [expect.objectContaining({ feature: 'oleObjects' })];
  expect(await embed('ppt/charts/chart1.xml')).toEqual(finding);
  // the same part name for OPC
  expect(await embed('ppt/charts/chart1.xml', 'ppt/charts/Chart1.xml')).toEqual(
    finding,
  );
  const charts = await deck('SlideWithCharts.pptx');
  expect(names(charts, /^ppt\/embeddings\//)).not.toHaveLength(0);
  expect(await checkTemplate(await pack(charts))).toEqual([]);
});

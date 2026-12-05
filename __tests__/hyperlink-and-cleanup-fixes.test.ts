import * as path from 'path';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import Automizer, { modify, XmlElement } from '../src/index';
import ModifyCleanupHelper from '../src/helper/modify-cleanup-helper';
import ModifyTableHelper from '../src/helper/modify-table-helper';
import PptxGenJS from '../src/vendor/pptxgenjs';
import { expectXml } from './helpers/expect-xml';

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;

test('removeBackground removes the fill, not the outline color', () => {
  const doc = new DOMParser().parseFromString(
    '<p:sp xmlns:p="p" xmlns:a="a"><p:spPr>' +
      '<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>' +
      '</p:spPr></p:sp>',
    'text/xml',
  );
  const sp = doc.documentElement as unknown as XmlElement;
  ModifyCleanupHelper.removeBackground(sp);
  expect(new XMLSerializer().serializeToString(doc)).toContain(
    '<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>',
  );

  const filled = new DOMParser().parseFromString(
    '<p:sp xmlns:p="p" xmlns:a="a"><p:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:spPr></p:sp>',
    'text/xml',
  );
  ModifyCleanupHelper.removeBackground(
    filled.documentElement as unknown as XmlElement,
  );
  expect(new XMLSerializer().serializeToString(filled)).not.toContain(
    'solidFill',
  );
});

test('setHyperlinkTarget with a slide number targets slideN.xml', async () => {
  const file = 'set-hyperlink-target-internal.test.pptx';
  await new Automizer({ templateDir, outputDir })
    .loadRoot('RootTemplate.pptx')
    .load('EmptySlide.pptx', 'empty')
    .addSlide('empty', 1, (slide) => {
      slide.modifyElement('Textfeld 3', [
        (element: XmlElement, relation: XmlElement) =>
          modify.addHyperlink('https://example.com')(element, relation),
        (element: XmlElement, relation: XmlElement) =>
          modify.setHyperlinkTarget(1, false)(element, relation),
      ]);
    })
    .write(file);

  const rels = await expectXml(file, 'ppt/slides/_rels/slide2.xml.rels');
  expect(rels.raw()).toContain('Target="../slides/slide1.xml"');
  expect(rels.raw()).not.toMatch(/Target="\.\.\/slides\/1"/);
});

test('a picture hyperlink from generate() keeps its relationship', async () => {
  const file = 'generate-pptxgenjs-image-hyperlink.test.pptx';
  await new Automizer({ templateDir, outputDir })
    .loadRoot('EmptyTemplate.pptx')
    .load('EmptySlide.pptx', 'empty')
    .addSlide('empty', 1, (slide) => {
      slide.generate(async (generated) => {
        generated.addImage({
          path: path.join(__dirname, 'media', 'test.png'),
          x: 1,
          y: 1,
          w: 1,
          h: 1,
          hyperlink: { url: 'https://example.com/?a=1&b=2' },
        });
      });
    })
    .write(file);

  const slide = await expectXml(file, 'ppt/slides/slide1.xml');
  const rId = /<a:hlinkClick r:id="([^"]+)"/.exec(slide.raw())?.[1];
  expect(rId).toBeDefined();
  const rels = await expectXml(file, 'ppt/slides/_rels/slide1.xml.rels');
  expect(rels.raw()).toContain(
    `Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/?a=1&amp;b=2"`,
  );
});

test('an unreachable image URL rejects instead of crashing the process', async () => {
  const pptx = new PptxGenJS();
  pptx.addSlide().addImage({
    path: 'https://nonexistent.invalid/x.png',
    x: 1,
    y: 1,
    w: 1,
    h: 1,
  });
  await expect(pptx.stream()).rejects.toThrow(/Unable to load image/);
});

test('addHyperlink and setTableStyle insert in schema order', () => {
  const parse = (xml: string) =>
    new DOMParser().parseFromString(xml, 'text/xml');
  const serialize = (doc: ReturnType<typeof parse>) =>
    new XMLSerializer().serializeToString(doc);

  const sp = parse(
    '<p:sp xmlns:p="p" xmlns:a="a"><p:txBody><a:p><a:r>' +
      '<a:rPr><a:latin typeface="Arial"/><a:rtl val="0"/><a:extLst/></a:rPr>' +
      '<a:t>x</a:t></a:r></a:p></p:txBody></p:sp>',
  );
  const rels = parse(
    '<Relationships><Relationship Id="rId1" Type="t" Target="x"/></Relationships>',
  );
  modify.addHyperlink('https://example.com')(
    sp.documentElement as unknown as XmlElement,
    rels.documentElement as unknown as XmlElement,
  );
  expect(serialize(sp)).toMatch(
    /<a:latin typeface="Arial"\/><a:hlinkClick [^>]*\/><a:rtl val="0"\/><a:extLst\/>/,
  );

  const tbl = parse(
    '<a:tbl xmlns:a="a"><a:tblPr><a:solidFill/><a:extLst/></a:tblPr></a:tbl>',
  );
  ModifyTableHelper.setTableStyle('{ID}', [])(
    tbl.documentElement as unknown as XmlElement,
  );
  expect(serialize(tbl)).toContain(
    '<a:solidFill/><a:tableStyleId>{ID}</a:tableStyleId><a:extLst/>',
  );
});

import Automizer, { modify, XmlElement } from '../src/index';
import {
  assertLinkScheme,
  runWithLinkSchemes,
} from '../src/extensions/link-scheme';
import { expectXml } from './helpers/expect-xml';

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;

test.each([
  'https://example.com',
  'HTTP://example.com',
  'mailto:a@example.com',
  'tel:+4930123',
])('allows %s', (url) => expect(() => assertLinkScheme(url)).not.toThrow());

test.each([
  'javascript:alert(1)',
  ' java\tscript:alert(1)',
  'file:///C:/Windows/calc.exe',
  '\\\\attacker\\share\\x',
  'C:\\Windows\\calc.exe',
  'other.pptx',
  'ms-msdt:/id PCWDiagnostic',
  'search-ms:query=x',
])('rejects %s', (url) => expect(() => assertLinkScheme(url)).toThrow(/not allowed/));

test('an opt-in allows a scheme, file also schemeless targets', () => {
  expect(() => assertLinkScheme('file:///x', ['file'])).not.toThrow();
  expect(() => assertLinkScheme('\\\\host\\share', ['file'])).not.toThrow();
  runWithLinkSchemes(['ms-excel:'], () =>
    expect(() => assertLinkScheme('ms-excel:ofe|u|x')).not.toThrow(),
  );
  expect(() => assertLinkScheme('ms-excel:ofe|u|x')).toThrow();
});

const linkTo = (url: string) => (element: XmlElement, relation: XmlElement) =>
  modify.addHyperlink(url)(element, relation);

test('write() rejects a javascript: link', async () => {
  const pres = new Automizer({ templateDir, outputDir })
    .loadRoot('RootTemplate.pptx')
    .load('EmptySlide.pptx', 'empty')
    .addSlide('empty', 1, (slide) => {
      slide.modifyElement('Textfeld 3', [linkTo('javascript:alert(1)')]);
    });
  await expect(pres.write('link-scheme-rejected.test.pptx')).rejects.toThrow(
    /scheme "javascript" is not allowed/,
  );
});

test('allowedLinkSchemes lets a file: link through', async () => {
  const file = 'link-scheme-file-allowed.test.pptx';
  await new Automizer({
    templateDir,
    outputDir,
    allowedLinkSchemes: ['file'],
  })
    .loadRoot('RootTemplate.pptx')
    .load('EmptySlide.pptx', 'empty')
    .addSlide('empty', 1, (slide) => {
      slide.modifyElement('Textfeld 3', [linkTo('file:///C:/docs/a.pdf')]);
    })
    .write(file);

  const rels = await expectXml(file, 'ppt/slides/_rels/slide2.xml.rels');
  expect(rels.raw()).toContain('Target="file:///C:/docs/a.pdf"');
});

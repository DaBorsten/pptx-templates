import Automizer, { modify } from '../src/index';
import { ShapeModificationCallback } from '../src/types/types';
import { expectXml } from './helpers/expect-xml';

/** Regression tests of the audit: HTML and MultiText without visible text. */

const setText = async (callback: unknown, output: string) => {
  const pres = new Automizer({
    templateDir: `${__dirname}/pptx-templates`,
    outputDir: `${__dirname}/pptx-output`,
    verbosity: 0,
  })
    .loadRoot('RootTemplate.pptx')
    .load('TextReplace.pptx', 'text');
  pres.addSlide('text', 1, (slide) => {
    slide.modifyElement('setText', callback as ShapeModificationCallback);
  });
  await pres.write(output);

  const slide = await expectXml(output, 'ppt/slides/slide2.xml');
  return slide
    .elements('p:sp')
    .find(
      (shape) =>
        shape.getElementsByTagName('p:cNvPr')[0].getAttribute('name') ===
        'setText',
    )
    .getElementsByTagName('p:txBody')[0];
};

test.each([
  ['empty body', modify.htmlToMultiText('<html><body></body></html>')],
  [
    'blank div',
    modify.htmlToMultiText('<html><body><div> </div></body></html>'),
  ],
  ['no paragraphs', modify.setMultiText([])],
])('%s leaves one empty paragraph', async (_, callback) => {
  const txBody = await setText(callback, 'audit-modify-text-empty.test.pptx');

  expect(Array.from(txBody.childNodes).map((node) => node.nodeName)).toEqual([
    'a:bodyPr',
    'a:lstStyle',
    'a:p',
  ]);
  expect(txBody.textContent).toBe('');
});

test('htmlToMultiText skips content a browser does not show', async () => {
  const txBody = await setText(
    modify.htmlToMultiText(
      '<html><head><title>head</title></head><body><style>p{color:red}</style>' +
        '<script>alert(1)</script><p>one<style>b{}</style> two</p>' +
        '<title>title</title></body></html>',
    ),
    'audit-modify-text-hidden.test.pptx',
  );

  expect(txBody.textContent).toBe('one two');
  expect(txBody.getElementsByTagName('a:p')).toHaveLength(1);
});

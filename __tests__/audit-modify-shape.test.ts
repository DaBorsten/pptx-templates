import Automizer, {
  modify,
  ModifyColorHelper,
  ModifyImageHelper,
  XmlElement,
} from '../src/index';
import { ShapeModificationCallback } from '../src/types/types';
import { expectXml } from './helpers/expect-xml';
import { opaquePng } from './helpers/png';

/** Regression tests of the audit: position, attributes, links and pictures. */

const modifyShape = async (
  [template, slideNumber, name]: [string, number, string],
  callbacks: (pres: Automizer) => unknown[],
  output: string,
) => {
  const pres = new Automizer({
    templateDir: `${__dirname}/pptx-templates`,
    outputDir: `${__dirname}/pptx-output`,
    verbosity: 0,
  })
    .loadRoot('EmptyTemplate.pptx')
    .loadMediaBuffer(
      'wide.png',
      opaquePng(10, 1, () => [255, 0, 0]),
    )
    .load(template, 'shapes');
  pres.addSlide('shapes', slideNumber, (slide) => {
    slide.modifyElement(name, callbacks(pres) as ShapeModificationCallback[]);
  });
  await pres.write(output);

  const slide = await expectXml(output, 'ppt/slides/slide1.xml');
  return slide
    .elements('p:cNvPr')
    .find((element) => element.getAttribute('name') === name).parentNode
    .parentNode as XmlElement;
};

const childNames = (element: XmlElement) =>
  Array.from(element.childNodes).map((node) => node.nodeName);

const rectangle: [string, number, string] = [
  'EmptySlidePlaceholders.pptx',
  1,
  'Rechteck 1',
];

test.each([
  ['setPosition', modify.setPosition],
  ['updatePosition', modify.updatePosition],
])('%s skips values that are not numbers', async (name, modifier) => {
  const size = (shape: XmlElement) => {
    const ext = shape
      .getElementsByTagName('a:xfrm')[0]
      .getElementsByTagName('a:ext')[0];
    return [ext.getAttribute('cx'), ext.getAttribute('cy')];
  };
  const output = `audit-modify-shape-${name}.test.pptx`;
  const template = await modifyShape(rectangle, () => [], output);

  expect(
    size(
      await modifyShape(
        rectangle,
        () => [modifier({ x: 1000, w: undefined, h: NaN })],
        output,
      ),
    ),
  ).toEqual(size(template));
});

test('setPosition puts a new a:xfrm before the fill', async () => {
  const shape = await modifyShape(
    ['EmptySlidePlaceholders.pptx', 1, 'Titel 4'],
    () => [
      (element: XmlElement) => {
        const spPr = element.getElementsByTagName('p:spPr')[0];
        spPr.appendChild(element.ownerDocument.createElement('a:noFill'));
      },
      modify.setPosition({ x: 1000 }),
    ],
    'audit-modify-shape-xfrm.test.pptx',
  );

  expect(childNames(shape.getElementsByTagName('p:spPr')[0])).toEqual([
    'a:xfrm',
    'a:noFill',
  ]);
});

test('setAttribute removes characters that XML does not allow', async () => {
  const shape = await modifyShape(
    rectangle,
    () => [modify.setAttribute('p:cNvPr', 'descr', 'R&\u000C\u0001D')],
    'audit-modify-shape-attribute.test.pptx',
  );

  expect(shape.getElementsByTagName('p:cNvPr')[0].getAttribute('descr')).toBe(
    'R&D',
  );
});

test('addHyperlink puts the run before a:endParaRPr', async () => {
  const shape = await modifyShape(
    ['EmptySlidePlaceholders.pptx', 3, 'Titel 16'],
    () => [modify.addHyperlink('https://example.com')],
    'audit-modify-shape-hyperlink.test.pptx',
  );

  expect(childNames(shape.getElementsByTagName('a:p')[0])).toEqual([
    'a:r',
    'a:endParaRPr',
  ]);
});

test('solidFill on a shape without any fill colors the shape', async () => {
  const shape = await modifyShape(
    ['EmptySlidePlaceholders.pptx', 3, 'Titel 16'],
    () => [ModifyColorHelper.solidFill({ type: 'srgbClr', value: 'FF0000' })],
    'audit-modify-shape-fill.test.pptx',
  );

  expect(childNames(shape)).toEqual(['p:nvSpPr', 'p:spPr', 'p:txBody']);
  expect(childNames(shape.getElementsByTagName('p:spPr')[0])).toEqual([
    'a:solidFill',
  ]);
});

test('setRelationTargetCover crops a picture that was never cropped', async () => {
  const picture = await modifyShape(
    ['SlideWithImages.pptx', 2, 'imagePNG'],
    (pres) => [ModifyImageHelper.setRelationTargetCover('wide.png', pres)],
    'audit-modify-shape-cover.test.pptx',
  );

  const blipFill = picture.getElementsByTagName('p:blipFill')[0];
  expect(childNames(blipFill)).toEqual(['a:blip', 'a:srcRect', 'a:stretch']);
  const crop = ['l', 't', 'r', 'b'].map((side) =>
    Number(blipFill.getElementsByTagName('a:srcRect')[0].getAttribute(side)),
  );
  expect(crop[0]).toBeGreaterThan(0);
  expect(crop).toEqual([crop[0], 0, crop[0], 0]);
});

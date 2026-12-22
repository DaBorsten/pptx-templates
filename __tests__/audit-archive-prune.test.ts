import { Buffer } from 'buffer';
import fs from 'fs';
import path from 'path';
import JSZip from 'jszip';
import { renderDeck } from '../src/index';
import {
  removeUnreachableParts,
  retargetSlideLinks,
} from '../src/extensions/template-render/prune';

const REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relation = (id: string, type: string, target: string) =>
  `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`;
const rels = (content: string) => `<Relationships>${content}</Relationships>`;
const names = (zip: JSZip) =>
  Object.keys(zip.files).filter((name) => !zip.files[name].dir);
const elapsed = async (run: () => Promise<void>) => {
  const start = Date.now();
  await run();
  return Date.now() - start;
};

/** A package with one custom part, its relationships and a picture. */
const custom = (partRels: string, part = '<r/>') =>
  new JSZip()
    .file('_rels/.rels', rels(relation('rId1', 'customXml', 'a/item.xml')))
    .file('a/item.xml', part)
    .file('a/_rels/item.xml.rels', partRels)
    .file('a/i.png', 'x');

test('unclosed Relationship tags are read in linear time', async () => {
  const zip = custom('<Relationship '.repeat(35_000));
  expect(await elapsed(() => removeUnreachableParts(zip))).toBeLessThan(3000);
  expect(names(zip)).not.toContain('a/i.png');
}, 60_000);

test('unclosed content type tags are read in linear time', async () => {
  const zip = custom(rels(''));
  zip.file('[Content_Types].xml', '<Override '.repeat(50_000));
  expect(await elapsed(() => removeUnreachableParts(zip))).toBeLessThan(3000);
}, 60_000);

test('many unused pictures of a large part are found in linear time', async () => {
  const many = Array.from({ length: 1500 }, (_, i) =>
    relation(`rId9${i}x`, 'image', 'i.png'),
  );
  const part = `<r>${'"rId9'.repeat(1_600_000)}</r>`;
  const zip = custom(rels(many.join('')), part);
  expect(await elapsed(() => removeUnreachableParts(zip))).toBeLessThan(3000);
  expect(names(zip)).not.toContain('a/i.png');
}, 60_000);

test.each([`<r a="rId7"/>`, `<r a='rId7'/>`, `<r t="it's" a="rId7"/>`])(
  'a used picture stays: %s',
  async (part) => {
    const zip = custom(rels(relation('rId7', 'image', 'i.png')), part);
    await removeUnreachableParts(zip);
    expect(names(zip)).toContain('a/i.png');
  },
);

test('many removed jump links go in linear time', async () => {
  const count = 20_000;
  const ids = Array.from({ length: count }, (_, i) => `rId${i + 10}`);
  const slideRels = rels(
    ids.map((id) => relation(id, 'slide', 'slide2.xml')).join(''),
  );
  const slide = `<p:sld>${ids
    .map(
      (id, i) =>
        `<a:rPr>${i % 2 ? `<a:hlinkClick r:id="${id}"/>` : `<a:hlinkHover r:id='${id}'><a:snd r:embed="x"/></a:hlinkHover>`}</a:rPr>`,
    )
    .join('')}<a:hlinkClick r:id="rId1"/></p:sld>`;
  const zip = new JSZip()
    .file('ppt/presentation.xml', '<p:sldId id="256" r:id="rId1"/>')
    .file(
      'ppt/_rels/presentation.xml.rels',
      rels(relation('rId1', 'slide', 'slides/slide1.xml')),
    )
    .file('ppt/slides/slide1.xml', slide)
    .file('ppt/slides/_rels/slide1.xml.rels', slideRels);
  const template = new JSZip().file(
    'ppt/slides/_rels/slide1.xml.rels',
    slideRels,
  );
  const run = () => retargetSlideLinks(zip, template, [1]);
  expect(await elapsed(run)).toBeLessThan(3000);
  const result = await zip.file('ppt/slides/slide1.xml').async('string');
  expect(result.match(/<a:hlink[^>]*>/g)).toEqual([
    '<a:hlinkClick r:id="rId1"/>',
  ]);
}, 120_000);

test.each(['<a:hlinkClick>', '<a:hlinkClick r:id="rId10">'])(
  'unclosed links in a comment are read in linear time: %s',
  async (tag) => {
    const slideRels = rels(relation('rId10', 'slide', 'slide2.xml'));
    const comment = `<!--${tag.repeat(100_000)}-->`;
    const zip = new JSZip()
      .file('ppt/presentation.xml', '<p:sldId id="256" r:id="rId1"/>')
      .file(
        'ppt/_rels/presentation.xml.rels',
        rels(relation('rId1', 'slide', 'slides/slide1.xml')),
      )
      .file(
        'ppt/slides/slide1.xml',
        `<p:sld>${comment}<a:hlinkClick r:id="rId10"/></p:sld>`,
      )
      .file('ppt/slides/_rels/slide1.xml.rels', slideRels);
    const template = new JSZip().file(
      'ppt/slides/_rels/slide1.xml.rels',
      slideRels,
    );
    const run = () => retargetSlideLinks(zip, template, [1]);
    expect(await elapsed(run)).toBeLessThan(3000);
    const result = await zip.file('ppt/slides/slide1.xml').async('string');
    // not toBe: it would print megabytes
    expect(result === `<p:sld>${comment}</p:sld>`).toBe(true);
  },
  120_000,
);

describe('renderDeck keeps parts in use', () => {
  const LAYOUT = 'ppt/slideLayouts/slideLayout2.xml';
  const deck = () =>
    JSZip.loadAsync(
      fs.readFileSync(
        path.join(__dirname, 'pptx-templates', 'SlideWithNotes.pptx'),
      ),
    );
  const render = async (zip: JSZip) =>
    JSZip.loadAsync(
      await renderDeck(await zip.generateAsync({ type: 'nodebuffer' }), {}),
    );

  test('named in another case', async () => {
    const zip = await deck();
    const master = 'ppt/slideMasters/_rels/slideMaster1.xml.rels';
    const xml = await zip.file(master).async('string');
    zip.file(
      master,
      xml.replace(
        '../slideLayouts/slideLayout2',
        '../SlideLayouts/SlideLayout2',
      ),
    );
    const types = await zip.file('[Content_Types].xml').async('string');
    zip.file(
      '[Content_Types].xml',
      types.replace(
        '/ppt/slideLayouts/slideLayout2',
        '/ppt/slidelayouts/slideLayout2',
      ),
    );
    const output = await render(zip);
    expect(names(output)).toContain(LAYOUT);
    expect(await output.file('[Content_Types].xml').async('string')).toContain(
      '/ppt/slidelayouts/slideLayout2.xml',
    );
  });

  test('used by a part in UTF-16', async () => {
    for (const bigEndian of [false, true]) {
      const zip = await deck();
      const xml = (await zip.file(LAYOUT).async('string'))
        .replace('encoding="UTF-8"', 'encoding="UTF-16"')
        .replace(
          /(<p:cSld[^>]*>)/,
          '$1<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rId7"/></a:blipFill><a:effectLst/></p:bgPr></p:bg>',
        );
      const bytes = Buffer.from(`\ufeff${xml}`, 'utf16le');
      zip.file(LAYOUT, bigEndian ? bytes.swap16() : bytes);
      const layoutRels = LAYOUT.replace(
        'slideLayout2.xml',
        '_rels/slideLayout2.xml.rels',
      );
      zip.file(
        layoutRels,
        (await zip.file(layoutRels).async('string')).replace(
          '</Relationships>',
          `${relation('rId7', 'image', '../media/bg.jpeg')}</Relationships>`,
        ),
      );
      zip.file(
        'ppt/media/bg.jpeg',
        await zip.file('docProps/thumbnail.jpeg').async('nodebuffer'),
      );
      expect(names(await render(zip))).toContain('ppt/media/bg.jpeg');
    }
  });
});

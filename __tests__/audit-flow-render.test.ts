import fs from 'fs';
import JSZip from 'jszip';
import {
  countFlowPages,
  isSlideHidden,
  lintTemplate,
  renderDeck,
} from '../src/index';
import { flowArguments } from '../src/extensions/text-flow';

const fonts = [`${__dirname}/fonts`];
const templates = `${__dirname}/pptx-templates`;
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const xmlText = (text: string) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;');
const paragraph = (text: string) =>
  '<a:p><a:r><a:rPr lang="en-US" sz="1100"><a:latin typeface="Liberation Sans"/></a:rPr>' +
  `<a:t>${xmlText(text)}</a:t></a:r><a:endParaRPr lang="en-US" sz="1100"/></a:p>`;

let id = 100;
type BoxOptions = { x?: number; w?: number; h?: number; bodyPr?: string; ph?: string };
/** A text box, 4,000,000 × 1,000,000 EMU: five lines of 11 pt. */
const box = (
  lines: string[],
  { x = 500000, w = 4000000, h = 1000000, bodyPr = '<a:bodyPr/>', ph = '' }: BoxOptions = {},
) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="Box"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="500000"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody>${bodyPr}<a:lstStyle/>${lines.map(paragraph).join('')}</p:txBody></p:sp>`;

/** A group shown at `ext`, its shapes given in the coordinates of `chExt`. */
const group = (ext: [number, number], chExt: [number, number], inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id++}" name="Card"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="${ext[0]}" cy="${ext[1]}"/>` +
  `<a:chOff x="500000" y="500000"/><a:chExt cx="${chExt[0]}" cy="${chExt[1]}"/></a:xfrm></p:grpSpPr>` +
  `${inner}</p:grpSp>`;

const deckOf = async (
  shapes: string,
  edit?: (zip: JSZip) => Promise<void>,
): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(fs.readFileSync(`${templates}/EmptySlide.pptx`));
  const part = 'ppt/slides/slide1.xml';
  const xml = await zip.file(part).async('string');
  zip.file(part, xml.replace('</p:spTree>', () => `${shapes}</p:spTree>`));
  await edit?.(zip);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
};

/** Per slide, per text body in document order: the text of its paragraphs. */
const slidesOf = async (pptx: Buffer): Promise<string[][][]> => {
  const zip = await JSZip.loadAsync(pptx);
  const rels = await zip.file('ppt/_rels/presentation.xml.rels').async('string');
  const presentation = await zip.file('ppt/presentation.xml').async('string');
  const targets = new Map(
    [...rels.matchAll(/Id="([^"]+)"[^>]*Target="([^"]+)"/g)].map((m) => [m[1], m[2]]),
  );
  const ids = [...presentation.matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g)];
  return Promise.all(
    ids.map(async ([, rId]) => {
      const xml = await zip.file(`ppt/${targets.get(rId)}`).async('string');
      return [...xml.matchAll(/<p:txBody>[\s\S]*?<\/p:txBody>/g)].map(([body]) =>
        [...body.matchAll(/<a:p>[\s\S]*?<\/a:p>|<a:p\/>/g)].map(([p]) =>
          [...p.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((t) => t[1]).join(''),
        ),
      );
    }),
  );
};
/** The boxes a test added, without the text the slide has itself. */
const boxesOf = async (pptx: Buffer) =>
  (await slidesOf(pptx)).map((bodies) => bodies.slice(1));

const loop = (list = 'items') => [`{{FOR i IN flow(${list})}}`, '{{i.t}}', '{{END-FOR}}'];
const entries = (n: number) => Array.from({ length: n }, (_, i) => ({ t: `E${i + 1}` }));
const names = (from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, i) => `E${from + i}`);

let warn: jest.SpyInstance;
beforeEach(() => {
  warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
});
afterEach(() => warn.mockRestore());

describe('flowArguments', () => {
  test('nested calls take time in proportion to the text', () => {
    const started = Date.now();
    const calls = flowArguments('flow('.repeat(40000));
    expect(Date.now() - started).toBeLessThan(2000);
    // enough to see that the lists differ, not one per level
    expect(calls.length).toBeLessThan(5);
    expect(calls.reduce((n, c) => n + c.key.length, 0)).toBeLessThan(1e6);
  });

  test('a call inside another one, and calls side by side, are found', () => {
    expect(flowArguments('flow(flow(a))').map((c) => c.key)).toEqual(['flow(a)', 'a']);
    expect(flowArguments('flow(a)+flow(b)').map((c) => c.key)).toEqual(['a', 'b']);
  });

  test('a template of nested calls is refused quickly', async () => {
    const template = await deckOf(box([`{{${'flow('.repeat(40000)}}}`]));
    const started = Date.now();
    await expect(
      renderDeck(template, {}, { fonts, untrustedTemplate: true }),
    ).rejects.toThrow();
    expect(Date.now() - started).toBeLessThan(4000);
  }, 60000);
});

describe('entries without output take no room', () => {
  const hidden = ['{{FOR i IN flow(items)}}', '{{IF i.show}}', '{{i.t}}', '{{END-IF}}', '{{END-FOR}}'];
  const items = entries(30).map((e, i) => ({ ...e, show: i % 10 === 0 }));

  test('hidden entries make no blank slides', async () => {
    const template = await deckOf(box(hidden));
    expect(await countFlowPages(template, 1, { items }, { fonts })).toBe(1);
    expect(await boxesOf(await renderDeck(template, { items }, { fonts }))).toEqual([
      [['E1', 'E11', 'E21']],
    ]);
  });

  test('an entry that renders as a blank line still takes one', async () => {
    const blank = entries(8).map((e, i) => (i === 1 ? { t: '' } : e));
    const slides = await boxesOf(
      await renderDeck(await deckOf(box(loop())), { items: blank }, { fonts }),
    );
    expect(slides).toEqual([[['E1', '', 'E3', 'E4', 'E5']], [['E6', 'E7', 'E8']]]);
  });

  test('a blank line below the loop counts once, not per entry', async () => {
    const slides = await boxesOf(
      await renderDeck(await deckOf(box([...loop(), ''])), { items: entries(6) }, { fonts }),
    );
    expect(slides).toEqual([
      [['E1', 'E2', 'E3', 'E4', '']],
      [['E5', 'E6', '']],
    ]);
  });

  test('thousands of hidden entries are distributed quickly', async () => {
    const many = Array.from({ length: 20000 }, () => ({ t: 'x', show: false }));
    const started = Date.now();
    const template = await deckOf(box(hidden));
    expect(await countFlowPages(template, 1, { items: many }, { fonts })).toBe(1);
    expect(Date.now() - started).toBeLessThan(20000);
  }, 60000);
});

describe('an entry that fits into no box', () => {
  const tooLarge = `BIG ${'word '.repeat(3000)}`;
  const items = entries(12).map((e, i) => (i === 2 ? { t: tooLarge } : e));

  test('is left out alone; the later ones are placed right after', async () => {
    const template = await deckOf(box(loop()));
    expect(await countFlowPages(template, 1, { items }, { fonts })).toBe(3);
    expect(await boxesOf(await renderDeck(template, { items }, { fonts }))).toEqual([
      [['E1', 'E2', 'E4', 'E5', 'E6']],
      [['E7', 'E8', 'E9', 'E10', 'E11']],
      [['E12']],
    ]);
    const messages = warn.mock.calls.map((c) => c.join(' ')).join('\n');
    expect(messages).toMatch(/1 of 12 entries fit into none of .*"Box".*entry 3/);
  });

  test('at the end makes no empty slide; alone it leaves the box empty', async () => {
    const template = await deckOf(box(loop('items, 1')));
    const data = (list: { t: string }[]) => ({ items: list });
    const last = data([{ t: 'E1' }, { t: 'E2' }, { t: tooLarge }]);
    expect(await countFlowPages(template, 1, last, { fonts })).toBe(2);
    const only = data([{ t: tooLarge }]);
    expect(await countFlowPages(template, 1, only, { fonts })).toBe(1);
    expect(await boxesOf(await renderDeck(template, only, { fonts }))).toEqual([[['']]]);
  });

  test('is in flowRest() of every slide; flowOverflow: error names it', async () => {
    const template = await deckOf(
      box(loop()) + box(['{{flowRest(items).map(i => i.t.slice(0, 3)).join("|")}}'], { x: 5000000 }),
    );
    const slides = await boxesOf(await renderDeck(template, { items }, { fonts }));
    expect(slides.map((s) => s[1])).toEqual([
      ['BIG|E7|E8|E9|E10|E11|E12'],
      ['BIG|E12'],
      ['BIG'],
    ]);
    await expect(
      renderDeck(template, { items }, { fonts, flowOverflow: 'error' }),
    ).rejects.toThrow(/1 of 12 entries fit into none/);
  });

  test('is not counted as shown: flowContinue() still lists it', async () => {
    const template = await deckOf(
      box(loop()) + box(['{{flowContinue(items).length}}'], { x: 5000000 }),
    );
    const zip = await renderDeck(template, { items }, { fonts, slides: [1, 1] });
    const slides = await boxesOf(zip);
    expect(slides[slides.length - 1][1]).toEqual(['1']);
  });
});

describe('boxes in a resized group', () => {
  const data = { items: entries(20) };
  const firstBox = async (shapes: string) =>
    (await boxesOf(await renderDeck(await deckOf(shapes), data, { fonts })))[0][0];

  test('are measured at the size they are shown at', async () => {
    const plain = await firstBox(box(loop()));
    expect(plain).toEqual(names(1, 5));
    const inner = box(loop(), { h: 2000000 });
    expect(await firstBox(group([4000000, 1000000], [4000000, 2000000], inner))).toEqual(plain);
  });

  test('nested groups multiply', async () => {
    const inner = group(
      [4000000, 2000000],
      [4000000, 4000000],
      box(loop(), { h: 4000000 }),
    );
    expect(await firstBox(group([4000000, 1000000], [4000000, 2000000], inner))).toEqual(
      names(1, 5),
    );
  });

  test('equal boxes in groups of different size are measured one by one', async () => {
    const items = Array.from({ length: 12 }, () => ({ t: 'some words that need more than one line' }));
    const narrow = group([1500000, 1000000], [4000000, 1000000], box(loop()));
    const wide = group([4000000, 1000000], [4000000, 1000000], box(loop())).replace(
      '<a:off x="500000"',
      '<a:off x="3000000"',
    );
    const template = await deckOf(narrow + wide);
    const [first] = await boxesOf(await renderDeck(template, { items }, { fonts }));
    expect(first.map((b) => b.length)).toEqual([1, 5]);
  });

  test('the width is scaled as well', async () => {
    const wide = { items: Array.from({ length: 9 }, () => ({ t: 'some words that need more than one line' })) };
    const count = async (shapes: string) =>
      countFlowPages(await deckOf(shapes), 1, wide, { fonts });
    const narrow = await count(box(loop(), { w: 1500000 }));
    expect(narrow).toBeGreaterThan(await count(box(loop())));
    expect(await count(group([1500000, 1000000], [4000000, 1000000], box(loop())))).toBe(narrow);
  });
});

describe('text settings inherited from the layout', () => {
  const ph = '<p:ph type="body" idx="77"/>';
  const withLayout = (layoutBodyPr: string, bodyPr = '<a:bodyPr/>') =>
    deckOf(box(loop(), { ph, bodyPr }), async (zip) => {
      const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels').async('string');
      const part = `ppt/slideLayouts/${/slideLayout\d+\.xml/.exec(rels)[0]}`;
      const xml = await zip.file(part).async('string');
      zip.file(
        part,
        xml.replace('</p:spTree>', `${box(['x'], { ph, bodyPr: layoutBodyPr })}</p:spTree>`),
      );
    });
  const render = async (template: Buffer) =>
    renderDeck(template, { items: entries(3) }, { fonts });

  test.each([
    ['vert="vert270"', /vertical text/],
    ['numCol="2"', /text columns/],
    ['wrap="none"', /does not wrap/],
  ])('%s is refused as on the shape itself', async (attribute, message) => {
    await expect(render(await withLayout(`<a:bodyPr ${attribute}/>`))).rejects.toThrow(message);
  });

  test('the shape itself wins over its layout', async () => {
    const template = await withLayout(
      '<a:bodyPr vert="vert270" numCol="2" wrap="none"/>',
      '<a:bodyPr vert="horz" numCol="1" wrap="square"/>',
    );
    expect(await boxesOf(await render(template))).toEqual([[names(1, 3)]]);
  });
});

describe('a list computed in the template', () => {
  test('is measured once for all copies of the slide', async () => {
    const measured = async (list: string) => {
      let calls = 0;
      const items = Array.from({ length: 60 }, (_, i) => ({ t: `E${i + 1}` }));
      const template = await deckOf(
        box([`{{FOR i IN flow(${list})}}`, '{{text(i)}}', '{{END-FOR}}']),
      );
      const text = (i: { t: string }) => {
        calls++;
        return i.t;
      };
      const slides = await boxesOf(
        await renderDeck(template, { items }, { fonts, additionalJsContext: { text } }),
      );
      expect(slides.flat(2)).toEqual(names(1, 60));
      return calls;
    };
    const plain = await measured('items');
    expect(await measured('items.map(i => ({ t: i.t, sub: [i.t] }))')).toBe(plain);
  });

  test('800 entries stay within the evaluation budget', async () => {
    const template = await deckOf(box(loop('items.map(i => ({ t: i.t }))')));
    const slides = await boxesOf(
      await renderDeck(template, { items: entries(800) }, { fonts }),
    );
    expect(slides.flat(2)).toEqual(names(1, 800));
  }, 60000);

  test('entries that differ per copy are measured per copy', async () => {
    // one line on the first slide, three on every other one
    const text = (page: number) => (page > 1 ? 'a\nb\nc' : 'a');
    const template = await deckOf(box(loop('items.map(i => ({ t: text(flowPage) }))')));
    const one = async (flowPage: number) =>
      (
        await boxesOf(
          await renderDeck(
            template,
            { items: entries(12) },
            { fonts, flowPage, additionalJsContext: { text } },
          ),
        )
      )[0][0].length;
    expect(await one(0)).toBe(5);
    expect(await one(1)).toBe(1);
  });

  test('flowRest() of a computed list in a variable finds its own list', async () => {
    const template = await deckOf(
      box(['{{EXEC a = items.map(i => ({ t: i.t }))}}{{EXEC b = other.map(i => ({ t: i.t }))}}']) +
        box(loop('a')) +
        box(loop('b'), { x: 5000000 }) +
        box(['{{flowRest(b).length}}'], { x: 5000000 }),
    );
    const slides = await boxesOf(
      await renderDeck(template, { items: entries(7), other: entries(8) }, { fonts }),
    );
    expect(slides.map((s) => s[s.length - 1])).toEqual([['3'], ['0']]);
  });
});

test('HIDE-SLIDE works with Strict OOXML relationships', async () => {
  const zip = await JSZip.loadAsync(fs.readFileSync(`${templates}/threeSlidePres.pptx`));
  const part = 'ppt/notesSlides/notesSlide2.xml';
  const xml = await zip.file(part).async('string');
  zip.file(part, xml.replace('</p:spTree>', `${box(['{{HIDE-SLIDE}}'])}</p:spTree>`));
  for (const name of Object.keys(zip.files).filter((n) => n.endsWith('.rels'))) {
    const rels = await zip.file(name).async('string');
    zip.file(name, rels.split(REL).join('http://purl.oclc.org/ooxml/officeDocument/relationships'));
  }
  const template = await zip.generateAsync({ type: 'nodebuffer' });
  expect(await isSlideHidden(template, 2, {})).toBe(true);
  expect(await isSlideHidden(template, 1, {})).toBe(false);
  const text = JSON.stringify(await slidesOf(await renderDeck(template, {})));
  expect(text).toContain('Slide 1');
  expect(text).not.toContain('Slide 2');
});

describe('the linter knows where flow() works', () => {
  const table = (cells: string[]) =>
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    '<p:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="1000000"/></p:xfrm>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
    '<a:tblGrid><a:gridCol w="5000000"/></a:tblGrid>' +
    cells
      .map(
        (c) =>
          `<a:tr h="370840"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paragraph(c)}</a:txBody><a:tcPr/></a:tc></a:tr>`,
      )
      .join('') +
    '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
  const data = { items: entries(2), other: entries(1), perBox: 2 };
  const check = async (shapes: string) => {
    const template = await deckOf(shapes);
    const { issues } = await lintTemplate(template, { data });
    const failure = await renderDeck(template, data, { fonts }).then(
      () => undefined,
      (error: Error) => error.message,
    );
    return { issues, failure };
  };

  test.each([
    ['inline loop', box(['{{FOR i IN flow(items)}}{{i.t}}, {{END-FOR}}']), 'unsupported-location'],
    ['inserted', box(['{{flow(items).length}}']), 'unsupported-location'],
    ['in a table', table(['{{FOR i IN flow(items)}}', '{{i.t}}', '{{END-FOR}}']), 'unsupported-location'],
    ['two lists in a box', box([...loop(), ...loop('other')]), 'unsupported-location'],
    ['options in place of the number', box(loop('items, { measure: false }')), 'syntax'],
    ['a number below 1', box(loop('items, 0')), 'syntax'],
  ])('%s: an error, as in renderDeck', async (_name, shapes, rule) => {
    const { issues, failure } = await check(shapes);
    expect(failure).toMatch(/flow\(/);
    expect(issues).toEqual([expect.objectContaining({ severity: 'error', rule })]);
    expect(issues[0].tag).toContain('flow(');
  });

  test.each([
    ['plain', box(loop())],
    ['a number from the data', box(loop('items, perBox'))],
    ['a number written as 2.0', box(loop('items, 2.0'))],
    ['counted only', box(loop('items, 1, { measure: false }'))],
    ['an IF around the list', box(['{{IF items.length}}{{FOR i IN flow( items )}}', '{{i.t}}', '{{END-FOR}}{{END-IF}}'])],
    ['two lists in two boxes', box(loop()) + box(loop('other'), { x: 5000000 })],
    ['flowRest() inline', box(loop()) + box(['{{flowRest(items).length}} more'], { x: 5000000 })],
    ['flowRest() in a table', box(loop()) + table(['{{flowRest(items).length}} more'])],
  ])('%s: no issue', async (_name, shapes) => {
    expect(await check(shapes)).toEqual({ issues: [], failure: undefined });
  });

  test('flow of the data itself works in a table', async () => {
    const template = await deckOf(table(['{{flow(items)}}']));
    const own = { items: [1, 2], flow: (list: number[]) => list.length };
    expect((await lintTemplate(template, { data: own })).issues).toEqual([]);
    expect(await renderDeck(template, own, { fonts })).toBeDefined();
  });
});

import fs from 'fs';
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import {
  countFlowPages,
  renderDeck,
  RenderTemplateOptions,
  TemplateData,
} from '../src/index';
import { TemplateRenderer } from '../src/extensions/template-logic/renderer';
import { checkPptxInvariants } from './helpers/pptx-invariants';

/*
 * Template logic on real slides: EXEC in tables, errorHandler, paragraphs
 * around HTML, and what a deck may write to its slides.
 */

const SLIDE = 'ppt/slides/slide1.xml';
const XFRM = '<a:off x="0" y="0"/><a:ext cx="5000000" cy="3000000"/>';

const paragraph = (text: string) =>
  `<a:p><a:r><a:rPr lang="en-US"/><a:t>${text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')}</a:t></a:r></a:p>`;

const shape = (paragraphs: string[], xfrm = `<a:xfrm>${XFRM}</a:xfrm>`) =>
  '<p:sp><p:nvSpPr><p:cNvPr id="10" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  `<p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs.map(paragraph).join('')}</p:txBody></p:sp>`;

const table = (rows: string[][]) =>
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="20" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
  `<p:xfrm>${XFRM}</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
  `<a:tbl><a:tblPr/><a:tblGrid>${rows[0].map(() => '<a:gridCol w="1000000"/>').join('')}</a:tblGrid>` +
  rows
    .map(
      (cells) =>
        `<a:tr h="300000">${cells
          .map(
            (text) =>
              `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paragraph(text)}</a:txBody><a:tcPr/></a:tc>`,
          )
          .join('')}</a:tr>`,
    )
    .join('') +
  '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';

/** TextReplace.pptx with only `shapes` on its first slide. */
const deck = async (shapes: string): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(
    fs.readFileSync(`${__dirname}/pptx-templates/TextReplace.pptx`),
  );
  const xml = await zip.file(SLIDE).async('string');
  zip.file(
    SLIDE,
    xml.replace(
      /(<\/p:grpSpPr>|<p:grpSpPr\/>)[\s\S]*<\/p:spTree>/,
      (_, start: string) => `${start}${shapes}</p:spTree>`,
    ),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
};

/** The XML of the rendered slide. */
const render = async (
  shapes: string,
  data: TemplateData = {},
  options: RenderTemplateOptions = {},
): Promise<string> => {
  const pptx = await renderDeck(await deck(shapes), data, {
    ...options,
    slides: [1],
  });
  const zip = await JSZip.loadAsync(pptx);
  expect((await checkPptxInvariants(pptx)).errors).toEqual([]);
  const [slide] = Object.keys(zip.files).filter((name) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(name),
  );
  return zip.file(slide).async('string');
};

const texts = (xml: string): string[] =>
  (xml.match(/<a:p>[\s\S]*?<\/a:p>|<a:p\/>/g) ?? []).map((p) =>
    [...p.matchAll(/<a:t>([^<]*)/g)].map((t) => t[1]).join(''),
  );

const rowTexts = (xml: string): string[] =>
  (xml.match(/<a:tr [\s\S]*?<\/a:tr>/g) ?? []).map((row) =>
    texts(row).join('|'),
  );

describe('EXEC on the row level of a table', () => {
  const rows = [
    { name: 'A', price: 1 },
    { name: 'B', price: 2 },
  ];

  test('runs in a control row, which is dropped', async () => {
    const xml = await render(
      table([
        ['{{EXEC total = 0}}', ''],
        ['{{FOR r IN rows}}{{! total = total + r.price}}', ''],
        ['{{r.name}}', '{{r.price}}'],
        ['{{END-FOR}}', ''],
        ['Total', '{{total}}'],
      ]),
      { rows },
    );
    expect(rowTexts(xml)).toEqual(['A|1', 'B|2', 'Total|3']);
  });

  test('sets what a FOR after it in the same row reads', async () => {
    const xml = await render(
      table([
        [
          '{{EXEC big = rows.filter(r => r.price > 1)}}{{FOR r IN big}}{{r.name}}',
          '{{r.price}}{{END-FOR}}',
        ],
      ]),
      { rows },
    );
    expect(rowTexts(xml)).toEqual(['B|2']);
  });

  test('runs once behind END-FOR, and in its cell elsewhere', async () => {
    const xml = await render(
      table([
        ['{{EXEC n = 0; ends = 0}}', ''],
        [
          '{{FOR r IN rows}}{{! n = n + 1}}{{n}}',
          '{{r.name}}{{END-FOR}}{{! ends = ends + 1}}',
        ],
        ['{{n}}', '{{ends}}'],
      ]),
      { rows },
    );
    expect(rowTexts(xml)).toEqual(['1|A', '2|B', '2|1']);
  });

  test('stays inside a block of its cell', async () => {
    const xml = await render(
      table([
        ['{{IF no}}{{EXEC x = 1}}{{END-IF}}', ''],
        ['{{x}}', '{{IF no}}{{EXEC x = 2}}{{END-IF}}-'],
      ]),
      { no: false, x: 0 },
    );
    expect(rowTexts(xml)).toEqual(['0|-']);
  });
});

describe('errorHandler', () => {
  const bad = '<p><a href="ftp://x/y">x</a></p>';
  const handler = () => jest.fn(() => '#ERR');

  test('gets errors of the HTML conversion and names the tag', async () => {
    const errorHandler = handler();
    const xml = await render(
      shape(['A', '{{HTML h}}', 'B']),
      { h: bad },
      { errorHandler },
    );
    expect(texts(xml)).toEqual(['A', '#ERR', 'B']);
    expect(errorHandler).toHaveBeenCalledTimes(1);
    await expect(render(shape(['{{HTML h}}']), { h: bad })).rejects.toThrow(
      /\{\{HTML h\}\}: .*scheme "ftp"/,
    );
  });

  test('failFast: false collects them', async () => {
    await expect(
      render(
        shape(['{{HTML h}}', '{{nope()}}']),
        { h: bad },
        { failFast: false },
      ),
    ).rejects.toThrow(/2 error\(s\)[\s\S]*HTML h[\s\S]*nope/);
  });

  test('its return value is the text, or the link, of a failed LINK', async () => {
    const errorHandler = handler();
    const box = shape(['A {{LINK url}} B']);
    const xml = await render(box, { url: 'ftp://x/y' }, { errorHandler });
    expect(texts(xml)).toEqual(['A #ERR B']);
    expect(errorHandler).toHaveBeenCalledTimes(1);
    const linked = await render(
      box,
      { url: 'ftp://x/y' },
      { errorHandler: () => ({ url: 'https://x.org', label: 'home' }) },
    );
    expect(texts(linked)).toEqual(['A home B']);
    expect(linked).toContain('<a:hlinkClick');
  });

  test('gets a picture that cannot be placed', async () => {
    const errorHandler = handler();
    const photo = fs.readFileSync(`${__dirname}/media/test.png`);
    const xml = await render(
      shape(['Text {{IMAGE photo}}'], ''),
      { photo },
      { errorHandler },
    );
    expect(texts(xml)).toEqual(['Text ']);
    expect(xml).not.toContain('<p:pic>');
    expect(errorHandler).toHaveBeenCalledWith(
      expect.objectContaining({
        message: expect.stringMatching(/position and size/),
      }),
      '{{IMAGE photo}}',
    );
  });

  test('gets a value that has no text', async () => {
    const xml = await render(
      shape(['{{value}}!']),
      { value: Object.create(null) },
      { errorHandler: handler() },
    );
    expect(texts(xml)).toEqual(['#ERR!']);
  });
});

test('HTML at the start or end of a paragraph leaves no empty one', async () => {
  const data = { h: '<p>one</p>' };
  expect(texts(await render(shape(['{{HTML h}} tail']), data))).toEqual([
    'one',
    ' tail',
  ]);
  expect(texts(await render(shape(['head {{HTML h}}']), data))).toEqual([
    'head ',
    'one',
  ]);
  // an empty paragraph of the template stays
  expect(texts(await render(shape(['', '{{HTML h}}']), data))).toEqual([
    '',
    'one',
  ]);
});

describe('what a deck writes counts against evaluationOutput', () => {
  const limits = { evaluationOutput: 100_000 };
  const list = Array.from({ length: 200 }, (_, i) => i);

  test.each([
    ['a stored text', '{{s}}'],
    ['the label of a link', "{{LINK ({ url: 'https://x.org', label: s })}}"],
    ['HTML', '{{HTML s}}'],
    ['static text', 'a'.repeat(1000)],
  ])('%s repeated in a loop', async (_, content) => {
    const box = shape([
      "{{EXEC s = 'a'.repeat(1000)}}",
      `{{FOR i IN list}}${content}{{END-FOR}}`,
    ]);
    await expect(render(box, { list }, { limits })).rejects.toThrow(
      /evaluationOutput/,
    );
    expect(await render(box, { list: [1, 2] }, { limits })).toContain('aaa');
  });

  test('empty paragraphs and table rows repeated in a loop', async () => {
    const many = Array.from({ length: 10_000 }, (_, i) => i);
    for (const shapes of [
      shape(['{{FOR i IN many}}', '', '{{END-FOR}}']),
      table([['{{FOR i IN many}}', ''], ['.', ''], ['{{END-FOR}}', '']]),
    ]) {
      await expect(render(shapes, { many }, { limits })).rejects.toThrow(
        /evaluationOutput/,
      );
    }
  });

  test('a list that contains itself many times', async () => {
    const nested = `{{EXEC a = [1, 1]${'; a = [a, a]'.repeat(17)}}}`;
    for (const tag of [
      '{{a}}',
      '{{HTML a}}',
      '{{LINK ({ url: a })}}',
      "{{LINK ({ url: 'https://x.org', label: a })}}",
    ]) {
      await expect(
        render(shape([nested, tag]), {}, { limits }),
      ).rejects.toThrow(/evaluationOutput/);
    }
  });

  test('text outside of loops and text already paid for are free', async () => {
    const xml = await render(
      shape(['a'.repeat(200), "{{'z'.repeat(50)}}{{['yy', 'yy']}}"]),
      {},
      { limits: { evaluationOutput: 60 } },
    );
    expect(texts(xml)).toEqual(['a'.repeat(200), 'z'.repeat(50) + 'yy, yy']);
  });

  test('a large deck stays within the default limits', async () => {
    const rows = Array.from({ length: 5_000 }, (_, i) => ({
      name: `Row ${i}`,
      price: i,
    }));
    const xml = await render(
      table([
        [
          '{{FOR r IN rows}}{{r.name}}',
          '{{r.price.toFixed(2)}} EUR',
          'static text{{END-FOR}}',
        ],
      ]),
      { rows },
    );
    expect(rowTexts(xml)).toHaveLength(5_000);
  });
});

describe('flow() before the budget applies', () => {
  test('nested flow() calls fail at the second list, with a short message', async () => {
    const tag = `{{${'flow('.repeat(1500)}`;
    const error = await render(shape([`${tag}}}`])).catch((e: Error) => e);
    expect(String(error)).toMatch(/different lists/);
    expect(String(error).length).toBeLessThan(500);
  });

  test('a tag that is too long is refused', async () => {
    const start = Date.now();
    const error = await render(
      shape([`{{${'flow('.repeat(6000)}}}`]),
    ).catch((e: Error) => e);
    expect(String(error)).toMatch(/more than 10000 characters/i);
    expect(String(error).length).toBeLessThan(500);
    expect(Date.now() - start).toBeLessThan(3000);
  });

  test('equal boxes in groups of another scale are measured apart', async () => {
    const box = (id: number, geometry: string) =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="1500000"/></a:xfrm>' +
      `<a:prstGeom prst="${geometry}"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>` +
      ['{{FOR i IN flow(list)}}', '{{i}}', '{{END-FOR}}']
        .map(paragraph)
        .join('') +
      '</p:txBody></p:sp>';
    const group = (id: number, x: number, width: number, content: string) =>
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="${width}" cy="1500000"/>` +
      '<a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="1500000"/></a:xfrm></p:grpSpPr>' +
      `${content}</p:grpSp>`;
    const list = Array.from({ length: 40 }, () => 'word '.repeat(12).trim());
    const pages = async (geometry: string) =>
      countFlowPages(
        await deck(
          group(30, 0, 4000000, box(31, 'rect')) +
            group(40, 5000000, 1000000, box(41, geometry)),
        ),
        1,
        { list },
      );
    // another geometry never shares a measurement
    expect(await pages('rect')).toBe(await pages('ellipse'));
  });
});

describe('a tag split between its braces in indented XML', () => {
  const split = (xml: string) =>
    xml.replace(
      /<a:r>(.*?)<a:t>(.*?)\{\{(.*?)<\/a:t><\/a:r>/g,
      '\n  <a:r>$1<a:t>$2{</a:t></a:r>\n  <a:r>$1<a:t>{$3</a:t></a:r>\n',
    );

  test('is rendered in a text box and in a table', async () => {
    const xml = await render(
      split(shape(['Total {{sum}} EUR']) + table([['Cell {{sum}}']])),
      { sum: 42 },
    );
    expect(texts(xml)).toEqual(['Total 42 EUR', 'Cell 42']);
  });
});

describe('IMAGE in a resized group', () => {
  const photo = fs.readFileSync(`${__dirname}/media/test.png`);
  const ratio = photo.readUInt32BE(16) / photo.readUInt32BE(20);
  const group = (cx: number, cy: number, content: string) =>
    '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="30" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/>` +
    '<a:chOff x="0" y="0"/><a:chExt cx="5000000" cy="3000000"/></a:xfrm></p:grpSpPr>' +
    `${content}</p:grpSp>`;
  /** Size of the pictures as shown, in EMU. */
  const shown = async (tag: string, cx: number, cy: number) => {
    const xml = await render(group(cx, cy, shape([tag])), { photo });
    const sizes = [
      ...xml.matchAll(/<p:pic>.*?<a:ext cx="(\d+)" cy="(\d+)"\/>/gs),
    ].map(([, w, h]) => [
      (Number(w) * cx) / 5_000_000,
      (Number(h) * cy) / 3_000_000,
    ]);
    return { xml, sizes };
  };

  test('keeps its aspect ratio and stays inside the box', async () => {
    const { sizes } = await shown(
      '{{FOR i IN [1, 2]}}{{IMAGE photo}}{{END-FOR}}',
      5_000_000,
      7_500_000,
    );
    expect(sizes).toHaveLength(2);
    for (const [cx, cy] of sizes) {
      expect(cx / cy).toBeCloseTo(ratio, 3);
      expect(cx).toBeLessThanOrEqual(2_500_001);
      expect(cy).toBeLessThanOrEqual(7_500_001);
    }
  });

  test('has the size and corner radius given in cm', async () => {
    const { xml, sizes } = await shown(
      '{{IMAGE ({ data: photo, width: 4, height: 2, cornerRadius: 0.5 })}}',
      10_000_000,
      6_000_000,
    );
    expect(sizes).toEqual([[4 * 360_000, 2 * 360_000]]);
    // 0.5 cm of the shorter side, 2 cm
    expect(xml).toContain('fmla="val 25000"');
  });
});

test('LINK checks the text it writes', async () => {
  const url =
    "(a => ({ toString: () => a.pop() }))(['file://srv/share', 'https://ok.example/'])";
  const pptx = await renderDeck(
    await deck(shape([`{{LINK ({ url: ${url}, label: 'x' })}}`])),
    {},
    { slides: [1], untrustedTemplate: true },
  );
  const zip = await JSZip.loadAsync(pptx);
  const [rels] = Object.keys(zip.files).filter((name) =>
    /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/.test(name),
  );
  const xml = await zip.file(rels).async('string');
  expect(xml).toContain('Target="https://ok.example/"');
  expect(xml).not.toContain('file:');
});

describe('flow() in an alias', () => {
  const alias = '{{ALIAS batch FOR s IN flow(list, 2, { measure: false })}}';
  const list = ['a', 'b', 'c'];

  test.each([
    ['in the same text box', shape([alias, '{{*batch}}', '{{s}}', '{{END-FOR}}'])],
    [
      'in another text box',
      shape([alias]) + shape(['{{*batch}}', '{{s}}', '{{END-FOR}}']),
    ],
  ])('defined %s', async (_, shapes) => {
    const input = await deck(shapes);
    expect(await countFlowPages(input, 1, { list })).toBe(2);
    const xml = await render(shapes, { list }, { flowPage: 1 });
    expect(texts(xml).filter(Boolean)).toEqual(['c']);
  });

  test('is refused beside other text, as when written out', async () => {
    await expect(
      render(shape([alias]) + shape(['x {{*batch}}{{s}}{{END-FOR}}']), { list }),
    ).rejects.toThrow(/into paragraphs of their own/);
  });
});

describe('a paragraph with very many runs', () => {
  const run = (text: string) => `<a:r><a:t>${text}</a:t></a:r>`;

  test('does not overflow the call stack, nor does a value with many lines', async () => {
    const xml = await render(
      shape(['MANY']).replace(
        /<a:r>.*?<\/a:r>/,
        () => run('{{v}}') + run('Q').repeat(130_000),
      ) + shape(['{{lines}}']),
      { v: 'MARK', lines: '\n'.repeat(130_000) },
    );
    expect(xml).toContain('<a:t>MARK</a:t>');
    expect(xml.split('<a:t>Q</a:t>')).toHaveLength(130_001);
    expect(xml.split('<a:br')).toHaveLength(130_001);
  }, 60_000);

  test('finds the run of a text without starting over', () => {
    const count = 2000;
    const doc = new DOMParser().parseFromString(
      `<a:p xmlns:a="a">${run('Q').repeat(count)}</a:p>`,
      'text/xml',
    );
    let reads = 0;
    const runs = new Proxy(Array.from(doc.getElementsByTagName('a:r')), {
      get: (target, key) => {
        reads++;
        return Reflect.get(target, key);
      },
    });
    const renderer = new TemplateRenderer(
      {},
      {},
      { nextRelId: () => 'rId1' },
    ) as unknown as { tokenizeRuns(runs: unknown): unknown[] };
    expect(renderer.tokenizeRuns(runs)).toHaveLength(count);
    expect(reads).toBeLessThan(20 * count);
  });
});

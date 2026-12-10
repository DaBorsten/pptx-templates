import Automizer, {
  countFlowPages,
  lintTemplate,
  renderDeck,
  modify,
  RenderTemplateOptions,
  templateDataSkeleton,
} from '../src/index';
import { FontRegistry } from '../src/extensions/text-flow/fonts';
import { flowArguments } from '../src/extensions/text-flow';
import { expectXml } from './helpers/expect-xml';
import JSZip from 'jszip';
import fs from 'fs';
import os from 'os';
import path from 'path';

// removeExistingSlides keeps the template's slide1.xml: the new slide is #2
const SLIDE = 'ppt/slides/slide2.xml';
const fonts = [`${__dirname}/fonts`];
const lorem =
  'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat. ';
const lengths = [
  60, 140, 30, 200, 90, 45, 170, 110, 20, 130, 75, 190, 55, 100, 160, 40, 120,
  80, 150, 35, 180, 65, 95, 140, 50, 110, 85, 170,
];
const entries = (count: number) =>
  lengths.slice(0, count).map((n, i) => ({
    title: `${i + 1}. Entry`,
    text: lorem.repeat(2).slice(0, n).trim(),
  }));

type Box = { name: string; x: number; w?: number; before?: string[] };

/** The loop as PowerPoint stores it: one paragraph per line. */
const loop = (list = 'items') => [
  `{{FOR item IN flow(${list})}}`,
  '{{item.title}}',
  '{{item.text}}',
  '{{END-FOR}}',
];

/**
 * One slide with text boxes of 11 pt Liberation Sans, 6.2" high, that all
 * contain the same flow() loop, and optional extra text boxes.
 */
const render = async (
  file: string,
  boxes: Box[],
  data: Record<string, unknown>,
  options: RenderTemplateOptions = {},
  /** Other text boxes; `after`: later in the z-order than the flow boxes. */
  extra: { name: string; y: number; text: string[]; after?: boolean }[] = [],
  body = loop,
) => {
  const automizer = new Automizer({
    templateDir: `${__dirname}/pptx-templates`,
    outputDir: `${__dirname}/pptx-output`,
    removeExistingSlides: true,
    verbosity: 0,
  });
  return automizer
    .loadRoot('EmptySlide.pptx')
    .load('EmptySlide.pptx', 'empty')
    .addSlide('empty', 1, (slide) => {
      slide.generate((s) => {
        const text = (lines: string[]) =>
          lines.map((t) => ({
            text: t,
            options: { breakLine: true, bold: t === '{{item.title}}' },
          }));
        const addExtra = (after: boolean) =>
          extra
            .filter((e) => !!e.after === after)
            .forEach((e) =>
              s.addText(text(e.text), {
                x: 0.5,
                y: e.y,
                w: 12,
                h: 0.3,
                fontSize: 8,
                fontFace: 'Liberation Sans',
                objectName: e.name,
              }),
            );
        addExtra(false);
        boxes.forEach((b) =>
          s.addText(text([...(b.before ?? []), ...body()]), {
            x: b.x,
            y: 1,
            w: b.w ?? 3.95,
            h: 6.2,
            fontSize: 11,
            fontFace: 'Liberation Sans',
            valign: 'top',
            paraSpaceAfter: 4,
            objectName: b.name,
          }),
        );
        addExtra(true);
      });
      slide.modify(modify.renderTemplate(data, { fonts, ...options }));
    })
    .write(file);
};

/**
 * Entry numbers per flow box, boxes from left to right. generate() names
 * shapes itself, so the boxes are told apart by position (all at y = 1").
 */
const columnsOf = async (file: string): Promise<string[][]> => {
  const xml = (await expectXml(file, SLIDE)).raw();
  return [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)]
    .map((m) => m[0])
    .filter((sp) => sp.includes('y="914400"'))
    .map((sp) => ({
      x: Number(/<a:off x="(\d+)"/.exec(sp)[1]),
      entries: [...sp.matchAll(/<a:t>(\d+)\. Entry<\/a:t>/g)].map((t) => t[1]),
    }))
    .sort((a, b) => a.x - b.x)
    .map((c) => c.entries);
};

/** The text of slide XML: the content of all a:t, runs joined. */
const textOf = (xml: string): string =>
  [...xml.matchAll(/<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g)]
    .map((m) => m[1])
    .join('');

/** The text of the slide, runs joined. */
const slideText = async (file: string): Promise<string> =>
  textOf((await expectXml(file, SLIDE)).raw());

const range = (from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, i) => String(from + i));

// Created right to left: flow() follows the position, not the z-order
const columns: Box[] = [
  { name: 'Right', x: 8.86 },
  { name: 'Middle', x: 4.68 },
  { name: 'Left', x: 0.5 },
];

test('flow() fills text boxes column by column, never splitting an entry', async () => {
  await render('text-flow-columns.pptx', columns, { items: entries(24) });

  // Verified against LibreOffice: each column is full, the next entry
  // would not fit any more (see docs/text-flow.md)
  expect(await columnsOf('text-flow-columns.pptx')).toEqual([
    range(1, 8),
    range(9, 16),
    range(17, 24),
  ]);
});

test('flow() leaves later boxes empty when the entries fit before', async () => {
  await render('text-flow-few.pptx', columns, { items: entries(5) });

  expect(await columnsOf('text-flow-few.pptx')).toEqual([range(1, 5), [], []]);
});

test('flow() measures the text around the loop and the width of each box', async () => {
  await render(
    'text-flow-layout.pptx',
    [
      // a narrow first column with a heading above the loop
      { name: 'Left', x: 0.5, w: 2.5, before: ['Heading', 'Second line'] },
      { name: 'Middle', x: 3.2, w: 4.8 },
      { name: 'Right', x: 8.2, w: 4.6 },
    ],
    { items: entries(24) },
  );

  const [left, middle, right] = await columnsOf('text-flow-layout.pptx');
  expect(left.length).toBeLessThan(8);
  expect(middle.length).toBeGreaterThan(8);
  // in order, nothing lost, nothing twice
  expect([...left, ...middle, ...right]).toEqual(range(1, 24));
});

test('flowRest() returns the entries that do not fit; flowOverflow: error throws', async () => {
  const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
  await render('text-flow-rest.pptx', columns, { items: entries(28) }, {}, [
    {
      name: 'Rest',
      y: 0.2,
      text: ['Rest: {{flowRest(items).map(i => i.title).join(", ")}}'],
    },
  ]);
  warn.mockRestore();

  expect((await columnsOf('text-flow-rest.pptx'))[2]).toEqual(range(17, 24));
  expect(await slideText('text-flow-rest.pptx')).toContain(
    'Rest: 25. Entry, 26. Entry, 27. Entry, 28. Entry',
  );

  await expect(
    render(
      'text-flow-error.pptx',
      columns,
      { items: entries(28) },
      {
        flowOverflow: 'error',
      },
    ),
  ).rejects.toThrow(/4 of 28 entries do not fit/);
});

test('flow() measures without repeating EXEC side effects', async () => {
  await render(
    'text-flow-exec.pptx',
    columns,
    { items: entries(24) },
    {},
    [
      { name: 'Init', y: 0.1, text: ['{{EXEC count = 0}}'] },
      { name: 'Total', y: 7.3, text: ['Total: {{count}}'], after: true },
    ],
    () => [
      '{{FOR item IN flow(items)}}',
      '{{item.title}}{{! count = count + 1}}',
      '{{item.text}}',
      '{{END-FOR}}',
    ],
  );
  expect(await slideText('text-flow-exec.pptx')).toContain('Total: 24');
});

test('flow() needs the loop around whole paragraphs', async () => {
  await expect(
    render(
      'text-flow-inline.pptx',
      columns,
      { items: entries(3) },
      {},
      [],
      () => ['{{FOR item IN flow(items)}}{{item.title}}, {{END-FOR}}'],
    ),
  ).rejects.toThrow(/paragraphs of their own/);
});

test('flow() with an empty list leaves the boxes empty', async () => {
  await render('text-flow-empty.pptx', columns, { items: [] });
  expect(await columnsOf('text-flow-empty.pptx')).toEqual([[], [], []]);
});

test('fonts: metric aliases and a warning for missing fonts', () => {
  const registry = new FontRegistry(fonts, false);
  // Arial is measured with its metric twin Liberation Sans
  expect(registry.face('Arial').info.families).toContain('liberation sans');
  expect(registry.face('Arial', true).info.bold).toBe(true);

  const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
  expect(registry.face('No Such Font').info.families).toContain(
    'liberation sans',
  );
  expect(warn).toHaveBeenCalledWith(
    expect.anything(),
    expect.stringContaining('"No Such Font" not found'),
  );
  warn.mockRestore();
});

/** A minimal TrueType file: one glyph, the given names, weight and width. */
const syntheticFont = (o: {
  legacy: string;
  typographic?: string;
  weight?: number;
  width?: number;
  advance?: number;
  hMetrics?: number;
}): Buffer => {
  const names: [number, string][] = [[1, o.legacy]];
  if (o.typographic) names.push([16, o.typographic]);
  const strings = names.map(([, n]) => Buffer.from(n, 'latin1'));
  const name = Buffer.alloc(6 + names.length * 12);
  name.writeUInt16BE(names.length, 2);
  name.writeUInt16BE(name.length, 4);
  let at = 0;
  names.forEach(([id], i) => {
    const r = 6 + i * 12;
    name.writeUInt16BE(1, r); // Macintosh, latin1
    name.writeUInt16BE(id, r + 6);
    name.writeUInt16BE(strings[i].length, r + 8);
    name.writeUInt16BE(at, r + 10);
    at += strings[i].length;
  });
  const os2 = Buffer.alloc(78);
  os2.writeUInt16BE(o.weight ?? 400, 4);
  os2.writeUInt16BE(o.width ?? 5, 6);
  os2.writeUInt16BE(0x40, 62); // regular
  const head = Buffer.alloc(54);
  head.writeUInt16BE(1000, 18);
  const hhea = Buffer.alloc(36);
  hhea.writeUInt16BE(o.hMetrics ?? 1, 34);
  const maxp = Buffer.alloc(6);
  maxp.writeUInt16BE(1, 4);
  const hmtx = Buffer.alloc(4);
  hmtx.writeUInt16BE(o.advance ?? 500, 0);
  const tables: [string, Buffer][] = [
    ['OS/2', os2],
    ['cmap', Buffer.alloc(4)],
    ['head', head],
    ['hhea', hhea],
    ['hmtx', hmtx],
    ['maxp', maxp],
    ['name', Buffer.concat([name, ...strings])],
  ];
  const dir = Buffer.alloc(12 + tables.length * 16);
  dir.writeUInt32BE(0x00010000, 0);
  dir.writeUInt16BE(tables.length, 4);
  let offset = dir.length;
  tables.forEach(([t, data], i) => {
    dir.write(t, 12 + i * 16, 'latin1');
    dir.writeUInt32BE(offset, 12 + i * 16 + 8);
    dir.writeUInt32BE(data.length, 12 + i * 16 + 12);
    offset += data.length;
  });
  return Buffer.concat([dir, ...tables.map(([, d]) => d)]);
};

test('fonts: "Arial" is not measured with Arial Narrow', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-fonts-'));
  try {
    // sorted first, as ARIALN.TTF before ARIAL.TTF would not be
    fs.writeFileSync(
      path.join(dir, 'a-narrow.ttf'),
      syntheticFont({ legacy: 'Arial Narrow', typographic: 'Arial', width: 3 }),
    );
    fs.writeFileSync(
      path.join(dir, 'b-black.ttf'),
      syntheticFont({ legacy: 'Arial Black', typographic: 'Arial', weight: 900 }),
    );
    fs.writeFileSync(path.join(dir, 'c-arial.ttf'), syntheticFont({ legacy: 'Arial' }));
    const registry = new FontRegistry([dir], false);
    expect(registry.face('Arial').info.file).toBe(path.join(dir, 'c-arial.ttf'));
    expect(registry.face('Arial Narrow').info.file).toBe(
      path.join(dir, 'a-narrow.ttf'),
    );
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('fonts: a broken font file names the file instead of crashing', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-fonts-'));
  try {
    // numberOfHMetrics = 0 read hmtx at offset -4
    fs.writeFileSync(
      path.join(dir, 'zero.ttf'),
      syntheticFont({ legacy: 'Zero', hMetrics: 0, advance: 600 }),
    );
    // a table that claims 4 GB must not be allocated
    const huge = syntheticFont({ legacy: 'Huge' });
    huge.writeUInt32BE(0xfffffff0, 12 + 6 * 16 + 12); // length of 'name'
    fs.writeFileSync(path.join(dir, 'huge.ttf'), huge);
    // no hmtx table at all: FontFace.load throws
    const broken = syntheticFont({ legacy: 'Broken' });
    broken.write('xxxx', 12 + 4 * 16, 'latin1');
    fs.writeFileSync(path.join(dir, 'broken.ttf'), broken);

    const registry = new FontRegistry([dir], false);
    expect(registry.face('Zero').advance(65)).toBeCloseTo(0.6);
    expect(registry.face('Huge').info.families).toEqual(['huge']);
    expect(() => registry.face('Broken')).toThrow(
      `cannot read font ${path.join(dir, 'broken.ttf')}: font has no hmtx table`,
    );
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('fonts as bytes measure like the same files', () => {
  const file = `${__dirname}/fonts/LiberationSans-Regular.ttf`;
  const bytes = fs.readFileSync(file);
  const fromFile = new FontRegistry([file], false).face('Arial');
  // Uint8Array view and ArrayBuffer, as a browser has them
  const view = new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const copy = view.slice().buffer;
  for (const data of [view, copy]) {
    const face = new FontRegistry([{ name: 'Sans.ttf', data }], false).face(
      'Arial',
    );
    expect(face.info.file).toBe('Sans.ttf');
    expect(face.info.families).toEqual(fromFile.info.families);
    for (const char of 'AWmi .,ü€') {
      expect(face.advance(char.codePointAt(0))).toBe(
        fromFile.advance(char.codePointAt(0)),
      );
    }
  }
  // bytes and paths mix, in the order given
  const bold = `${__dirname}/fonts/LiberationSans-Bold.ttf`;
  const mixed = new FontRegistry([{ name: 'Regular', data: view }, bold], false);
  expect(mixed.face('Liberation Sans').info.file).toBe('Regular');
  expect(mixed.face('Liberation Sans', true).info.file).toBe(bold);
  // the same name with other bytes is another font
  const other = syntheticFont({ legacy: 'Arial' });
  expect(
    new FontRegistry([{ name: 'Sans.ttf', data: other }], false).face('Arial')
      .info.families,
  ).toEqual(['arial']);
});

test('fonts as bytes that are no font name the font', () => {
  const registry = new FontRegistry(
    [{ name: 'notes.txt', data: new TextEncoder().encode('no font') }],
    false,
  );
  expect(() => registry.face('Arial')).toThrow(
    'flow(): font "notes.txt" is not a font file',
  );
});

test('renderTemplate: fonts as bytes and systemFonts: false', async () => {
  const bytes = ['LiberationSans-Regular.ttf', 'LiberationSans-Bold.ttf'].map(
    (name) => ({ name, data: fs.readFileSync(`${__dirname}/fonts/${name}`) }),
  );
  await render('text-flow-font-bytes.pptx', columns, { items: entries(24) }, {
    fonts: bytes,
    systemFonts: false,
  });
  // the same columns as with the font folder
  expect(await columnsOf('text-flow-font-bytes.pptx')).toEqual([
    range(1, 8),
    range(9, 16),
    range(17, 24),
  ]);
});

test('flowArguments finds the list of each flow() call', () => {
  expect(flowArguments('FOR item IN flow(items)')).toEqual([
    { source: 'items', key: 'items' },
  ]);
  expect(flowArguments('FOR x IN flow( data.list.filter(i => i.on) )')).toEqual(
    [
      {
        source: 'data.list.filter(i => i.on)',
        key: 'data.list.filter(i=>i.on)',
      },
    ],
  );
  expect(flowArguments('FOR x IN overflow(items)')).toEqual([]);
  expect(flowArguments('flowRest(items).length', 'flowRest')).toEqual([
    { source: 'items', key: 'items' },
  ]);
  expect(flowArguments('FOR x IN flow(items.slice(0, 9), perBox + 1)')).toEqual(
    [
      {
        source: 'items.slice(0, 9)',
        key: 'items.slice(0,9)',
        limit: 'perBox + 1',
      },
    ],
  );
});

test('the linter knows flow() and traces its list', async () => {
  // the template itself: the same boxes without renderTemplate
  const automizer = new Automizer({
    templateDir: `${__dirname}/pptx-templates`,
    outputDir: `${__dirname}/pptx-output`,
    removeExistingSlides: true,
    verbosity: 0,
  });
  await automizer
    .loadRoot('EmptySlide.pptx')
    .load('EmptySlide.pptx', 'empty')
    .addSlide('empty', 1, (slide) => {
      slide.generate((s) => {
        s.addText(
          loop().map((t) => ({ text: t, options: { breakLine: true } })),
          {
            x: 1,
            y: 1,
            w: 4,
            h: 4,
            objectName: 'Box',
          },
        );
      });
    })
    .write('text-flow-template.pptx');
  const template = `${__dirname}/pptx-output/text-flow-template.pptx`;

  const result = await lintTemplate(template, {
    data: { items: [{ title: 'A' }] },
  });
  const messages = result.issues.map((i) => i.message);
  expect(messages.some((m) => m.includes('"flow"'))).toBe(false);
  expect(messages).toContain('"text" does not exist on "item" (object)');

  const skeleton = await templateDataSkeleton(template);
  expect(skeleton.data).toEqual({
    items: [{ title: 'items[].title', text: 'items[].text' }],
  });
  expect(skeleton.functions).toEqual([]);
});

/**
 * A template deck: one slide with three flow boxes and a header that shows
 * the page, built with generate() and written without rendering.
 */
const writeFlowTemplate = async (
  file: string,
  list = 'items',
): Promise<string> => {
  const automizer = new Automizer({
    templateDir: `${__dirname}/pptx-templates`,
    outputDir: `${__dirname}/pptx-output`,
    removeExistingSlides: true,
    verbosity: 0,
  });
  await automizer
    .loadRoot('EmptySlide.pptx')
    .load('EmptySlide.pptx', 'empty')
    .addSlide('empty', 1, (slide) => {
      slide.generate((s) => {
        s.addText('Page {{flowPage}} of {{flowPages}}', {
          x: 0.5,
          y: 0.2,
          w: 12,
          h: 0.4,
          fontSize: 12,
          fontFace: 'Liberation Sans',
        });
        [0.5, 4.68, 8.86].forEach((x) =>
          s.addText(
            loop(list).map((t) => ({
              text: t,
              options: { breakLine: true, bold: t === '{{item.title}}' },
            })),
            {
              x,
              y: 1,
              w: 3.95,
              h: 6.2,
              fontSize: 11,
              fontFace: 'Liberation Sans',
              valign: 'top',
              paraSpaceAfter: 4,
            },
          ),
        );
      });
    })
    .write(file);
  return `${__dirname}/pptx-output/${file}`;
};

/** Per slide of a deck, in order: its text and its entry numbers per box. */
const deckSlides = async (pptx: Buffer) => {
  const zip = await JSZip.loadAsync(pptx);
  const rels = await zip
    .file('ppt/_rels/presentation.xml.rels')
    .async('string');
  const presentation = await zip.file('ppt/presentation.xml').async('string');
  const targets = new Map(
    [...rels.matchAll(/Id="([^"]+)"[^>]*Target="([^"]+)"/g)].map((m) => [
      m[1],
      m[2],
    ]),
  );
  const ids = [...presentation.matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g)].map(
    (m) => m[1],
  );
  return Promise.all(
    ids.map(async (id) => {
      const xml = await zip.file(`ppt/${targets.get(id)}`).async('string');
      const boxes = [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)]
        .map((m) => m[0])
        .filter((sp) => sp.includes('y="914400"'))
        .map((sp) => ({
          x: Number(/<a:off x="(\d+)"/.exec(sp)[1]),
          entries: [...sp.matchAll(/<a:t>(\d+)\. Entry<\/a:t>/g)].map(
            (t) => t[1],
          ),
        }))
        .sort((a, b) => a.x - b.x)
        .map((b) => b.entries);
      return { text: textOf(xml), boxes };
    }),
  );
};

test('renderDeck repeats a slide until the flow() list is placed', async () => {
  const template = await writeFlowTemplate('text-flow-deck-template.pptx');
  const items = [...entries(28), ...entries(28)].map((e, i) => ({
    ...e,
    title: `${i + 1}. Entry`,
  }));

  expect(await countFlowPages(template, 2, { items }, { fonts })).toBe(3);

  const slides = await deckSlides(
    await renderDeck(template, { items }, { fonts }),
  );
  expect(slides).toHaveLength(3);
  expect(slides[0].boxes).toEqual([range(1, 8), range(9, 16), range(17, 24)]);
  expect(slides[0].text).toContain('Page 1 of 3');
  expect(slides[2].text).toContain('Page 3 of 3');
  // every entry once, in order
  expect(slides.flatMap((s) => s.boxes.flat())).toEqual(range(1, 56));
}, 30_000);

test('renderDeck keeps one slide when the list fits', async () => {
  const template = await writeFlowTemplate(
    'text-flow-deck-template-short.pptx',
  );
  const slides = await deckSlides(
    await renderDeck(template, { items: entries(5) }, { fonts }),
  );
  expect(slides).toHaveLength(1);
  expect(slides[0].text).toContain('Page 1 of 1');
});

test('flowPage renders one of the slides a list needs; flowRest lists the later entries', async () => {
  await render(
    'text-flow-page.pptx',
    columns,
    { items: entries(28) },
    { flowPage: 0 },
    [
      {
        name: 'Next',
        y: 0.2,
        text: [
          'Next: {{flowRest(items).length}}, page {{flowPage}} of {{flowPages}}',
        ],
      },
    ],
  );
  expect(await slideText('text-flow-page.pptx')).toContain(
    'Next: 4, page 1 of 2',
  );

  await render(
    'text-flow-page2.pptx',
    columns,
    { items: entries(28) },
    { flowPage: 1 },
  );
  expect(await columnsOf('text-flow-page2.pptx')).toEqual([
    range(25, 28),
    [],
    [],
  ]);
});

test('flow(list, 1): one entry per box, continued on copies of the slide', async () => {
  const template = await writeFlowTemplate(
    'text-flow-one-template.pptx',
    'items, 1',
  );
  const slides = await deckSlides(
    await renderDeck(template, { items: entries(7) }, { fonts }),
  );
  expect(slides.map((s) => s.boxes)).toEqual([
    [['1'], ['2'], ['3']],
    [['4'], ['5'], ['6']],
    [['7'], [], []],
  ]);
  expect(slides[2].text).toContain('Page 3 of 3');

  await expect(
    render(
      'text-flow-limit-error.pptx',
      columns,
      { items: entries(3) },
      {},
      [],
      () => loop('items, 0'),
    ),
  ).rejects.toThrow(/whole number of at least 1/);
});

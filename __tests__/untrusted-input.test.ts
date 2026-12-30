import { Buffer } from 'buffer';
import fs from 'fs';
import JSZip from 'jszip';
import { checkTemplate, renderDeck } from '../src/index';
import { createAsyncContext } from '../src/platform/index.browser';
import { readFastAsync } from '../src/helper/archive/jszip-fast-read.browser';
import { FontFace } from '../src/extensions/text-flow/font-file';
import { parseCssFontSize } from '../src/helper/css-style-parser';
import { XmlParseCache } from '../src/helper/xml-parse-cache';
import { DEFAULT_LIMITS } from '../src/extensions/limits';
import { lintTemplate } from '../src/extensions/template-lint';

// Templates, data and fonts from an untrusted source: what renderDeck
// refuses, and that it refuses before the work gets large.

const templates = `${__dirname}/pptx-templates`;
const read = (name: string) => fs.readFileSync(`${templates}/${name}`);

/** TemplateLogic.pptx with `text` as the first run of slide 1. */
const withText = async (
  text: string,
  change?: (zip: JSZip) => void | Promise<void>,
): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(read('TemplateLogic.pptx'));
  const slide = await zip.file('ppt/slides/slide1.xml').async('string');
  zip.file(
    'ppt/slides/slide1.xml',
    slide.replace(/<a:t>[^<]*<\/a:t>/, `<a:t>${text}</a:t>`),
  );
  await change?.(zip);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
};

const parts = async (pptx: Buffer, pattern: RegExp) =>
  Object.keys((await JSZip.loadAsync(pptx)).files).filter((n) =>
    pattern.test(n),
  );

/** The zip with the uncompressed size of its first entry set to `size`. */
const withFalseSize = (content: Buffer, size: number): Buffer => {
  const forged = Buffer.from(content);
  forged.writeUInt32LE(size, 22);
  const central = forged.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]));
  forged.writeUInt32LE(size, central + 24);
  return forged;
};

describe('untrustedTemplate', () => {
  const evil = async (change: (zip: JSZip) => void | Promise<void>) =>
    renderDeck(
      await withText('x', change),
      {},
      { untrustedTemplate: true, slides: [1] },
    );

  const addRel = (zip: JSZip, rel: string) =>
    zip
      .file('ppt/slides/_rels/slide1.xml.rels')
      .async('string')
      .then((xml) =>
        zip.file(
          'ppt/slides/_rels/slide1.xml.rels',
          xml.replace('</Relationships>', `${rel}</Relationships>`),
        ),
      );

  test('accepts an ordinary template, also with charts', async () => {
    await expect(
      renderDeck(read('SlideWithCharts.pptx'), {}, { untrustedTemplate: true }),
    ).resolves.toBeInstanceOf(Buffer);
    await expect(evil(() => undefined)).resolves.toBeInstanceOf(Buffer);
  });

  test('rejects macros', async () => {
    await expect(
      evil((zip) => {
        zip.file('ppt/vbaProject.bin', 'x');
      }),
    ).rejects.toThrow(
      /untrusted template: ppt\/vbaProject\.bin: VBA project \(macros\)/,
    );
  });

  test('rejects linked files, such as a picture on a UNC path', async () => {
    await expect(
      evil((zip) =>
        addRel(
          zip,
          '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="\\\\attacker\\share\\a.png" TargetMode="External"/>',
        ),
      ),
    ).rejects.toThrow(
      /linked file \\\\attacker\\share\\a\.png \(linkedFiles\)/,
    );
  });

  test('rejects external links with a scheme not allowed', async () => {
    const link = (target: string) =>
      evil((zip) =>
        addRel(
          zip,
          `<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${target}" TargetMode="External"/>`,
        ),
      );
    await expect(link('file:///C:/Windows/System32/calc.exe')).rejects.toThrow(
      /scheme "file" is not allowed/,
    );
    await expect(link('https://example.com/')).resolves.toBeInstanceOf(Buffer);
  });

  test('rejects actions that start programs', async () => {
    await expect(
      evil(async (zip) => {
        const xml = await zip.file('ppt/slides/slide1.xml').async('string');
        zip.file(
          'ppt/slides/slide1.xml',
          xml.replace(/<a:rPr\b([^>]*?)(\/?)>/, (_, attrs, empty) => {
            const link = '<a:hlinkClick r:id="" action="ppaction://program"/>';
            return `<a:rPr${attrs}>${link}${empty ? '</a:rPr>' : ''}`;
          }),
        );
      }),
    ).rejects.toThrow(/action ppaction:\/\/program/);
  });

  test('rejects OLE objects and linked chart workbooks, unless allowed', async () => {
    for (const [name, feature] of [
      ['SlideLayoutWithOle.pptx', 'oleObjects'],
      ['ChartWithExternalData.pptx', 'linkedFiles'],
    ] as const) {
      await expect(
        renderDeck(read(name), {}, { untrustedTemplate: true }),
      ).rejects.toThrow(new RegExp(`\\(${feature}\\)`));
      await expect(
        renderDeck(read(name), {}, { untrustedTemplate: { allow: [feature] } }),
      ).resolves.toBeInstanceOf(Buffer);
    }
  });

  test('names everything it finds, and only what is not allowed', async () => {
    const pptx = await withText('x', async (zip) => {
      zip.file('ppt/vbaProject.bin', 'x');
      await addRel(
        zip,
        '<Relationship Id="rId98" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="file:///C:/x" TargetMode="External"/>',
      );
    });
    expect(
      (await checkTemplate(pptx)).map((f) => `${f.feature} ${f.part}`).sort(),
    ).toEqual([
      'links ppt/slides/_rels/slide1.xml.rels',
      'macros ppt/vbaProject.bin',
    ]);
    expect(await checkTemplate(pptx, { allow: ['macros'] })).toHaveLength(1);
    expect(
      await checkTemplate(pptx, {
        allow: ['macros'],
        allowedLinkSchemes: ['file'],
      }),
    ).toEqual([]);
    await expect(
      renderDeck(pptx, {}, { untrustedTemplate: true, slides: [1] }),
    ).rejects.toThrow(/\((macros|links)\);.*\((macros|links)\)/);
    await expect(
      // a typo must not turn a check off silently
      checkTemplate(pptx, { allow: ['macro' as never] }),
    ).rejects.toThrow(/unknown macro \(known: macros, activeX/);
  });

  test('rejects a DTD', async () => {
    await expect(
      evil(async (zip) => {
        const xml = await zip.file('ppt/slides/slide1.xml').async('string');
        zip.file(
          'ppt/slides/slide1.xml',
          xml.replace('?>', '?><!DOCTYPE x [<!ENTITY a "b">]>'),
        );
      }),
    ).rejects.toThrow(/DTD \(dtd\)/);
  });
});

describe('zip bombs', () => {
  test('an XML part above the limit is refused by its header, before inflating', async () => {
    const pptx = await withText('x', (zip) => {
      zip.file(
        'ppt/slides/slide9.xml',
        ' '.repeat(DEFAULT_LIMITS.xmlPartSize + 1),
      );
    });
    expect(pptx.length).toBeLessThan(1024 * 1024);
    await expect(renderDeck(pptx, {})).rejects.toThrow(
      /slide9\.xml: \d+ bytes of XML, more than limits\.xmlPartSize/,
    );
    await expect(lintTemplate(pptx)).rejects.toThrow(/bytes of XML/);
    // a trusted template may be larger
    await expect(
      renderDeck(pptx, {}, { slides: [1], limits: { xmlPartSize: Infinity } }),
    ).resolves.toBeInstanceOf(Buffer);
    await expect(
      renderDeck(pptx, {}, { limits: { xmlPartSize: -1 } }),
    ).rejects.toThrow(/limits\.xmlPartSize: -1 is not a number of at least 0/);
  });

  test('the browser stops inflating at the size the header gives', async () => {
    const content = await new JSZip()
      .file('bomb.xml', 'a'.repeat(4 * 1024 * 1024))
      .generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    const forged = await JSZip.loadAsync(withFalseSize(content, 4000));
    await expect(
      readFastAsync(forged.file('bomb.xml'), 'string'),
    ).rejects.toThrow(/inflates to more than the 4000 bytes/);
    const oversized = await JSZip.loadAsync(
      withFalseSize(content, 5 * 1024 * 1024),
    );
    await expect(
      readFastAsync(oversized.file('bomb.xml'), 'string'),
    ).rejects.toThrow(/size/);

    const honest = await JSZip.loadAsync(content);
    const text = await readFastAsync(honest.file('bomb.xml'), 'string');
    expect(text).toBe(await honest.file('bomb.xml').async('string'));
    const bytes = await readFastAsync(honest.file('bomb.xml'), 'nodebuffer');
    expect((bytes as Buffer).length).toBe(4 * 1024 * 1024);
  });

  test.each(['STORE', 'DEFLATE'] as const)(
    'browser text reads preserve the original %s bytes for a later trust check',
    async (compression) => {
      const original = Buffer.from('\uFEFF<root>€</root>', 'utf16le');
      const content = await new JSZip()
        .file('part.xml', original)
        .generateAsync({ type: 'nodebuffer', compression });
      const file = (await JSZip.loadAsync(content)).file('part.xml');
      await readFastAsync(file, 'string');
      const copy = (await readFastAsync(file, 'nodebuffer')) as Buffer;
      expect(copy).toEqual(original);
      copy.fill(0);
      expect(await readFastAsync(file, 'nodebuffer', false)).toEqual(original);
    },
  );

  test('the browser reads a part with bytes after its deflate data, as Node does', async () => {
    const padded = async (size?: number) => {
      const content = await new JSZip()
        .file('part.xml', '<a>€</a>'.repeat(1000))
        .generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
      const zip = await JSZip.loadAsync(
        size === undefined ? content : withFalseSize(content, size),
      );
      const file = zip.file('part.xml');
      const data = (
        file as unknown as {
          _data: { compressedContent: Uint8Array; compressedSize: number };
        }
      )._data;
      data.compressedContent = Buffer.concat([
        data.compressedContent,
        Buffer.alloc(4),
      ]);
      data.compressedSize += 4;
      return file;
    };
    expect(await readFastAsync(await padded(), 'string')).toBe(
      '<a>€</a>'.repeat(1000),
    );
    // the fallback keeps the limit of the header
    await expect(readFastAsync(await padded(100), 'string')).rejects.toThrow(
      /inflates to more than the 100 bytes/,
    );
  });

  test('a long run of unclosed a:t tags is read in linear time', async () => {
    const pptx = await withText('x', async (zip) => {
      const xml = await zip.file('ppt/slides/slide1.xml').async('string');
      zip.file(
        'ppt/slides/slide1.xml',
        xml.replace('</p:sld>', `<!--${'<a:t '.repeat(80000)}--></p:sld>`),
      );
    });
    const start = Date.now();
    await renderDeck(pptx, {}, { slides: [1] });
    // quadratic: 20 s
    expect(Date.now() - start).toBeLessThan(5000);
  });
});

describe('slide links', () => {
  test('LINK with a number points at that slide of the output', async () => {
    const pptx = await renderDeck(
      await withText('{{LINK 2}}'),
      { euro: String },
      { slides: [2, 1] },
    );
    const zip = await JSZip.loadAsync(pptx);
    const presRels = await zip
      .file('ppt/_rels/presentation.xml.rels')
      .async('string');
    const second = [
      ...presRels.matchAll(/Target="slides\/(slide\d+\.xml)"/g),
    ][1][1];
    const rels = Object.keys(zip.files).filter((n) =>
      /^ppt\/slides\/_rels\//.test(n),
    );
    const linked = await Promise.all(
      rels.map((n) => zip.file(n).async('string')),
    );
    expect(linked.join('')).toContain(`/slide" Target="../slides/${second}"`);
    // no slide of the template beside the two of the output
    expect(await parts(pptx, /^ppt\/slides\/slide\d+\.xml$/)).toHaveLength(2);
  });

  /** A jump link on slide 1 of the template to its slide 3. */
  const withJump = () =>
    withText('x', async (zip) => {
      const relsPath = 'ppt/slides/_rels/slide1.xml.rels';
      const rels = await zip.file(relsPath).async('string');
      zip.file(
        relsPath,
        rels.replace(
          '</Relationships>',
          '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide3.xml"/></Relationships>',
        ),
      );
      const xml = await zip.file('ppt/slides/slide1.xml').async('string');
      zip.file(
        'ppt/slides/slide1.xml',
        xml.replace(/<a:rPr\b([^>]*?)(\/?)>/, (_, attrs, empty) => {
          const link =
            '<a:hlinkClick r:id="rId90" action="ppaction://hlinksldjump"/>';
          return `<a:rPr${attrs}>${link}${empty ? '</a:rPr>' : ''}`;
        }),
      );
    });

  test('a jump link of the template goes to the copy of its slide', async () => {
    const pptx = await renderDeck(
      await withJump(),
      { themen: [] },
      { slides: [3, 1] },
    );
    const zip = await JSZip.loadAsync(pptx);
    const presRels = await zip
      .file('ppt/_rels/presentation.xml.rels')
      .async('string');
    const [first, second] = [
      ...presRels.matchAll(/Target="slides\/(slide\d+\.xml)"/g),
    ].map((m) => m[1]);
    const rels = await zip
      .file(`ppt/slides/_rels/${second}.rels`)
      .async('string');
    expect(rels).toMatch(
      new RegExp(`Id="rId90"[^>]*Target="\\.\\./slides/${first}"`),
    );
    expect(await parts(pptx, /^ppt\/slides\/slide\d+\.xml$/)).toHaveLength(2);
  });

  test('a jump link to a slide left out is removed', async () => {
    const pptx = await renderDeck(await withJump(), {}, { slides: [1] });
    const zip = await JSZip.loadAsync(pptx);
    const [slide] = await parts(pptx, /^ppt\/slides\/slide\d+\.xml$/);
    const name = slide.split('/').pop();
    expect(
      await zip.file(`ppt/slides/_rels/${name}.rels`).async('string'),
    ).not.toContain('rId90');
    expect(await zip.file(slide).async('string')).not.toContain('hlinkClick');
  });

  test('a link to a slide the output does not have fails', async () => {
    await expect(
      renderDeck(await withText('{{LINK 3}}'), {}, { slides: [1] }),
    ).rejects.toThrow(/slide 1: a link to slide 3, but the deck has 1 slide/);
  });
});

describe('data', () => {
  test('a loop cannot multiply the output limit of one expression', async () => {
    const start = Date.now();
    await expect(
      renderDeck(
        await withText(
          "{{FOR i IN ' '.repeat(1000).split('')}}{{' '.repeat(1000000)}}{{END-FOR}}",
        ),
        {},
        { slides: [1] },
      ),
    ).rejects.toThrow(/used up its evaluation steps or output/);
    expect(Date.now() - start).toBeLessThan(30000);
  });

  test('the evaluation limits of a deck can be set', async () => {
    const loop = await withText(
      "{{FOR i IN [1, 2, 3, 4, 5]}}{{'x'.repeat(100)}}{{END-FOR}}",
    );
    await expect(renderDeck(loop, {}, { slides: [1] })).resolves.toBeInstanceOf(
      Buffer,
    );
    await expect(
      renderDeck(loop, {}, { slides: [1], limits: { evaluationOutput: 200 } }),
    ).rejects.toThrow(
      /raise limits\.evaluationSteps or limits\.evaluationOutput/,
    );
  });

  const png = fs.readFileSync(`${__dirname}/media/test.png`);
  const svg = Buffer.from('<svg onload="alert(1)"/>');

  test('IMAGE takes numbers as text, 0 as not set, and the type of the bytes', async () => {
    const pptx = await renderDeck(
      await withText(
        "{{IMAGE ({ data: png, width: '4', height: 0, rotation: '450', extension: 'gif' })}}",
      ),
      { png },
      { slides: [1] },
    );
    const media = await parts(pptx, /^ppt\/media\//);
    expect(media.some((name) => name.endsWith('.png'))).toBe(true);
    const zip = await JSZip.loadAsync(pptx);
    const [slide] = await parts(pptx, /^ppt\/slides\/slide\d+\.xml$/);
    const xml = await zip.file(slide).async('string');
    expect(xml).toContain('cx="1440000"'); // 4 cm
    expect(xml).toContain('rot="5400000"'); // 90°
  });

  test('IMAGE refuses odd sizes and bytes that are no picture', async () => {
    for (const [spec, error] of [
      ["{ data: png, width: 'abc' }", /invalid width abc/],
      ['{ data: png, width: -5 }', /invalid width -5/],
      ['{ data: png, height: 1e12 }', /invalid height/],
      ["{ data: png, rotation: 'x' }", /invalid rotation x/],
      ["{ data: svg, extension: 'png' }", /not a png picture/],
    ] as const) {
      await expect(
        renderDeck(
          await withText(`{{IMAGE (${spec})}}`),
          { png, svg },
          { slides: [1] },
        ),
      ).rejects.toThrow(error);
    }
  });

  test('HTML font sizes stay within what PowerPoint accepts', () => {
    expect(parseCssFontSize('99999pt')).toBe(400000);
    expect(parseCssFontSize('0.1pt')).toBe(100);
    expect(parseCssFontSize('12pt')).toBe(1200);
  });
});

test('a font collection whose faces share one name table is refused', () => {
  // 1000 faces, one table directory, one name table of 5000 records
  const faces = 1000;
  const directory = 12 + 4 * faces;
  const name = directory + 12 + 16;
  const ttc = Buffer.alloc(name + 6 + 12 * 5000);
  ttc.write('ttcf', 0, 'latin1');
  ttc.writeUInt32BE(0x00010000, 4);
  ttc.writeUInt32BE(faces, 8);
  for (let i = 0; i < faces; i++) ttc.writeUInt32BE(directory, 12 + 4 * i);
  ttc.writeUInt32BE(0x00010000, directory);
  ttc.writeUInt16BE(1, directory + 4);
  ttc.write('name', directory + 12, 'latin1');
  ttc.writeUInt32BE(name, directory + 12 + 8);
  ttc.writeUInt32BE(6 + 12 * 5000, directory + 12 + 12);
  ttc.writeUInt16BE(5000, name + 2);
  const start = Date.now();
  expect(() => FontFace.describe(ttc, 'evil.ttc')).toThrow(/tables overlap/);
  expect(Date.now() - start).toBeLessThan(1000);
});

test('a parsed part loses its DTD', () => {
  const doc = new XmlParseCache().parse(
    '<?xml version="1.0"?><!DOCTYPE a [<!ENTITY x "y">]><a/>',
  );
  expect((doc as unknown as { doctype: unknown }).doctype).toBeFalsy();
  expect(
    Array.from(
      (doc as unknown as { childNodes: ArrayLike<{ nodeType: number }> })
        .childNodes,
    ).map((node) => node.nodeType),
  ).not.toContain(10); // DOCUMENT_TYPE_NODE
});

describe('browser async context', () => {
  const tick = () => new Promise((resolve) => setTimeout(resolve, 5));

  test('overlapping runs see none of each other’s values, and nothing stays', async () => {
    const context = createAsyncContext<string[]>();
    const seen: unknown[] = [];
    const a = context.run(['file'], async () => {
      await tick();
      seen.push(context.getStore());
      await tick();
    });
    const b = context.run(['x-other'], async () => {
      seen.push(context.getStore());
      await tick();
      await tick();
      await tick();
    });
    await Promise.all([a, b]);
    // b's synchronous start sees its own value; both see none while overlapping
    expect(seen).toEqual([['x-other'], undefined]);
    expect(context.getStore()).toBeUndefined();
  });

  test('one run at a time and nested runs see their values', async () => {
    const context = createAsyncContext<string[]>();
    await context.run(['file'], async () => {
      await tick();
      expect(context.getStore()).toEqual(['file']);
      await context.run(['file'], async () => {
        await tick();
        expect(context.getStore()).toEqual(['file']);
      });
      context.run(['file', 'x'], () =>
        expect(context.getStore()).toEqual(['file', 'x']),
      );
    });
    expect(context.getStore()).toBeUndefined();
  });
});

test('a font whose names share their text is refused', () => {
  // 8000 family names, each the same 64 KB (or starting two bytes later)
  const records = 8000;
  const strings = 6 + 12 * records;
  const name = Buffer.alloc(strings + 0xffff + 2 * records, 'a');
  name.writeUInt16BE(records, 2);
  name.writeUInt16BE(strings & 0xffff, 4);
  for (let i = 0; i < records; i++) {
    const at = 6 + 12 * i;
    name.writeUInt16BE(3, at);
    name.writeUInt16BE(1, at + 6);
    name.writeUInt16BE(0xfffe, at + 8);
    name.writeUInt16BE(2 * i, at + 10);
  }
  const header = Buffer.alloc(28);
  header.writeUInt32BE(0x00010000, 0);
  header.writeUInt16BE(1, 4);
  header.write('name', 12, 'latin1');
  header.writeUInt32BE(28, 20);
  header.writeUInt32BE(name.length, 24);
  const start = Date.now();
  expect(() => FontFace.describe(Buffer.concat([header, name]), 'evil.ttf')).toThrow(/tables overlap/);
  expect(Date.now() - start).toBeLessThan(1000);
});

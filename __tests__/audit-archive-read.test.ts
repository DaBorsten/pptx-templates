import { Buffer } from 'buffer';
import fs from 'fs';
import os from 'os';
import path from 'path';
import vm from 'vm';
import JSZip from 'jszip';
import Automizer, {
  checkTemplate,
  countFlowPages,
  renderDeck,
} from '../src/index';
import { generateWithJszip } from '../src/extensions/template-render/zip-pack';
import { checkPptxInvariants } from './helpers/pptx-invariants';

const outputDir = `${__dirname}/pptx-output`;
const SLIDE = 'ppt/slides/slide1.xml';

const deck = (name = 'threeSlidePres.pptx') =>
  JSZip.loadAsync(
    fs.readFileSync(path.join(__dirname, 'pptx-templates', name)),
  );
const pack = (zip: JSZip) =>
  zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
const text = (zip: JSZip, name: string) => zip.file(name).async('string');
const withText = (xml: string, value: string) => {
  const changed = xml.replace(/<a:t>[^<]*<\/a:t>/, `<a:t>${value}</a:t>`);
  expect(changed).not.toBe(xml);
  return changed;
};
/** The text only: a value may be in a run of its own. */
const plain = (xml: string) =>
  [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join('');
/** The slides of a deck, joined. */
const slides = async (pptx: Buffer) => {
  const zip = await JSZip.loadAsync(pptx, { checkCRC32: true });
  const parts = zip.file(/^ppt\/slides\/slide\d+\.xml$/);
  return (await Promise.all(parts.map((p) => p.async('string')))).join('\n');
};

test('an ArrayBuffer of another realm (an iframe) is a template', async () => {
  const zip = await deck();
  zip.file(SLIDE, withText(await text(zip, SLIDE), '{{v}}'));
  const bytes = await pack(zip);
  const foreign = vm.runInNewContext(
    `new Uint8Array(${bytes.length})`,
  ) as Uint8Array;
  foreign.set(bytes);
  const buffer = foreign.buffer as ArrayBuffer;
  expect(buffer instanceof ArrayBuffer).toBe(false);
  expect(await slides(await renderDeck(buffer, { v: 'IFRAME' }))).toContain(
    'IFRAME',
  );
  expect(await checkTemplate(buffer)).toEqual([]);
  expect(await countFlowPages(buffer, 1, {})).toBe(1);
});

describe.each(['utf16le', 'utf16be'])('a slide in %s', (encoding) => {
  const template = async (value: string) => {
    const zip = await deck();
    const xml = withText(await text(zip, SLIDE), value).replace(
      'encoding="UTF-8"',
      'encoding="UTF-16"',
    );
    expect(xml).toContain('UTF-16');
    const bytes = Buffer.from(`\ufeff${xml}`, 'utf16le');
    zip.file(SLIDE, encoding === 'utf16le' ? bytes : bytes.swap16());
    return pack(zip);
  };

  test('renderDeck', async () => {
    const pptx = await renderDeck(
      await template('{{v}} \u00e4'),
      { v: 'READY' },
      { untrustedTemplate: true },
    );
    const xml = await slides(pptx);
    expect(plain(xml)).toContain('READY \u00e4');
    // written as UTF-8
    expect(xml).not.toContain('UTF-16');
    expect((await checkPptxInvariants(pptx)).errors).toEqual([]);
  });

  test.each(['jszip', 'fs'] as const)('Automizer, %s mode', async (mode) => {
    const file = path.join(outputDir, `utf16-${encoding}-${mode}-in.pptx`);
    const output = `utf16-${encoding}-${mode}.pptx`;
    const baseDir = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-utf16-'));
    fs.writeFileSync(file, await template('READY \u00e4'));
    await new Automizer({
      outputDir,
      verbosity: 0,
      removeExistingSlides: true,
      cleanup: true,
      archiveType: { mode, baseDir },
    })
      .loadRoot(`${__dirname}/pptx-templates/RootTemplate.pptx`)
      .load(file, 'utf16')
      .addSlide('utf16', 1, (slide) => slide.modify(() => undefined))
      .write(output);
    fs.rmSync(baseDir, { recursive: true, force: true });
    const xml = await slides(fs.readFileSync(path.join(outputDir, output)));
    expect(xml).toContain('READY \u00e4');
    expect(xml).not.toContain('UTF-16');
  });
});

test.each(['\u0085', '\u2028', '\u2029'])(
  'template text keeps %j',
  async (character) => {
    const zip = await deck();
    zip.file(SLIDE, withText(await text(zip, SLIDE), `A${character}B{{v}}`));
    expect(
      plain(await slides(await renderDeck(await pack(zip), { v: 'C' }))),
    ).toContain(`A${character}BC`);
  },
);

describe.each(['ns1', 'a-b', 'r.x', '\u00f6'])('package prefix %s', (prefix) => {
  const prefixed = (xml: string) =>
    xml
      .replace(/ xmlns=/, ` xmlns:${prefix}=`)
      .replace(/<(\/?)(?=[A-Z])/g, `<$1${prefix}:`);
  test.each([
    '_rels/.rels',
    '[Content_Types].xml',
    'ppt/_rels/presentation.xml.rels',
    'ppt/slides/_rels/slide1.xml.rels',
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
  ])('%s', async (part) => {
    const zip = await deck();
    const expected = await JSZip.loadAsync(await renderDeck(await pack(zip), {}));
    zip.file(part, prefixed(await text(zip, part)));
    const pptx = await renderDeck(await pack(zip), {});
    const actual = await JSZip.loadAsync(pptx);
    expect(Object.keys(actual.files).sort()).toEqual(
      Object.keys(expected.files).sort(),
    );
    const presentation = 'ppt/presentation.xml';
    expect(await text(actual, presentation)).toBe(
      await text(expected, presentation),
    );
    const rels = await text(actual, 'ppt/_rels/presentation.xml.rels');
    expect(rels.match(/<Relationship [^>]*\/slide"/g)).toHaveLength(3);
  });
});

describe('a wrong CRC in the template', () => {
  /** `part` with a wrong CRC in both of its headers. */
  const damaged = async (part: string, compression: 'STORE' | 'DEFLATE') => {
    const pptx = await (
      await deck('SlideWithImages.pptx')
    ).generateAsync({ type: 'nodebuffer', compression });
    let found = 0;
    for (let at = 0; (at = pptx.indexOf(part, at)) >= 0; at++) {
      for (const [signature, header, crc] of [
        [0x04034b50, 30, 14],
        [0x02014b50, 46, 16],
      ]) {
        if (at < header || pptx.readUInt32LE(at - header) !== signature) continue;
        pptx.writeUInt32LE(0xdeadbeef, at - header + crc);
        found++;
      }
    }
    expect(found).toBe(2);
    await expect(
      JSZip.loadAsync(pptx, { checkCRC32: true }),
    ).rejects.toThrow(/CRC/);
    return pptx;
  };
  const cases = ['STORE', 'DEFLATE'].flatMap((compression) =>
    ['docProps/app.xml', 'ppt/media/image1.jpg'].map(
      (part) => [compression, part] as ['STORE' | 'DEFLATE', string],
    ),
  );

  test.each(cases)('is not copied: %s, %s', async (compression, part) => {
    const pptx = await damaged(part, compression);
    const original = await JSZip.loadAsync(pptx);
    for (const output of [
      await renderDeck(pptx, {}),
      // the browser without CompressionStream
      await generateWithJszip(await JSZip.loadAsync(pptx)),
    ]) {
      const zip = await JSZip.loadAsync(output, { checkCRC32: true });
      expect(await zip.file(part).async('nodebuffer')).toEqual(
        await original.file(part).async('nodebuffer'),
      );
    }
  });

  test('a part that cannot be unpacked is named', async () => {
    const zip = await deck('SlideWithImages.pptx');
    const pptx = await pack(zip);
    const at = pptx.indexOf('docProps/app.xml') + 'docProps/app.xml'.length;
    pptx.fill(0xff, at, at + 8);
    await expect(renderDeck(pptx, {})).rejects.toThrow(
      /docProps\/app\.xml: damaged in the template/,
    );
  });
});

import fs from 'fs';
import JSZip from 'jszip';
import { checkTemplate, renderDeck } from '../src/index';
import { cachedTemplate } from '../src/extensions/template-render/template-cache';
import { readFastAsync } from '../src/helper/archive/jszip-fast-read';

/*
 * renderDeck keeps opened templates, by path or by the buffer given. What it
 * keeps must never show in a result: neither an old file nor other data.
 */
const templates = `${__dirname}/pptx-templates`;
const file = `${__dirname}/pptx-output/template-cache.test.pptx`;
const part = 'ppt/slides/slide1.xml';

const make = async (label: string, change?: (zip: JSZip) => void) => {
  const zip = await JSZip.loadAsync(
    fs.readFileSync(`${templates}/SlideWithImages.pptx`),
  );
  const xml = await zip.file(part).async('string');
  zip.file(part, xml.replace('<a:t>jpg</a:t>', `<a:t>${label} {{name}}</a:t>`));
  change?.(zip);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
};

const textOf = async (pptx: Buffer) => {
  const zip = await JSZip.loadAsync(pptx, { checkCRC32: true });
  const slides = Object.keys(zip.files).filter((name) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(name),
  );
  expect(slides).toHaveLength(1);
  const xml = await zip.file(slides[0]).async('string');
  return [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join('');
};

const render = async (input: string | Buffer, name: string) =>
  textOf(await renderDeck(input, { name }, { slides: [1] }));

beforeAll(() => fs.mkdirSync(`${__dirname}/pptx-output`, { recursive: true }));
afterAll(() => fs.rmSync(file, { force: true }));

test('a path rendered again gets the new data and the file as it is now', async () => {
  fs.writeFileSync(file, await make('Hello'));
  for (const name of ['Ada', 'Bob', 'Éva', 'Ada']) {
    expect(await render(file, name)).toContain(`Hello ${name}`);
  }
  // same length, so only the bytes tell
  fs.writeFileSync(file, await make('Salut'));
  expect(await render(file, 'Ada')).toContain('Salut Ada');
  const names = ['a1', 'b2', 'c3', 'd4', 'e5'];
  const texts = await Promise.all(names.map((name) => render(file, name)));
  texts.forEach((text, i) => expect(text).toContain(`Salut ${names[i]}`));
});

test('a buffer edited in place is loaded anew, a result may be changed', async () => {
  const input = await make('Hello');
  expect(await render(input, 'Ada')).toContain('Hello Ada');
  const result = await renderDeck(input, { name: 'Ada' }, { slides: [1] });
  result.fill(0);
  expect(await render(input, 'Ada')).toContain('Hello Ada');
  const edited = await make('Salut');
  expect(edited.length).toBe(input.length);
  edited.copy(input);
  expect(await render(input, 'Ada')).toContain('Salut Ada');
});

test('limits and trust are checked on every render of a kept template', async () => {
  fs.writeFileSync(
    file,
    await make('Hello', (zip) => zip.file('ppt/vbaProject.bin', 'macro')),
  );
  expect(await render(file, 'Ada')).toContain('Hello Ada');
  await expect(
    renderDeck(file, {}, { limits: { entries: 1 } }),
  ).rejects.toThrow(/limits.entries/);
  for (let i = 0; i < 2; i++) {
    await expect(
      renderDeck(file, {}, { untrustedTemplate: true }),
    ).rejects.toThrow(/macros/);
  }
  expect(await checkTemplate(file)).not.toEqual([]);
  expect(await render(file, 'Bob')).toContain('Hello Bob');
});

/** A zip with `size` bytes of XML, in memory of its own (small Buffers share). */
const zipOf = async (size: number) => {
  const bytes = await new JSZip()
    .file('a.xml', `<a>${'x'.repeat(size - 7)}</a>`)
    .generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return Buffer.from(new Uint8Array(bytes).buffer);
};

test('buffers and paths share one limit of templates and of XML', async () => {
  const small = await Promise.all(Array.from({ length: 17 }, () => zipOf(100)));
  const kept = [];
  for (const input of small) kept.push(await cachedTemplate(input));
  // the first one made room; the second is now the one used last
  expect(await cachedTemplate(small[1])).toBe(kept[1]);
  const path = await cachedTemplate(small[0], undefined, 'a.pptx');
  expect(await cachedTemplate(small[1])).toBe(kept[1]);
  expect(await cachedTemplate(small[2])).not.toBe(kept[2]);

  const big = await zipOf(4 * 1024 ** 2 - 150);
  const keptBig = await cachedTemplate(big);
  expect(await cachedTemplate(big)).toBe(keptBig);
  expect(await cachedTemplate(small[1])).not.toBe(kept[1]);
  expect(await cachedTemplate(small[0], undefined, 'a.pptx')).not.toBe(path);
});

test('only a template that is kept keeps its parts unpacked', async () => {
  const read = async (zip: JSZip) =>
    (await readFastAsync(zip.file('a.xml'), 'nodebuffer', false)) as Buffer;
  const input = await zipOf(100);
  const { zip } = await cachedTemplate(input);
  expect(await read(zip)).toBe(await read(zip));
  const other = await JSZip.loadAsync(input);
  expect(await read(other)).not.toBe(await read(other));
});

import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import JSZip from 'jszip';
import Automizer from '../src/automizer';
import { compressFolder } from '../src/helper/jszip-helper';

const templates = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;

// fs mode extracts and zips on disk: slow under a full parallel test run
jest.setTimeout(30000);

let tmp: string;
beforeEach(() => {
  tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-fs-safety-'));
  fs.writeFileSync(path.join(tmp, 'secret.jpg'), 'TOP-SECRET');
});
afterEach(() => fs.rmSync(tmp, { recursive: true, force: true }));

/** Copies a template, rewriting one rels part. */
const evilTemplate = async (
  source: string,
  relsPart: string,
  from: RegExp,
  to: string,
): Promise<string> => {
  const zip = await JSZip.loadAsync(
    fs.readFileSync(path.join(templates, source)),
  );
  const rels = await zip.file(relsPart)!.async('text');
  expect(rels).toMatch(from);
  zip.file(relsPart, rels.replace(from, to));
  const file = path.join(tmp, 'evil-' + source);
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }));
  return file;
};

const slideCount = async (file: string) => {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return Object.keys(zip.files).filter((f) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(f),
  ).length;
};

const fsAutomizer = (baseDir = path.join(tmp, 'cache')) =>
  new Automizer({
    templateDir: templates,
    outputDir,
    verbosity: 0,
    archiveType: { mode: 'fs', baseDir },
  });

const traversal = '../media/../../../../../../../../secret.jpg';

test('fs mode: an image rel pointing outside the template is refused', async () => {
  const evil = await evilTemplate(
    'SlideWithImages.pptx',
    'ppt/slides/_rels/slide1.xml.rels',
    /\.\.\/media\/image1\.jpg/,
    traversal,
  );
  const pres = fsAutomizer().loadRoot('RootTemplate.pptx').load(evil, 'evil');
  pres.addSlide('evil', 1);

  await expect(pres.write('archive-fs-safety-read.test.pptx')).rejects.toThrow(
    /leaves the archive/,
  );
});

test('fs mode: a chart user-shape image rel cannot write outside the work dir', async () => {
  const evil = await evilTemplate(
    'ChartUserShapeWithImage.pptx',
    'ppt/drawings/_rels/drawing1.xml.rels',
    /\.\.\/media\/[^"]+/,
    traversal,
  );
  const pres = fsAutomizer().loadRoot('RootTemplate.pptx').load(evil, 'evil');
  pres.addSlide('evil', 1);

  await expect(
    pres.write('archive-fs-safety-write.test.pptx'),
  ).rejects.toThrow(/leaves the archive/);
  expect(fs.readdirSync(tmp).filter((f) => f.startsWith('secret.jpg-'))).toEqual(
    [],
  );
});

test('fs mode: two templates with the same file name are not mixed up', async () => {
  const one = path.join(tmp, 'a', 'deck.pptx');
  const two = path.join(tmp, 'b', 'deck.pptx');
  fs.mkdirSync(path.dirname(one));
  fs.mkdirSync(path.dirname(two));
  fs.copyFileSync(path.join(templates, 'EmptySlide.pptx'), one);
  fs.copyFileSync(path.join(templates, 'SlideWithShapes.pptx'), two);

  const baseDir = path.join(tmp, 'cache');
  const first = fsAutomizer(baseDir).loadRoot(one);
  await first.write('archive-fs-safety-a.test.pptx');
  const second = fsAutomizer(baseDir).loadRoot(two);
  await second.write('archive-fs-safety-b.test.pptx');

  expect(
    await slideCount(path.join(outputDir, 'archive-fs-safety-b.test.pptx')),
  ).toBe(await slideCount(two));
});

test('fs mode: parallel instances get their own work dir', async () => {
  const baseDir = path.join(tmp, 'cache');
  const build = (count: number, name: string) => {
    const pres = fsAutomizer(baseDir)
      .loadRoot('RootTemplate.pptx')
      .load('SlideWithShapes.pptx', 'shapes');
    for (let i = 0; i < count; i++) pres.addSlide('shapes', 1);
    return pres.write(name);
  };
  const rootSlides = await slideCount(path.join(templates, 'RootTemplate.pptx'));

  await Promise.all([
    build(1, 'archive-fs-safety-p1.test.pptx'),
    build(3, 'archive-fs-safety-p2.test.pptx'),
  ]);

  expect([
    await slideCount(path.join(outputDir, 'archive-fs-safety-p1.test.pptx')),
    await slideCount(path.join(outputDir, 'archive-fs-safety-p2.test.pptx')),
  ]).toEqual([rootSlides + 1, rootSlides + 3]);
  // generated work dirs are removed after output
  expect(fs.readdirSync(path.join(baseDir, 'output'))).toEqual([]);
});

test('compressFolder opens one part at a time (no EMFILE on big decks)', async () => {
  const src = path.join(tmp, 'src');
  fs.mkdirSync(path.join(src, 'ppt', 'media'), { recursive: true });
  for (let i = 0; i < 20; i++) {
    fs.writeFileSync(path.join(src, 'ppt', 'media', `p${i}.bin`), `part ${i}`);
  }
  const original = fs.createReadStream;
  let open = 0;
  let maxOpen = 0;
  // the module object, not the frozen `import * as` namespace
  const spy = jest
    .spyOn(jest.requireActual<typeof fs>('fs'), 'createReadStream')
    .mockImplementation(((...args: Parameters<typeof original>) => {
      const stream = original(...args);
      maxOpen = Math.max(maxOpen, ++open);
      stream.on('close', () => open--);
      return stream;
    }) as typeof original);
  try {
    const out = path.join(tmp, 'out.zip');
    await compressFolder(src, out, {});
    const zip = await JSZip.loadAsync(fs.readFileSync(out));
    expect(await zip.file('ppt/media/p7.bin')!.async('text')).toBe('part 7');
  } finally {
    spy.mockRestore();
  }
  expect(maxOpen).toBe(1);
});
